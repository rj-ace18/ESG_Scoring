import anthropic
import fitz  # PyMuPDF
import json
import re
import sys
import os
import time
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment

# ── CONFIG ────────────────────────────────────────────────────────────────────
# Pulls the API key from your Mac's environment variables for ultimate security
API_KEY = os.environ.get("ANTHROPIC_API_KEY")
MODEL_NAME = "claude-opus-4-6"
# ─────────────────────────────────────────────────────────────────────────────

MASTER_RULES = """
You are an expert ESG Analyst evaluating a company's environmental report against the "Environment Rubric 2025".
The reporting year for this document is {REPORTING_YEAR}.

ABSOLUTE RULE: Your entire response must be ONE valid JSON object. No prose, no markdown, no code fences.

COST-SAVING RULE: You MUST keep all justifications EXTREMELY concise (under 15 words). Provide the brief reason, the exact quote, and the page number. Do not write long explanatory paragraphs.

PAGE NUMBER RULE: For citations, you MUST use the absolute PDF page number provided in the text dividers (e.g., "--- PAGE 176 ---"). However, if you notice that the printed page number in the document's text or footer is different from the divider number, you MUST let the user know by formatting your citation like this: "(Pg 176, Printed as 174)". 

Core Rules:
1. Only score content that references the {REPORTING_YEAR} reporting period. Explicit future targets (e.g. "by 2030") count as Policy only.
2. Score comprehensiveness of disclosure, NOT environmental performance.
3. Do not assume or infer; only score what is explicitly stated.
4. ENVIRONMENTAL SCOPE ONLY: Only score disclosures that relate directly to the natural environment,
   climate, ecosystems, or physical resources. Completely ignore anything related to social programs,
   donations, employee wellbeing, or governance.

Scoring Framework:
- Binary: 1 point if the topic is discussed with substantive detail. 0 if merely named without context.
- PIR:
  * Policy (0-1 pt): 1 pt ONLY if the text contains BOTH a specific measurable target AND an explicit deadline/year.
  * Implementation (0-2 pts): Counts specific, physical actions actually carried out, completed, or newly launched specifically during {REPORTING_YEAR}.
      - SCORE 0 IF: The text only describes ongoing daily operations (e.g., "we recycle cardboard", "we monitor water usage"), vague strategies ("we are working to reduce waste"), or lacks proof the action actually occurred in {REPORTING_YEAR}.
      - MUST be a concrete, distinct action (e.g., "installed solar panels at 5 stores", "switched 50 trucks to EV", "launched new zero-waste pilot in Q3").
      - 1 pt: Exactly ONE distinct concrete activity in {REPORTING_YEAR}.
      - 2 pts: TWO OR MORE distinct concrete activities in {REPORTING_YEAR}.
      - EXCEPTION: For "Sustainable Buildings", multi-year infrastructure projects still count. 
  * Results (0-5 pts, one point each): 
      ABSOLUTE RULE: Percentages alone do NOT qualify as a result unless the report also provides the actual underlying absolute quantity. SCORE 0 IF PERCENTAGE LACKS ABSOLUTE VALUE.
    - Current Narrow (0-1 pt): Concrete metric tied to a SPECIFIC activity/location.
    - Current Broad (0-1 pt): Company-wide metric for {REPORTING_YEAR} expressed as an actual quantity.
    - Past Internal (0-1 pt): Metric explicitly compared to a prior year quantity.
    - Future (0-1 pt): Current result directly compared to a stated Policy target.
    - External (0-1 pt): Metric compared to a named industry benchmark or standard.

Topic-specific rules:
CLIMATE CHANGE:
  "Emissions" (PIR, +3 bonus for Scope 1/2/3, +1 bonus for offsets/trading)
  "Climate Change Recognition" (Binary) - MUST name climate change as a problem/risk, not just act on it.

RESOURCES:
  "Water Management" (PIR)
  "Energy Infrastructure Mix" (PIR) - Implementation must be building/infrastructure specific. Explicitly includes natural gas, biogas, and other facility energy sources.
  "Energy Infrastructure Use" (Binary)
  "Energy Transport Mix" (PIR) - Explicitly includes biogas, natural gas, or EVs if used for vehicles/fleet/transportation.
  "Energy Transport Use" (Binary)
  "Other Resources" (PIR) - STRICTLY non-energy physical inputs. Examples: reusing waste, recycled finished materials, plastics, fibers, chemicals. DO NOT include biogas, natural gas, or any energy sources here.

POLLUTION:
  "Solid/Liquid Waste" (PIR, +1 bonus for Sustainable Packaging)
  "Toxic Spills" (PIR)

NATURAL ENVIRONMENT:
  "Biodiversity" (Binary)
  "Animal Testing" (Binary)
  "Animal Welfare" (Binary)

MANAGEMENT:
  "EMS" (Binary)
  "Sustainable Buildings" (Binary) - LED retrofits and energy-efficient HVAC belong here, NOT in Emissions Implementation.
  "Supplier Selection" (Binary) - Must have explicit ENVIRONMENTAL criteria.
  "Supplier Review" (Binary)
  "Sustainable Investing" (Binary)
  "Environmental Fines" (Binary)
  "Product Innovation" (Binary) - Must be a genuinely NEW product/service launched in {REPORTING_YEAR}.
  "Environmental Partnerships" (Binary)

Return this exact JSON structure for every topic found. 
For the "Justifications" dictionary, ONLY fill out the fields where the score is greater than 0. Keep them under 15 words + Quote + Page.
{{
  "topics": [
    {{
      "Category": "string",
      "Topic": "string",
      "Scoring_Method": "Binary or PIR",
      "PIR_Breakdown": {{
        "Policy": 0,
        "Implementation": 0,
        "Implementation_Activities": ["short label for each activity counted"],
        "Current_Narrow": 0,
        "Current_Broad": 0,
        "Past_Internal": 0,
        "Future": 0,
        "External": 0,
        "Bonus": 0,
        "Scope1": 0,
        "Scope2": 0,
        "Scope3": 0,
        "OffsetBonus": 0
      }},
      "Justifications": {{
        "Binary": "Reason. Quote: '...' (Pg X)",
        "Policy": "Reason. Quote: '...' (Pg X)",
        "Implementation": "Activity listed. Quote: '...' (Pg X)",
        "Current_Narrow": "Reason. Quote: '...' (Pg X)",
        "Current_Broad": "Reason. Quote: '...' (Pg X)",
        "Past_Internal": "Reason. Quote: '...' (Pg X)",
        "Future": "Reason. Quote: '...' (Pg X)",
        "External": "Reason. Quote: '...' (Pg X)",
        "Bonus": "Reason. Quote: '...' (Pg X)",
        "Scope1": "Reason. Quote: '...' (Pg X)",
        "Scope2": "Reason. Quote: '...' (Pg X)",
        "Scope3": "Reason. Quote: '...' (Pg X)",
        "OffsetBonus": "Reason. Quote: '...' (Pg X)"
      }},
      "Points": 0
    }}
  ]
}}
"""

# ── EXPORT SCHEMA ─────────────────────────────────────────────────────────────
_SCHEMA = [
    ("Binary", "Climate change", "Climate Change Recognition", "binary"),
    ("Binary", "Biodiversity", "Biodiversity", "binary"),
    ("Binary", "Product/Process Innovation", "Product Innovation", "binary"),
    ("Binary", "Env. Partnerships", "Environmental Partnerships", "binary"),
    ("Binary", "Env. Management Systems", "EMS", "binary"),
    ("Binary", "Sustainable Infrastructure", "Sustainable Buildings", "binary"),
    ("Binary", "Supplier Selection", "Supplier Selection", "binary"),
    ("Binary", "Supplier Review", "Supplier Review", "binary"),
    ("Binary", "Animal Testing", "Animal Testing", "binary"),
    ("Binary", "Animal Welfare", "Animal Welfare", "binary"),
    ("Binary", "Energy Use Policy", "Energy Infrastructure Use", "binary_policy"),
    ("Binary", "Energy Use Results", "Energy Infrastructure Use", "binary_results"),
    ("Binary", "Fuel Use Policy", "Energy Transport Use", "binary_policy"),
    ("Binary", "Fuel Use Results", "Energy Transport Use", "binary_results"),
    ("Binary", "Sustainable Investing", "Sustainable Investing", "binary"),
    ("Binary", "Environment Fines/litigation", "Environmental Fines", "binary"),
    ("Solid/Liquid Waste", "Policy", "Solid/Liquid Waste", "Policy"),
    ("Solid/Liquid Waste", "Implementation", "Solid/Liquid Waste", "Implementation"),
    ("Solid/Liquid Waste", "Current - Narrow", "Solid/Liquid Waste", "Current_Narrow"),
    ("Solid/Liquid Waste", "Current - Broad", "Solid/Liquid Waste", "Current_Broad"),
    ("Solid/Liquid Waste", "Past Internal", "Solid/Liquid Waste", "Past_Internal"),
    ("Solid/Liquid Waste", "Future", "Solid/Liquid Waste", "Future"),
    ("Solid/Liquid Waste", "External", "Solid/Liquid Waste", "External"),
    ("Solid/Liquid Waste", "Sustainable Packaging", "Solid/Liquid Waste", "Bonus"),
    ("Solid/Liquid Waste", "Waste-Total", "Solid/Liquid Waste", "TOTAL"),
    ("Emissions", "Policy", "Emissions", "Policy"),
    ("Emissions", "Implementation", "Emissions", "Implementation"),
    ("Emissions", "Current - Narrow", "Emissions", "Current_Narrow"),
    ("Emissions", "Current - Broad", "Emissions", "Current_Broad"),
    ("Emissions", "Past Internal", "Emissions", "Past_Internal"),
    ("Emissions", "Future", "Emissions", "Future"),
    ("Emissions", "External", "Emissions", "External"),
    ("Emissions", "Scope 1", "Emissions", "Scope1"),
    ("Emissions", "Scope 2", "Emissions", "Scope2"),
    ("Emissions", "Scope 3", "Emissions", "Scope3"),
    ("Emissions", "Emissions Offsets/credits/trading", "Emissions", "OffsetBonus"),
    ("Emissions", "Emissions-Total", "Emissions", "TOTAL"),
    ("Toxic Spills", "Policy", "Toxic Spills", "Policy"),
    ("Toxic Spills", "Implementation", "Toxic Spills", "Implementation"),
    ("Toxic Spills", "Current - Narrow", "Toxic Spills", "Current_Narrow"),
    ("Toxic Spills", "Current - Broad", "Toxic Spills", "Current_Broad"),
    ("Toxic Spills", "Past Internal", "Toxic Spills", "Past_Internal"),
    ("Toxic Spills", "Future", "Toxic Spills", "Future"),
    ("Toxic Spills", "External", "Toxic Spills", "External"),
    ("Toxic Spills", "Spills-Total", "Toxic Spills", "TOTAL"),
    ("Water Management", "Policy", "Water Management", "Policy"),
    ("Water Management", "Implementation", "Water Management", "Implementation"),
    ("Water Management", "Current - Narrow", "Water Management", "Current_Narrow"),
    ("Water Management", "Current - Broad", "Water Management", "Current_Broad"),
    ("Water Management", "Past Internal", "Water Management", "Past_Internal"),
    ("Water Management", "Future", "Water Management", "Future"),
    ("Water Management", "External", "Water Management", "External"),
    ("Water Management", "Water-Total", "Water Management", "TOTAL"),
    ("Energy for Infrastructure Mix", "Policy", "Energy Infrastructure Mix", "Policy"),
    ("Energy for Infrastructure Mix", "Implementation", "Energy Infrastructure Mix", "Implementation"),
    ("Energy for Infrastructure Mix", "Current - Narrow", "Energy Infrastructure Mix", "Current_Narrow"),
    ("Energy for Infrastructure Mix", "Current - Broad", "Energy Infrastructure Mix", "Current_Broad"),
    ("Energy for Infrastructure Mix", "Past Internal", "Energy Infrastructure Mix", "Past_Internal"),
    ("Energy for Infrastructure Mix", "Future", "Energy Infrastructure Mix", "Future"),
    ("Energy for Infrastructure Mix", "External", "Energy Infrastructure Mix", "External"),
    ("Energy for Infrastructure Mix", "Energy-Total", "Energy Infrastructure Mix", "TOTAL"),
    ("Energy for Transport Mix", "Policy", "Energy Transport Mix", "Policy"),
    ("Energy for Transport Mix", "Implementation", "Energy Transport Mix", "Implementation"),
    ("Energy for Transport Mix", "Current - Narrow", "Energy Transport Mix", "Current_Narrow"),
    ("Energy for Transport Mix", "Current - Broad", "Energy Transport Mix", "Current_Broad"),
    ("Energy for Transport Mix", "Past Internal", "Energy Transport Mix", "Past_Internal"),
    ("Energy for Transport Mix", "Future", "Energy Transport Mix", "Future"),
    ("Energy for Transport Mix", "External", "Energy Transport Mix", "External"),
    ("Energy for Transport Mix", "Fuel-Total", "Energy Transport Mix", "TOTAL"),
    ("Other Resources", "Policy", "Other Resources", "Policy"),
    ("Other Resources", "Implementation", "Other Resources", "Implementation"),
    ("Other Resources", "Current - Narrow", "Other Resources", "Current_Narrow"),
    ("Other Resources", "Current - Broad", "Other Resources", "Current_Broad"),
    ("Other Resources", "Past Internal", "Other Resources", "Past_Internal"),
    ("Other Resources", "Future", "Other Resources", "Future"),
    ("Other Resources", "External", "Other Resources", "External"),
    ("Other Resources", "Other-Total", "Other Resources", "TOTAL"),
    ("Other Resources", "Other (Type)", None, "OTHER_TYPE"),
    (None, "Environment Total", None, "ENV_TOTAL"),
]

_META_HEADERS = [
    "Company Name", "Report Year", "Report Type", "Date",
    "Analyst 1", "Analyst 2", "Country", "Global Rank", "Fiscal Year"
]

_NO_JUST = {"TOTAL", "ENV_TOTAL", "OTHER_TYPE", "binary_results"}


def _thin():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)


def _apply(cell, value=None, font=None, fill=None, align=None):
    if value is not None: cell.value = value
    if font:  cell.font = font
    if fill:  cell.fill = fill
    if align: cell.alignment = align
    cell.border = _thin()


def extract_json_from_text(text):
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        pass
    try:
        # Dynamic construction to prevent triple-backtick parsing errors
        fence = '`' * 3
        clean = re.sub(f"{fence}(?:json)?", "", text).replace(fence, "").strip()
        return json.loads(clean)
    except json.JSONDecodeError:
        pass
    try:
        match = re.search(r"\{.*\}", text, re.DOTALL)
        if match:
            return json.loads(match.group())
    except (json.JSONDecodeError, AttributeError):
        pass
    return None


def calculate_pir_points(topic_data):
    if topic_data.get("Scoring_Method") != "PIR":
        return topic_data.get("Points", 0)
    bd = topic_data.get("PIR_Breakdown", {})
    return sum(bd.get(k, 0) for k in [
        "Policy", "Implementation", "Current_Narrow", "Current_Broad",
        "Past_Internal", "Future", "External", "Bonus"
    ])


def build_lookup(all_topics):
    lookup = {}
    for t in all_topics:
        name = str(t.get("Topic", "")).strip()
        if not name:
            continue
        bd = t.get("PIR_Breakdown", {}) if isinstance(t.get("PIR_Breakdown"), dict) else {}

        entry = lookup.setdefault(name, {
            "method": t.get("Scoring_Method", ""),
            "justifications": t.get("Justifications", {}),
            "Points": 0
        })

        pts = t.get("Points", 0) or 0

        if pts >= entry["Points"]:
            entry["Points"] = pts
            entry["justifications"] = t.get("Justifications", {})

        if entry["method"] == "PIR":
            for k in ["Policy", "Implementation", "Current_Narrow", "Current_Broad",
                      "Past_Internal", "Future", "External", "Bonus",
                      "Scope1", "Scope2", "Scope3", "OffsetBonus"]:
                entry[k] = max(entry.get(k, 0), bd.get(k, 0) or 0)

    return lookup


def export_wide_format(all_topics, output_path):
    lookup = build_lookup(all_topics)

    # Hand-made aesthetic colors
    HDR_FILL = PatternFill("solid", fgColor="DDEBF7")  # Light blue
    SUB_FILL = PatternFill("solid", fgColor="BDD7EE")  # Slightly darker light blue
    JUST_FILL = PatternFill("solid", fgColor="E2EFDA")  # Very light green for justification cols
    NO_FILL = PatternFill(fill_type=None)  # Blank for metadata
    TOT_FILL = PatternFill("solid", fgColor="FFF2CC")  # Light yellow for totals

    # All text is black to look standard
    W = Font(name="Arial", bold=True, color="000000", size=9)
    D = Font(name="Arial", bold=True, color="000000", size=9)
    DF = Font(name="Arial", size=9, color="000000")
    DJ = Font(name="Arial", size=8, italic=True, color="404040")

    C = Alignment(horizontal="center", vertical="center", wrap_text=True)
    L = Alignment(horizontal="left", vertical="center", wrap_text=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Main Scoring"
    ws.row_dimensions[1].height = 20
    ws.row_dimensions[2].height = 45
    ws.row_dimensions[3].height = 30
    ws.row_dimensions[4].height = 60

    # Metadata Headers
    for i, h in enumerate(_META_HEADERS, 1):
        _apply(ws.cell(3, i), h, font=D, fill=NO_FILL, align=C)
        ws.column_dimensions[get_column_letter(i)].width = 14
    for i in range(1, 10):
        _apply(ws.cell(4, i), font=DF, align=L)

    col = 10
    grp_start = {}
    grp_end = {}
    data_cols = []
    score_cols_grp = {}
    prev_grp = None
    current_grp = None

    for (grp, subhdr, topic, sub_key) in _SCHEMA:
        if grp and grp != prev_grp:
            if prev_grp and prev_grp in grp_start:
                grp_end[prev_grp] = col - 1
            grp_start[grp] = col
            prev_grp = grp
            current_grp = grp

        is_total = sub_key in _NO_JUST or "Total" in subhdr

        # Score Column Header
        _apply(ws.cell(2, col), subhdr,
               font=W,
               fill=TOT_FILL if is_total else SUB_FILL,
               align=C)
        ws.column_dimensions[get_column_letter(col)].width = 9 if not is_total else 13
        data_cols.append((col, topic, sub_key, False))

        if sub_key not in _NO_JUST and "Total" not in subhdr and current_grp:
            score_cols_grp.setdefault(current_grp, []).append(col)

        col += 1

        # Restoring the separate Justification Column
        if sub_key not in _NO_JUST:
            _apply(ws.cell(2, col), subhdr + "\nJustification",
                   font=D,
                   fill=JUST_FILL, align=C)
            ws.column_dimensions[get_column_letter(col)].width = 35
            data_cols.append((col, topic, sub_key, True))
            col += 1

    if prev_grp and prev_grp in grp_start:
        grp_end[prev_grp] = col - 1

    _apply(ws.cell(1, 1), "ESG Rubric Scores", font=W, fill=NO_FILL, align=C)
    for grp, sc in grp_start.items():
        ec = grp_end.get(grp, sc)
        sl, el = get_column_letter(sc), get_column_letter(ec)
        if sc != ec:
            ws.merge_cells(f"{sl}1:{el}1")
        _apply(ws.cell(1, sc), grp, font=W, fill=HDR_FILL, align=C)

    for c in range(10, col):
        _apply(ws.cell(3, c), font=DF, fill=NO_FILL, align=C)

    def get_val(topic, sub_key):
        e = lookup.get(topic, {})
        if sub_key == "binary":
            return e.get("Points", 0) or 0
        elif sub_key == "binary_policy":
            return 1 if (e.get("Points", 0) or 0) >= 1 else 0
        elif sub_key in ("binary_results", "TOTAL", "ENV_TOTAL", "OTHER_TYPE"):
            return None
        elif sub_key in ("Scope1", "Scope2", "Scope3", "OffsetBonus"):
            return e.get(sub_key, 0) or 0
        else:
            return e.get(sub_key, 0) or 0

    for (dc, topic, sub_key, is_just) in data_cols:
        cell = ws.cell(4, dc)

        if is_just:
            just_dict = lookup.get(topic, {}).get("justifications", {}) if topic else {}
            if "binary" in sub_key:
                just_text = just_dict.get("Binary", "")
            else:
                just_text = just_dict.get(sub_key, "")

            _apply(cell, just_text or None, font=DJ, fill=NO_FILL, align=L)

        elif sub_key == "TOTAL":
            best_grp = None
            best_dist = 9999
            for g, cols in score_cols_grp.items():
                if cols:
                    dist = dc - max(cols)
                    if 0 < dist < best_dist:
                        best_dist = dist
                        best_grp = g
            if best_grp and score_cols_grp.get(best_grp):
                refs = "+".join(get_column_letter(c) + "4" for c in score_cols_grp[best_grp])
                _apply(cell, f"={refs}",
                       font=Font(name="Arial", bold=True, size=9), fill=TOT_FILL, align=C)

        elif sub_key == "ENV_TOTAL":
            tot_cols = [c for (c, t, s, ij) in data_cols if s == "TOTAL" and not ij]
            bin_cols = [c for (c, t, s, ij) in data_cols
                        if "binary" in s and "results" not in s and not ij]
            refs = "+".join(get_column_letter(c) + "4" for c in tot_cols + bin_cols)
            _apply(cell, f"={refs}",
                   font=Font(name="Arial", bold=True, color="000000", size=10),
                   fill=TOT_FILL, align=C)

        elif sub_key == "OTHER_TYPE":
            _apply(cell, font=DF, align=L)

        else:
            val = get_val(topic, sub_key) if topic else 0
            _apply(cell, val if val else 0, font=DF, align=C)

    ws.freeze_panes = "J4"
    wb.save(output_path)


# ── MAIN ──────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    if not API_KEY:
        print("\n✗ Error: ANTHROPIC_API_KEY environment variable not found.")
        print("Please export it in your terminal before running:")
        print('export ANTHROPIC_API_KEY="your-key-here"\n')
        sys.exit(1)

    pdf_path = sys.argv[1] if len(sys.argv) > 1 else "sample_report.pdf"

    while True:
        REPORTING_YEAR = input("\nEnter the reporting year for this document (e.g. 2023): ").strip()
        if re.match(r'^\d{4}$', REPORTING_YEAR):
            break
        print("  Please enter a valid 4-digit year.")

    client = anthropic.Anthropic(api_key=API_KEY)

    print(f"\n[1/3] Extracting text locally from {pdf_path}...")
    doc = fitz.open(pdf_path)

    full_text = ""
    for page_num, page in enumerate(doc, start=1):
        text = page.get_text()
        if text.strip():
            full_text += f"\n\n--- PAGE {page_num} ---\n\n{text}"

    print(f"[2/3] Sending text to {MODEL_NAME}. This usually takes 30-60 seconds...")
    start = time.time()

    prompt = MASTER_RULES.format(REPORTING_YEAR=REPORTING_YEAR)

    response = client.messages.create(
        model=MODEL_NAME,
        max_tokens=16000,
        temperature=0.0,
        system=prompt,
        messages=[
            {
                "role": "user",
                "content": f"Here is the report text for {REPORTING_YEAR}. Please evaluate it and return the strict JSON array.\n\n{full_text}"
            }
        ]
    )

    elapsed = round(time.time() - start, 1)
    print(f"      Done in {elapsed}s.")

    print("[3/3] Parsing and exporting...")
    raw_response = response.content[0].text
    parsed = extract_json_from_text(raw_response)

    if parsed and parsed.get("topics"):
        all_topics = parsed["topics"]
        for t in all_topics:
            t["Points"] = calculate_pir_points(t)

        export_wide_format(all_topics, "ESG_Rubric_Scores_CLAUDE.xlsx")
        print(f"\n✓ SUCCESS! Exported to ESG_Rubric_Scores_CLAUDE.xlsx")
    else:
        print("\n✗ Failed to find scorable topics or parse the JSON.")
        print("Raw response preview:")
        print(raw_response[:500])