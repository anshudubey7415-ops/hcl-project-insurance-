"""Generate a polished 6-section Word capstone report (HCL_Insurance_Project_Report.docx)
grounded strictly in verified executed outputs from insurance_ML_Project_SOLUTION.ipynb.
"""
import base64
import io
import json
import pathlib
import tempfile

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = pathlib.Path(__file__).resolve().parent
NB_PATH = ROOT / "insurance_ML_Project_SOLUTION.ipynb"
OUT_DOCX = ROOT / "HCL_Insurance_Project_Report.docx"

# Color palette (Corporate Navy & Teal)
NAVY = RGBColor(0x1B, 0x36, 0x5D)
TEAL = RGBColor(0x0E, 0x7C, 0x7B)
SLATE = RGBColor(0x33, 0x41, 0x55)
MUTED = RGBColor(0x64, 0x74, 0x8B)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
HEX_NAVY = "1B365D"
HEX_TEAL = "0E7C7B"
HEX_LIGHT = "F1F5F9"
HEX_CALLOUT = "EEF6F6"
HEX_BORDER = "CBD5E1"
HEX_HIGHLIGHT = "E6F4EA"


def set_cell_shading(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_table_borders(table, color=HEX_BORDER, sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def add_bottom_border(paragraph, color=HEX_TEAL, sz="12"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)


def add_field(run, field_text: str):
    fldChar1 = parse_xml(rf'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    instrText = parse_xml(rf'<w:instrText {nsdecls("w")} xml:space="preserve"> {field_text} </w:instrText>')
    fldChar2 = parse_xml(rf'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>')
    fldChar3 = parse_xml(rf'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_h1(doc, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(15.5)
    r.font.bold = True
    r.font.color.rgb = NAVY
    add_bottom_border(p, HEX_TEAL, "10")
    return p


def add_h2(doc, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.color.rgb = TEAL
    return p


def add_body(doc, text: str, space_after=5, bold_prefix: str = None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(10)
        rb.font.bold = True
        rb.font.color.rgb = NAVY
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    r.font.color.rgb = SLATE
    return p


def add_bullet(doc, lead: str, text: str):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(lead)
    rb.font.name = "Calibri"
    rb.font.size = Pt(9.8)
    rb.font.bold = True
    rb.font.color.rgb = NAVY
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(9.8)
    r.font.color.rgb = SLATE
    return p


def add_callout(doc, title: str, body: str, fill_hex=HEX_CALLOUT, border_hex=HEX_TEAL):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(6.9)
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)
    set_cell_shading(cell, fill_hex)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/>'
        f'<w:left w:val="single" w:sz="20" w:space="0" w:color="{border_hex}"/>'
        f'<w:bottom w:val="none"/>'
        f'<w:right w:val="none"/>'
        f"</w:tcBorders>"
    )
    tcPr.append(borders)
    margins = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        '<w:top w:w="100" w:type="dxa"/>'
        '<w:left w:w="160" w:type="dxa"/>'
        '<w:bottom w:w="100" w:type="dxa"/>'
        '<w:right w:w="140" w:type="dxa"/>'
        "</w:tcMar>"
    )
    tcPr.append(margins)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title + "  ")
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.8)
    rt.font.bold = True
    rt.font.color.rgb = NAVY
    rb = p.add_run(body)
    rb.font.name = "Calibri"
    rb.font.size = Pt(9.5)
    rb.font.color.rgb = SLATE
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_styled_table(doc, headers, rows, col_widths=None, alignments=None, highlight_rows=None, font_size=8.8):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths:
            cell.width = Inches(col_widths[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, HEX_NAVY)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        if alignments:
            p.alignment = alignments[j]
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE

    # Data rows
    for i, row_data in enumerate(rows):
        tr = tbl.rows[i + 1]
        tr._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        bg = HEX_HIGHLIGHT if i in highlight_rows else (HEX_LIGHT if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = tr.cells[j]
            if col_widths:
                cell.width = Inches(col_widths[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, bg)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2.5)
            p.paragraph_format.space_after = Pt(2.5)
            if alignments:
                p.alignment = alignments[j]
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = (i in highlight_rows and j == 0)
            r.font.color.rgb = NAVY if (i in highlight_rows and j == 0) else SLATE

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def extract_notebook_pngs(nb_path: pathlib.Path, cell_indices):
    """Extract embedded PNG bytes from specific executed notebook cells."""
    nb = json.loads(nb_path.read_text(encoding="utf-8"))
    images = {}
    for idx in cell_indices:
        cell = nb["cells"][idx]
        for out in cell.get("outputs", []):
            data = out.get("data", {})
            if "image/png" in data:
                b64 = data["image/png"]
                if isinstance(b64, list):
                    b64 = "".join(b64)
                images[idx] = base64.b64decode(b64)
                break
    return images


def add_figure(doc, img_bytes: bytes, caption: str, width_in=5.8):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(io.BytesIO(img_bytes), width=Inches(width_in))

    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before = Pt(0)
    cap.paragraph_format.space_after = Pt(6)
    rc = cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(8.5)
    rc.font.italic = True
    rc.font.color.rgb = MUTED


def build_report():
    doc = Document()

    # Page margins (0.8 in sides, 0.7 in top/bottom for crisp executive density)
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.different_first_page_header_footer = True

    # Running Header & Footer (pages 2+)
    hdr = section.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("HCL Capstone Report  |  Insurance Fraud Detection & Settlement Estimation")
    hr.font.name = "Calibri"
    hr.font.size = Pt(8.5)
    hr.font.color.rgb = MUTED

    ftr = section.footer
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = fp.add_run("Page ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(8.5)
    r1.font.color.rgb = MUTED
    rp = fp.add_run()
    rp.font.name = "Calibri"
    rp.font.size = Pt(8.5)
    rp.font.color.rgb = MUTED
    add_field(rp, "PAGE")
    r2 = fp.add_run(" of ")
    r2.font.name = "Calibri"
    r2.font.size = Pt(8.5)
    r2.font.color.rgb = MUTED
    rn = fp.add_run()
    rn.font.name = "Calibri"
    rn.font.size = Pt(8.5)
    rn.font.color.rgb = MUTED
    add_field(rn, "NUMPAGES")

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10)
    normal.font.color.rgb = SLATE

    # Extract verified inline figures straight from executed notebook
    imgs = extract_notebook_pngs(NB_PATH, [65, 75, 84, 204, 209, 214, 233])

    # ==================== COVER PAGE ====================
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner.autofit = False
    banner.columns[0].width = Inches(6.9)
    bc = banner.cell(0, 0)
    bc.width = Inches(6.9)
    set_cell_shading(bc, HEX_NAVY)
    bc._tc.get_or_add_tcPr().append(parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        '<w:top w:w="360" w:type="dxa"/><w:left w:w="320" w:type="dxa"/>'
        '<w:bottom w:w="360" w:type="dxa"/><w:right w:w="320" w:type="dxa"/>'
        "</w:tcMar>"
    ))
    bp0 = bc.paragraphs[0]
    rk = bp0.add_run("HCL MACHINE LEARNING CAPSTONE PROJECT")
    rk.font.name = "Calibri"
    rk.font.size = Pt(10.5)
    rk.font.bold = True
    rk.font.color.rgb = RGBColor(0x99, 0xE2, 0xE0)
    bp0.paragraph_format.space_after = Pt(10)

    bp1 = bc.add_paragraph()
    rt = bp1.add_run("Insurance Claim Fraud Detection &\nSettlement Amount Estimation")
    rt.font.name = "Calibri"
    rt.font.size = Pt(24)
    rt.font.bold = True
    rt.font.color.rgb = WHITE
    bp1.paragraph_format.space_after = Pt(8)

    bp2 = bc.add_paragraph()
    rs = bp2.add_run("III Year Engineering  |  Advanced ML Practicum  |  Verified Execution Report")
    rs.font.name = "Calibri"
    rs.font.size = Pt(11.5)
    rs.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(18)

    # Executive Headline KPI Strip
    kpi = doc.add_table(rows=2, cols=4)
    kpi.alignment = WD_TABLE_ALIGNMENT.CENTER
    kpi.autofit = False
    kpi_items = [
        ("5,438", "Clean Claims Audited\n(from 5,566 raw rows)"),
        ("0.8333", "Fraud Precision\n(0.5538 at t = 0.30)"),
        ("0.7113", "Settlement R²\n(Tuned Random Forest)"),
        ("102 / 102", "Questions Executed\n(0 Errors, 22 Plots)"),
    ]
    for j, (big, sub) in enumerate(kpi_items):
        c_top = kpi.cell(0, j)
        c_bot = kpi.cell(1, j)
        c_top.width = Inches(1.725)
        c_bot.width = Inches(1.725)
        set_cell_shading(c_top, HEX_CALLOUT)
        set_cell_shading(c_bot, HEX_CALLOUT)
        p0 = c_top.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_before = Pt(8)
        p0.paragraph_format.space_after = Pt(2)
        rb = p0.add_run(big)
        rb.font.name = "Calibri"
        rb.font.size = Pt(20)
        rb.font.bold = True
        rb.font.color.rgb = TEAL
        p1 = c_bot.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after = Pt(8)
        rsub = p1.add_run(sub)
        rsub.font.name = "Calibri"
        rsub.font.size = Pt(8.5)
        rsub.font.color.rgb = SLATE
    set_table_borders(kpi, HEX_TEAL, "6")

    doc.add_paragraph().paragraph_format.space_after = Pt(18)

    # Metadata block
    meta_rows = [
        ("Domain & Dataset", "Insurance — insurance_fraud_claims.csv (5,566 raw rows × 25 columns)"),
        ("Classification Target", "fraud_flag (1 = Fraudulent, 0 = Genuine; 3.83:1 class imbalance)"),
        ("Regression Target", "claim_settlement_amount (continuous payout in currency units)"),
        ("Required Algorithms", "Logistic Regression, Linear Regression, Decision Tree, Random Forest, KNN, Naive Bayes"),
        ("Bonus Enhancements", "Logistic Regression (class_weight='balanced'), Soft Voting Ensemble, Threshold Sweep"),
        ("Primary Solution Notebook", "insurance_ML_Project_SOLUTION.ipynb (239 cells; 102/102 executed; 0 errors)"),
        ("Runtime Environment", "Python 3.14.0 (.venv), pandas 3.1.2, numpy 2.6.0, scikit-learn 1.10.0"),
        ("Report Date", "December 31, 2026"),
    ]
    add_styled_table(
        doc,
        ["Project Attribute", "Verified Detail"],
        meta_rows,
        col_widths=[2.1, 4.8],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=9.5,
    )

    doc.add_paragraph().paragraph_format.space_after = Pt(12)
    add_callout(
        doc,
        "Data Integrity Guarantee:",
        "Every count, metric, chart, and feature importance reported in this document is taken verbatim from the "
        "fully executed insurance_ML_Project_SOLUTION.ipynb notebook. No numbers have been estimated or fabricated.",
    )

    doc.add_page_break()

    # ==================== SECTION 1 ====================
    add_h1(doc, "1. Project Overview & Problem Statement")
    add_body(
        doc,
        "A composite insurer underwriting Auto, Health, Property, and Life policies through Direct, Agent, Broker, "
        "and Online distribution channels has experienced upward loss-ratio drift across three regional clusters "
        "even though headline claim-frequency metrics remained flat. The fraud investigation unit suspects a subset "
        "of high-severity, delayed-reporting claims is responsible—claims that individually clear existing rule-based "
        "red flags (police report filed, witness present, single previous claim) yet collectively display a "
        "claim-to-sum-insured profile inconsistent with stated incident severity.",
    )
    add_body(
        doc,
        "Separately, the Chief Actuary seeks to retire a spreadsheet-based settlement reserving heuristic that "
        "over-reserves minor claims and under-reserves total-loss claims. Both initiatives depend on first "
        "reconciling a legacy claims-administration extract produced during a hurried policy-administration-system "
        "cutover.",
    )
    add_h2(doc, "Project Objectives & Brief Target Performance Bar")
    add_bullet(doc, "Data Audit & Reconciliation: ", "Identify and remediate duplicates, missingness, text-formatted currency values, mixed date formats, casing/whitespace inconsistencies, category spelling typos, impossible domain values, and extreme outliers without introducing target leakage.")
    add_bullet(doc, "Binary Fraud Classification (fraud_flag): ", "Build a classifier materially outperforming rigid red-flag rules. Brief stretch targets: Accuracy ≥ 85%, ROC-AUC ≥ 0.82, Precision (Fraud=1) ≥ 0.55.")
    add_bullet(doc, "Settlement Amount Regression (claim_settlement_amount): ", "Build a regressor replacing manual reserving spreadsheets. Brief stretch targets: R² ≥ 0.70, RMSE ≤ 25,000 currency units.")
    add_bullet(doc, "Imbalance Handling & Interpretability: ", "Diagnose class imbalance explicitly via class weighting and decision-threshold tuning, and translate model drivers into plain-language SIU and actuarial recommendations.")

    # ==================== SECTION 2 ====================
    add_h1(doc, "2. Dataset & Data Quality Cleaning")
    add_body(
        doc,
        "The raw extract insurance_fraud_claims.csv contains 5,566 rows × 25 columns (shallow memory: 1.062 MB; "
        "deep memory: 4.540 MB). A systematic end-to-end audit uncovered eight distinct anomaly categories before "
        "modeling began, all remediated in Sections 1–7 of the solution notebook.",
    )

    cleaning_rows = [
        ("Exact duplicate rows", "66 rows (1.19%)", "Removed via drop_duplicates() & reset index → 5,500 rows (5,500 unique policy_id)."),
        ("Missing values (6 columns)", "1,750 rows with ≥1 NaN", "days_to_report_claim: 428 (7.78%), annual_premium: 372 (6.76%), occupation_risk_category: 360 (6.55%), credit_score: 327 (5.95%), sum_insured: 296 (5.38%), incident_severity: 220 (4.00%). Imputed via SimpleImputer (median for 10 numeric, most_frequent for 11 categorical) → 0 NaNs."),
        ("Currency-formatted text", "825 rows (15.00%)", "claim_amount_requested held '$' / 'INR' / commas. Cleaned via regex to float64 with 0 new NaNs introduced."),
        ("Casing & stray whitespace", "2,200 cell mismatches", "Standardized policy_type (16 → 4: Auto, Health, Life, Property) and region (20 → 5: Central, East, North, South, West)."),
        ("Spelling typos", "209 rows (3.80%)", "Mapped incident_severity typos: 'Moderat' (120, 2.18%) → 'Moderate'; 'Majro' (89, 1.62%) → 'Major'."),
        ("Multi-format dates", "1,650 / 5,500 failed naive", "Naive pd.to_datetime() coerced 1,650 rows to NaT. Ordered multi-format parser parsed 5,438 / 5,438 clean dates (2023-01-01 to 2026-04-14; median 2024-08-26)."),
        ("Physically impossible values", "62 unique rows (1.13%)", "Dropped corrupted cutover rows: customer_age outside [18, 100] (25), claim_amount_requested < 0 (24), sum_insured <= 0 (13) → 5,438 clean rows."),
        ("Extreme outliers (winsorized)", "51 upper-tail rows", "Capped sum_insured at 1.5×IQR upper fence 1,731,305.29 (down from max 14,047,955.68). Lower fence clamped to 0.00 (0 capped below)."),
    ]
    add_styled_table(
        doc,
        ["Anomaly Category", "Verified Impact", "Remediation Applied"],
        cleaning_rows,
        col_widths=[1.7, 1.55, 3.65],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=8.4,
    )

    add_body(
        doc,
        "Outliers in annual_premium (25 rows, 0.46%), claim_amount_requested (49 rows, 0.90%), and "
        "days_to_report_claim (313 rows, 5.76%) were intentionally retained because extreme delays and high "
        "requested amounts represent legitimate fraud and severity signals rather than corruption.",
        space_after=4,
    )

    if 65 in imgs:
        add_figure(doc, imgs[65], "Figure 1: sum_insured before and after 1.5×IQR winsorization (51 upper-tail records capped at 1,731,305.29).", width_in=5.9)

    add_h2(doc, "Target Profiles (Post-Cleaning, n = 5,438)")
    add_bullet(doc, "Classification Target (fraud_flag): ", "4,311 Genuine (79.28%) vs. 1,127 Fraudulent (20.72%) — a 3.83 : 1 imbalance ratio.")
    add_bullet(doc, "Regression Target (claim_settlement_amount): ", "Mean = 101,873.41, Median = 88,428.49, Max = 481,601.60, Skewness = 0.899 (moderately right-skewed).")
    add_bullet(doc, "Key EDA Differences (Genuine vs. Fraudulent Means): ", "claim_amount_requested (159,834.07 vs. 198,068.77), sum_insured (745,018.72 vs. 556,082.96), days_to_report_claim (3.91 vs. 4.16), claim_settlement_amount (112,062.88 vs. 62,896.64), customer_age (48.38 vs. 48.44). Fraud rate by gender: Male 21.43% (578/2,697) vs. Female 20.03% (549/2,741).")

    if 75 in imgs:
        add_figure(doc, imgs[75], "Figure 2: Distribution of fraud_flag across 5,438 clean claims (3.83 : 1 imbalance ratio).", width_in=4.3)
    if 84 in imgs:
        add_figure(doc, imgs[84], "Figure 3: Correlation heatmap of numeric features (claim_amount_requested shows strongest link to settlement amount at r = 0.535).", width_in=5.2)

    # ==================== SECTION 3 ====================
    add_h1(doc, "3. Feature Engineering & Algorithms Used")
    add_body(
        doc,
        "To capture relative risk and reporting-delay interactions absent from raw columns—strictly without using "
        "claim_settlement_amount (preventing target leakage)—seven engineered features were added before dropping "
        "policy_id and one-hot encoding 12 categorical variables (drop_first=True), yielding 48 purely numeric "
        "predictor features (34 int64, 16 float64 including both targets). Data was split 80/20 (4,350 train / "
        "1,088 test; stratified for classification: train 20.74%, test 20.68% fraud rate). StandardScaler was fit "
        "exclusively on training data for scale-sensitive algorithms.",
    )

    fe_rows = [
        ("days_since_reference", "Date Extraction", "max(date_of_claim) − date_of_claim in days (range: 0–1,199; ref: 2026-04-14)."),
        ("claim_to_sum_insured_ratio", "Domain Ratio", "claim_amount_requested / (sum_insured + 1). Median 0.2158, mean 0.7270, max 128.84."),
        ("premium_to_sum_insured_ratio", "Domain Ratio", "annual_premium / (sum_insured + 1). Median 0.0258, mean 0.0789, max 2.2436."),
        ("claim_per_tenure_year", "Domain Ratio", "claim_amount_requested / (policy_tenure_years + 1). Median 28,474.52, mean 50,139.51."),
        ("severity_delay_risk", "Interaction", "Ordinal severity (Minor=1 … Total Loss=4) × days_to_report_claim. Median 4.0, max 100.0."),
        ("claim_amount_x_delay", "Interaction", "claim_amount_requested × days_to_report_claim. Median 329,146.32, mean 656,268.13."),
        ("policy_tenure_bin", "Quantile Binning", "pd.qcut(q=4): Low (1,379), Medium (1,374), High (1,334), Very High (1,351)."),
    ]
    add_styled_table(
        doc,
        ["Engineered Feature", "Type", "Definition & Verified Range"],
        fe_rows,
        col_widths=[1.95, 1.15, 3.8],
        font_size=8.4,
    )

    add_h2(doc, "Algorithm Families Trained (100% Brief Completeness)")
    algo_rows = [
        ("Logistic Regression", "Classification", "Default (max_iter=1000) & class_weight='balanced'; scaled features"),
        ("Linear Regression", "Regression", "Baseline OLS regressor on scaled features"),
        ("Decision Tree", "Both Tasks", "Classifier (max_depth=6 vs None overfitting test) & Regressor (max_depth=8); unscaled"),
        ("Random Forest", "Both Tasks", "Classifier (300 trees, depth=10; GridSearchCV tuned) & Regressor (300 trees, depth=12; tuned)"),
        ("K-Nearest Neighbours (KNN)", "Both Tasks", "Classifier (k=5 & odd-k elbow 1–25) & Regressor (k=7); scaled features"),
        ("Naive Bayes (GaussianNB)", "Classification", "Scaled features; evaluated correlation violations of independence assumption"),
        ("Soft Voting Ensemble", "Classification", "Extra ensemble: LR + RF + NB inside leak-free StandardScaler Pipelines"),
    ]
    add_styled_table(
        doc,
        ["Algorithm Family", "Task(s)", "Configuration & Preprocessing"],
        algo_rows,
        col_widths=[2.0, 1.15, 3.75],
        font_size=8.4,
    )

    add_body(
        doc,
        "Additional diagnostic checks verified skewness reduction (claim_to_sum_insured_ratio dropped from 21.588 "
        "to 3.485 under np.log1p()) and tested a two-way interaction sum_insured × discount_percent on a separate "
        "analysis copy (r = −0.1392 with fraud_flag vs. −0.2009 for sum_insured alone and −0.0039 for discount_percent).",
        space_after=4,
    )

    # ==================== SECTION 4 ====================
    add_h1(doc, "4. Model Performance Summary")
    add_h2(doc, "4.1 Classification Comparison (fraud_flag, n_test = 1,088, Default Threshold = 0.50)")
    clf_rows = [
        ("Logistic Regression (Balanced)", "0.6847", "0.3314", "0.5156", "0.4035", "0.6776"),
        ("Naive Bayes (GaussianNB)", "0.8199", "0.6559", "0.2711", "0.3836", "0.6388"),
        ("Soft Voting Ensemble (LR + RF + NB)", "0.8226", "0.6905", "0.2578", "0.3754", "0.6784"),
        ("Logistic Regression", "0.8290", "0.8000", "0.2311", "0.3586", "0.6779"),
        ("Random Forest (Tuned: depth=14, n=200)", "0.8300", "0.8333", "0.2222", "0.3509", "0.6779"),
        ("Random Forest (Default: depth=10, n=300)", "0.8272", "0.8033", "0.2178", "0.3427", "0.6843"),
        ("Decision Tree (max_depth=6)", "0.8244", "0.7833", "0.2089", "0.3298", "0.6305"),
        ("KNN (k=5)", "0.7987", "0.5455", "0.1600", "0.2474", "0.6155"),
    ]
    add_styled_table(
        doc,
        ["Model (Sorted by Default F1)", "Accuracy", "Precision", "Recall", "F1-Score", "ROC-AUC"],
        clf_rows,
        col_widths=[2.75, 0.82, 0.84, 0.80, 0.82, 0.87],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.RIGHT] * 5,
        highlight_rows={0, 4},
        font_size=8.4,
    )

    add_body(
        doc,
        "Diagnostic notes: Unconstrained Decision Tree (max_depth=None) overfit severely (Train Acc 1.0000 vs. "
        "Test Acc 0.7142, gap 0.2858) compared to max_depth=6 (Train 0.8425 vs. Test 0.8244, gap 0.0181). "
        "KNN elbow search peaked at k=11 for Accuracy (0.8162) and k=3 for F1 (0.3058). Logistic Regression "
        "default confusion matrix: TN=850, FP=13, FN=173, TP=52. GridSearchCV (5-fold, scoring='f1') selected "
        "Random Forest {'max_depth': 14, 'n_estimators': 200} (CV F1 = 0.3266; ΔF1 = +0.0082, ΔROC-AUC = −0.0063 vs. default).",
        space_after=4,
    )

    if 233 in imgs:
        add_figure(doc, imgs[233], "Figure 4: ROC curves across all classification models (held-out test set, n = 1,088).", width_in=5.2)

    add_h2(doc, "4.2 Decision Threshold Sweep — Tuned Random Forest Classifier")
    thresh_rows = [
        ("0.1", "0.2128", "0.9600", "0.3484", "0.2574", "1,015"),
        ("0.2", "0.3228", "0.5422", "0.4046", "0.6700", "378"),
        ("0.3  (Recommended)", "0.5538", "0.3200", "0.4056", "0.8061", "130"),
        ("0.4", "0.7108", "0.2622", "0.3831", "0.8254", "83"),
        ("0.5  (Default)", "0.8333", "0.2222", "0.3509", "0.8300", "60"),
        ("0.6", "0.9000", "0.2000", "0.3273", "0.8300", "50"),
        ("0.7", "0.9545", "0.1867", "0.3123", "0.8300", "44"),
        ("0.8", "0.9474", "0.1600", "0.2738", "0.8244", "38"),
        ("0.9", "0.9091", "0.0889", "0.1619", "0.8097", "22"),
    ]
    add_styled_table(
        doc,
        ["Threshold", "Precision", "Recall", "F1-Score", "Accuracy", "Flagged Claims"],
        thresh_rows,
        col_widths=[1.6, 1.0, 1.0, 1.0, 1.0, 1.3],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.RIGHT] * 5,
        highlight_rows={2},
        font_size=8.4,
    )

    if 204 in imgs:
        add_figure(doc, imgs[204], "Figure 5: Precision-Recall curve for Tuned Random Forest and Balanced Logistic Regression (vs. 0.207 no-skill baseline).", width_in=4.9)

    add_h2(doc, "4.3 Regression Comparison (claim_settlement_amount, n_test = 1,088)")
    reg_rows = [
        ("Random Forest Regressor (Tuned: depth=8, n=200)", "0.7113", "45,625.27", "29,986.97"),
        ("Random Forest Regressor (Default: depth=12, n=300)", "0.7024", "46,322.21", "30,449.41"),
        ("Decision Tree Regressor (max_depth=8)", "0.6328", "51,453.88", "32,741.89"),
        ("Linear Regression", "0.2521", "73,427.40", "52,113.62"),
        ("KNN Regressor (k=7)", "0.1882", "76,503.34", "60,642.38"),
    ]
    add_styled_table(
        doc,
        ["Model (Sorted by R² Descending)", "R²", "RMSE", "MAE"],
        reg_rows,
        col_widths=[3.4, 1.0, 1.25, 1.25],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.RIGHT] * 3,
        highlight_rows={0},
        font_size=8.6,
    )

    add_h2(doc, "4.4 Brief Target Performance Bar Check")
    bar_rows = [
        ("Classification", "Precision (Fraud = 1)", "≥ 0.55", "0.8333 (0.5538 at t = 0.30)", "MET"),
        ("Classification", "Accuracy", "≥ 85.0%", "0.8300 (83.00%)", "Below stretch bar"),
        ("Classification", "ROC-AUC", "≥ 0.82", "0.6843 (default RF)", "Below stretch bar"),
        ("Regression", "R²", "≥ 0.70", "0.7113 (tuned RF)", "MET"),
        ("Regression", "RMSE", "≤ 25,000", "45,625.27 (tuned RF)", "Below stretch bar"),
    ]
    add_styled_table(
        doc,
        ["Task", "Metric", "Brief Target", "Best Verified Score", "Status"],
        bar_rows,
        col_widths=[1.15, 1.45, 1.0, 2.05, 1.25],
        highlight_rows={0, 3},
        font_size=8.4,
    )

    # ==================== SECTION 5 ====================
    add_h1(doc, "5. Key Findings & Business Recommendations")
    add_h2(doc, "5.1 Primary Fraud & Settlement Drivers")
    add_bullet(doc, "Fraud Classification (#1 Driver): ", "Engineered claim_to_sum_insured_ratio ranked #1 across every interpretability method: Logistic Regression (coef = +2.2743), Decision Tree Gini (0.6722), Tuned Random Forest Gini (0.1446), and test-set Permutation Importance (0.0236 ROC-AUC drop).")
    add_bullet(doc, "Gini vs. Permutation Agreement (4/5 Overlap): ", "Both methods agreed on claim_to_sum_insured_ratio, sum_insured (Gini 0.0924 / Perm 0.0140), premium_to_sum_insured_ratio (0.0933 / 0.0127), and claim_per_tenure_year (0.0519 / 0.0058). Permutation importance elevated police_report_filed_Yes (#2, 0.0166) while Gini listed claim_amount_requested (#5, 0.0492).")
    add_bullet(doc, "Settlement Regression Drivers: ", "claim_amount_requested dominates Random Forest Regressor importance (0.7873), followed by claim_to_sum_insured_ratio (0.0320), premium_to_sum_insured_ratio (0.0167), customer_age (0.0156), and sum_insured (0.0151).")
    add_bullet(doc, "Naive Bayes Assumption Check: ", "Strong feature correlations—e.g., days_to_report_claim with severity_delay_risk (|r| = 0.814) and policy_tenure_years with policy_tenure_bin_Very High (|r| = 0.811)—violate GaussianNB conditional independence, explaining its lower ROC-AUC (0.6388).")

    if 209 in imgs:
        add_figure(doc, imgs[209], "Figure 6: Top-10 Gini importance (train) vs. Permutation importance (test ROC-AUC) for Tuned Random Forest.", width_in=6.2)

    add_h2(doc, "5.2 Class Imbalance Handling & Honest Gap Analysis")
    add_bullet(doc, "Threshold Tuning Beats Default 0.50: ", "At default 0.50, Tuned RF misses 77.8% of fraudulent claims (Recall = 0.2222). Lowering the cutoff to 0.30 lifts Recall to 0.3200 (+0.0978), peaks F1 at 0.4056, flags 130 test claims (11.9%), and maintains Precision at 0.5538 (above the 0.55 bar).")
    add_bullet(doc, "Class-Weighted Linear Alternative: ", "Logistic Regression with class_weight='balanced' achieves the highest overall Recall (0.5156, +0.2844 vs. default) and strong F1 (0.4035), at the cost of lower Precision (0.3314)—useful if SIU has broad triage capacity.")
    add_bullet(doc, "Why Stretch Bars Were Not All Reached: ", "The learning curve plateaued at CV F1 = 0.3371 vs. Train F1 = 0.7303 (gap = 0.3931; final step gain = +0.0016). Similarly, 5-fold CV yielded F1 = 0.3369 ± 0.0353 and ROC-AUC = 0.6697 ± 0.0161; 3-seed splits ranged [0.3381, 0.3776] (spread 0.0395). This indicates the current tabular schema—not sample size—limits ROC-AUC and RMSE. High payout variance (up to 481,601.60) keeps RMSE at 45,625.27 despite meeting R² ≥ 0.70.")
    add_bullet(doc, "Sanity & Stress Testing: ", "A synthetic extreme high-risk claim profile correctly triggered fraud_flag = 1 with predicted probability P(fraud=1) = 0.5469.")

    if 214 in imgs:
        add_figure(doc, imgs[214], "Figure 7: Learning curve for Tuned Random Forest Classifier (5-fold CV F1 plateau near 0.3371).", width_in=5.3)

    add_h2(doc, "5.3 Production Risks, Fairness, Drift & Governance Recommendations")
    add_bullet(doc, "Recommended Deployment Architecture: ", "Deploy best_fraud_classifier.pkl (threshold = 0.30) strictly for human-in-the-loop SIU triage, alongside best_settlement_regressor.pkl for actuarial reserve estimation. Wrap preprocessing (SimpleImputer, IQR capping, StandardScaler) inside a single train-only scikit-learn Pipeline before production rollout.")
    add_bullet(doc, "Inference-Time Leakage Prevention: ", "claim_settlement_amount is excluded from both models. Freeze operational intake fields (e.g., police_report_filed, days_to_report_claim) at first-notice-of-loss (FNOL) timestamp so post-outcome updates cannot leak into live scoring.")
    add_bullet(doc, "Data Drift & Concept Drift Monitoring: ", "Track monthly input distributions (missingness rate, currency formatting failures, sum_insured tails, fraud base rate) and rolling Precision/Recall/RMSE as fraudsters adapt tactics. Trigger retraining when PSI or performance drift crosses operational thresholds.")
    add_bullet(doc, "Demographic Fairness Audits: ", "Audit disparate impact and equalized odds across gender (Male fraud rate 21.43% vs. Female 20.03%), customer_age bands, marital_status, and region before allowing any automated action; prohibit auto-denials without investigator review.")
    add_bullet(doc, "Intake Data-Quality Controls: ", "Prevent future cutover anomalies at the source via typed numeric columns, strict ISO-8601 date validation, controlled enum dropdowns for policy_type/region/incident_severity, range constraints (age ∈ [18, 100], amounts ≥ 0), and primary-key deduplication.")
    add_bullet(doc, "Highest-ROI Next Iteration: ", "Enrich feature coverage beyond the legacy extract (adjuster text notes, vendor/repair-shop network graphs, temporal claim velocity) and evaluate gradient-boosted trees with np.log1p()-transformed skewed ratios (e.g., claim_to_sum_insured_ratio).")

    # ==================== SECTION 6 ====================
    add_h1(doc, "6. GitHub Repository & Deliverables")
    add_body(
        doc,
        "The project workspace is organized for full reproducibility using a pinned Python virtual environment (.venv) "
        "and self-contained serialized model artifacts verified via joblib reload assertions.",
    )
    deliv_rows = [
        ("insurance_ML_Project_SOLUTION.ipynb", "Fully executed solution notebook (239 cells, 102/102 code cells, 0 errors, 22 embedded PNG plots)"),
        ("insurance_ML_Project_QUESTIONS.ipynb", "Original starter notebook containing 102 guided questions (hints only)"),
        ("insurance_Project_Brief.docx", "HCL Capstone Project brief, business scenario, and target performance bar"),
        ("insurance_fraud_claims.csv", "Raw synthetic dataset (5,566 rows × 25 columns)"),
        ("best_fraud_classifier.pkl", "Saved tuned RandomForestClassifier (max_depth=14, n_estimators=200)"),
        ("best_settlement_regressor.pkl", "Saved tuned RandomForestRegressor (max_depth=8, n_estimators=200)"),
        ("generate_report.py", "Reproducible Python script that builds this 6-section Word report"),
        ("HCL_Insurance_Project_Report.docx", "This executive Word report with verified tables & embedded figures"),
        ("README.md", "GitHub repository documentation with overview, metrics, drivers & setup guide"),
        ("requirements.txt", "Pinned Python package versions for reproducible execution"),
    ]
    add_styled_table(
        doc,
        ["Deliverable File", "Description"],
        deliv_rows,
        col_widths=[2.55, 4.35],
        font_size=8.4,
    )

    add_h2(doc, "Quick Reproduction Commands")
    add_callout(
        doc,
        "Setup & Run:",
        "python -m venv .venv  →  .venv\\Scripts\\Activate.ps1  →  pip install -r requirements.txt  →  "
        "jupyter notebook insurance_ML_Project_SOLUTION.ipynb  →  python generate_report.py",
    )

    doc.save(OUT_DOCX)
    print(f"Successfully created {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) with {len(imgs)} embedded charts.")


if __name__ == "__main__":
    build_report()
