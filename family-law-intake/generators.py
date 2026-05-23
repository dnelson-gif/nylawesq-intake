"""
Petition document generators — Dawud A. Nelson, Esq.
Produces .docx files matching the attorney's drafted petition style.
"""

import io
from datetime import date
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ── Attorney constants ────────────────────────────────────────────────────────
ATTORNEY_NAME  = "Dawud A. Nelson, Esq."
ATTORNEY_FIRM  = "NY Law Esq."
ATTORNEY_ADDR1 = "41 Madison Avenue, 31st Floor"
ATTORNEY_ADDR2 = "New York, NY 10010"
ATTORNEY_PHONE = "(347) 674-4578"
ATTORNEY_EMAIL = "dawud@nylawesq.com"


# ── Low-level helpers ─────────────────────────────────────────────────────────
def _new_doc() -> Document:
    doc = Document()
    # Margins
    for section in doc.sections:
        section.top_margin    = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin   = Inches(1.25)
        section.right_margin  = Inches(1.25)
    # Default paragraph style
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)
    return doc


def _p(doc, text="", bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.LEFT,
       size=12, space_before=0, space_after=6):
    para = doc.add_paragraph()
    para.alignment = align
    para.paragraph_format.space_before = Pt(space_before)
    para.paragraph_format.space_after  = Pt(space_after)
    if text:
        run = para.add_run(text)
        run.bold   = bold
        run.italic = italic
        run.font.name = "Times New Roman"
        run.font.size = Pt(size)
    return para


def _run(para, text, bold=False, italic=False, size=12):
    run = para.add_run(text)
    run.bold   = bold
    run.italic = italic
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    return run


def _add_separator(doc, char="-", count=65):
    _p(doc, char * count, space_before=0, space_after=0)


def _add_hr(doc):
    """Thin horizontal rule using a border paragraph."""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(4)
    para.paragraph_format.space_after  = Pt(4)
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"),  "single")
    bottom.set(qn("w:sz"),   "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "000000")
    pBdr.append(bottom)
    pPr.append(pBdr)


def _signature_line(doc, label=""):
    """Adds a ________ signature line with an optional label."""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(24)
    para.paragraph_format.space_after  = Pt(2)
    run = para.add_run("____________________________")
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)
    if label:
        lbl = doc.add_paragraph(label)
        lbl.paragraph_format.space_before = Pt(0)
        lbl.paragraph_format.space_after  = Pt(6)
        lbl.runs[0].font.name = "Times New Roman"
        lbl.runs[0].font.size = Pt(12)


def _today_str():
    return date.today().strftime("%B %d, %Y").replace(" 0", " ")


def _fmt_date(d: str) -> str:
    """Convert ISO date (YYYY-MM-DD) to readable format (Month DD, YYYY). Passthrough if not parseable."""
    if not d:
        return "____________"
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m-%d-%Y"):
        try:
            from datetime import datetime as dt
            return dt.strptime(d, fmt).strftime("%B %d, %Y").replace(" 0", " ")
        except ValueError:
            continue
    return d


def _child_count_word(n):
    return "children" if n != 1 else "child"


# ── Shared blocks ─────────────────────────────────────────────────────────────
def _court_header(doc, county, docket_label, petition_title, petitioner_name,
                  petitioner_rel, respondent_name, respondent_rel):
    """Caption block that mirrors the court form header style."""
    # Court title
    p = _p(doc, "FAMILY COURT OF THE STATE OF NEW YORK", bold=True,
           align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0)
    _p(doc, f"COUNTY OF {county.upper()}", bold=True,
       align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    _add_separator(doc, "-", 70)

    # Two-column caption table
    tbl = doc.add_table(rows=1, cols=2)
    tbl.style = "Table Grid"
    tbl.autofit = False
    tbl.columns[0].width = Inches(3.5)
    tbl.columns[1].width = Inches(2.5)

    left_cell  = tbl.rows[0].cells[0]
    right_cell = tbl.rows[0].cells[1]

    # Remove table borders
    for cell in [left_cell, right_cell]:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcBorders = OxmlElement("w:tcBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            border = OxmlElement(f"w:{side}")
            border.set(qn("w:val"), "none")
            tcBorders.append(border)
        tcPr.append(tcBorders)

    def _cell_p(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT):
        p = cell.add_paragraph(text)
        p.alignment = align
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after  = Pt(2)
        for run in p.runs:
            run.bold = bold
            run.font.name = "Times New Roman"
            run.font.size = Pt(12)
        return p

    # Left side
    left_cell.paragraphs[0].clear()
    _cell_p(left_cell, "In The Matter of a Proceeding")
    _cell_p(left_cell, "")
    _cell_p(left_cell, petitioner_name, bold=True)
    _cell_p(left_cell, f"Petitioner")
    _cell_p(left_cell, f"Relationship to child: {petitioner_rel}")
    _cell_p(left_cell, "")
    _cell_p(left_cell, "-against-")
    _cell_p(left_cell, "")
    _cell_p(left_cell, respondent_name, bold=True)
    _cell_p(left_cell, "Respondent")
    _cell_p(left_cell, f"Relationship to child: {respondent_rel}")

    # Right side
    right_cell.paragraphs[0].clear()
    _cell_p(right_cell, "File #:", align=WD_ALIGN_PARAGRAPH.RIGHT)
    _cell_p(right_cell, "Docket #:", align=WD_ALIGN_PARAGRAPH.RIGHT)
    _cell_p(right_cell, "")
    _cell_p(right_cell, petition_title, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)

    _add_separator(doc, "-", 70)
    doc.add_paragraph()


def _attorney_opener(doc, petitioner_name, petition_purpose):
    """Standard attorney allegation opener."""
    p = _p(doc, space_after=6)
    _run(p, f"{ATTORNEY_NAME}, ", bold=True)
    _run(p, "an attorney duly licensed to practice law before all the Courts of the "
           "State of New York, alleges upon information and belief as follows:")
    doc.add_paragraph()
    p2 = _p(doc, space_after=6)
    _run(p2, f"I am the attorney for Petitioner, ")
    _run(p2, petitioner_name, bold=True)
    _run(p2, f", and submit this petition {petition_purpose}.")


def _children_table(doc, names, dobs, addresses, genders):
    """Table of children who are the subject of the proceeding."""
    tbl = doc.add_table(rows=1, cols=5)
    tbl.style = "Table Grid"
    headers = ["Name", "Gender", "Date of Birth", "Current Address", "Name of Person\nWith Whom Child Resides"]
    hdr_row = tbl.rows[0]
    for i, h in enumerate(headers):
        cell = hdr_row.cells[i]
        cell.text = h
        cell.paragraphs[0].runs[0].bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(10)
        cell.paragraphs[0].runs[0].font.name = "Times New Roman"

    for idx in range(len(names)):
        row = tbl.add_row()
        addr = addresses[idx] if idx < len(addresses) else ""
        gen  = genders[idx]   if idx < len(genders)   else ""
        dob  = dobs[idx]      if idx < len(dobs)       else ""
        row.cells[0].text = names[idx]
        row.cells[1].text = gen
        row.cells[2].text = dob
        row.cells[3].text = addr
        row.cells[4].text = names[idx].split()[0] if names[idx] else ""  # first name placeholder; attorney fills in person with whom child resides

        for cell in row.cells:
            for para in cell.paragraphs:
                for run in para.runs:
                    run.font.size = Pt(10)
                    run.font.name = "Times New Roman"

    doc.add_paragraph()


def _attorney_block(doc, date_str=None):
    """Dated signature block for attorney."""
    if not date_str:
        date_str = _today_str()
    _p(doc, f"Dated: New York, New York", space_before=12, space_after=0)
    _p(doc, date_str, space_before=0, space_after=12)
    _p(doc, "Respectfully,", space_before=0, space_after=0)
    _signature_line(doc)
    _p(doc, ATTORNEY_NAME, bold=True, space_before=0, space_after=0)
    _p(doc, "Attorney for Petitioner", space_before=0, space_after=0)
    _p(doc, ATTORNEY_ADDR1, space_before=0, space_after=0)
    _p(doc, ATTORNEY_ADDR2, space_before=0, space_after=0)
    _p(doc, ATTORNEY_PHONE, space_before=0, space_after=0)
    _p(doc, ATTORNEY_EMAIL, space_before=0, space_after=6)


def _attorney_verification(doc):
    """Standard attorney verification block."""
    doc.add_page_break()
    _p(doc, "ATTORNEY VERIFICATION", bold=True,
       align=WD_ALIGN_PARAGRAPH.CENTER, space_after=12)
    _p(doc, (
        "The undersigned, an attorney duly admitted to practice law in the Courts of the State "
        "of New York, affirms the following to be true under the penalty of perjury. That your "
        "affirmant is the attorney of record for the Petitioner in the within action; your affirmant "
        "has read the foregoing petition; and knows the contents thereof; that the same is true to "
        "your affirmant's own knowledge, except as to the matters stated therein to be alleged upon "
        "information and belief; and as to those matters, your affirmant believes those to be true. "
        "The reason why this verification is not made by the Petitioner is because Petitioner is not "
        "in the county where affirmant's office is located."
    ), space_after=12)
    _p(doc, "Respectfully,", space_before=0, space_after=0)
    _signature_line(doc)
    _p(doc, ATTORNEY_NAME, bold=True, space_before=0, space_after=0)
    _p(doc, "Attorney for Petitioner", space_before=0, space_after=0)
    _p(doc, ATTORNEY_ADDR1, space_before=0, space_after=0)
    _p(doc, ATTORNEY_ADDR2, space_before=0, space_after=0)
    _p(doc, ATTORNEY_PHONE, space_before=0, space_after=0)
    _p(doc, ATTORNEY_EMAIL, space_before=0, space_after=6)


def _client_affirmation(doc, petitioner_name):
    """Client affirmation and signature block."""
    doc.add_page_break()
    _p(doc, "CLIENT AFFIRMATION", bold=True,
       align=WD_ALIGN_PARAGRAPH.CENTER, space_after=12)
    _p(doc, (
        f"I, {petitioner_name}, the Petitioner in the above-entitled proceeding, have read the "
        "foregoing petition and affirm, under the penalties of perjury under the laws of the State "
        "of New York, that the facts and statements contained therein are true and accurate to the "
        "best of my knowledge, except as to matters stated to be alleged upon information and belief, "
        "and as to those matters I believe them to be true. I understand that this document may be "
        "filed in a court of law and that false statements may subject me to criminal penalties."
    ), space_after=24)
    _signature_line(doc, label=f"{petitioner_name} — Petitioner")
    _p(doc, "Date: ___________________________", space_before=18, space_after=0)


def _doc_bytes(doc) -> bytes:
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()


# ═══════════════════════════════════════════════════════════════════════════════
#  1. CUSTODY / VISITATION PETITION
# ═══════════════════════════════════════════════════════════════════════════════
def generate_custody_petition(data: dict) -> bytes:
    doc = _new_doc()
    county        = data.get("county", "").upper() or "____________"
    pet_name      = data.get("petitioner_name", "").upper()
    pet_address   = data.get("petitioner_address", "")
    pet_rel       = data.get("petitioner_relationship", "mother/father")
    resp_name     = data.get("respondent_name", "").upper()
    resp_address  = data.get("respondent_address", "")
    resp_rel      = data.get("respondent_relationship", "father/mother")
    custody_type  = data.get("custody_type", "sole legal and physical custody")
    reason        = data.get("best_interest_reason",
                             "[Attorney to insert best interest statement]")
    prior_order   = data.get("prior_order", "no")
    prior_pending = data.get("prior_pending", "no")
    names   = data.get("child_names", [])
    dobs    = data.get("child_dobs",  [])
    addrs   = data.get("child_addresses", [])
    genders = data.get("child_genders",  [])
    n = len(names)
    ch = _child_count_word(n)
    is_are = "are" if n != 1 else "is"

    # Caption
    petition_title = f"PETITION FOR\n{custody_type.upper()}"
    _court_header(doc, county, "Docket No.", petition_title,
                  pet_name, pet_rel, resp_name, resp_rel)

    # Opener
    _attorney_opener(doc, pet_name,
                     f"for an order awarding Petitioner {custody_type} of the {ch}")

    # Paragraph 2 — children
    p2 = doc.add_paragraph()
    _run(p2, f"2.  The minor {ch} who {is_are} the subject of this proceeding {is_are} as follows:")
    _children_table(doc, names, dobs, addrs, genders)

    _p(doc, f"2a.  Petitioner, {pet_name}, resides at {pet_address}.", space_after=4)
    _p(doc, f"2b.  Petitioner is the biological {pet_rel} of the {ch} who {is_are} the subject of "
            "this proceeding.", space_after=4)

    # Paragraph 3 — Respondent
    _p(doc, f"3a.  Respondent, {resp_name}, resides at {resp_address}.", space_after=4)
    _p(doc, f"3b.  Respondent is the biological {resp_rel} of the {ch} who {is_are} the subject of "
            "this proceeding.", space_after=4)

    # Paragraph 4 — pending proceedings
    if prior_pending.lower() == "yes":
        _p(doc, "4a.  A custody or visitation proceeding concerning the same "
                f"{ch} is pending in New York State.", space_after=4)
    else:
        _p(doc, "4a.  A custody or visitation proceeding concerning the same "
                f"{ch} is not pending in New York State.", space_after=4)
    _p(doc, "4b.  A custody or visitation proceeding concerning the same "
            f"{ch} is not pending in a jurisdiction outside New York State.", space_after=4)

    # Paragraph 5 — best interests
    _p(doc, f"5.  It would be in the best interest of the {ch} to have {custody_type} awarded to "
            f"the Petitioner because {reason}", space_after=4)

    # Paragraph 6 — Native American
    _p(doc, f"6.  The subject {ch} {'is' if n == 1 else 'are'} not Native-American "
            f"{'Child' if n == 1 else 'Children'} subject to the Indian Child Welfare Act of 1978 "
            "(25 U.S.C. §§ 1901-1963).", space_after=4)

    # Paragraph 7 — prior order / application
    if prior_order.lower() == "yes":
        prior_order_detail = data.get("prior_order_detail", "[specify prior order]")
        _p(doc, f"7.  There is a current order for which Petitioner is seeking relief: "
                f"{prior_order_detail}.", space_after=4)
    else:
        _p(doc, "7.  No previous application has been made to any court or to any judge for the "
                "relief herein requested.", space_after=4)

    # WHEREFORE
    doc.add_paragraph()
    p_where = _p(doc, space_after=6)
    _run(p_where, "WHEREFORE, ", bold=True)
    _run(p_where, f"Petitioner respectfully requests an order awarding {custody_type} of the "
                  f"{ch} to Petitioner and for such other and further relief as the Court may determine.")

    # Signatures
    _attorney_block(doc)
    _attorney_verification(doc)
    _client_affirmation(doc, pet_name.title())

    return _doc_bytes(doc)


# ═══════════════════════════════════════════════════════════════════════════════
#  2. MODIFICATION OF CUSTODY / VISITATION
# ═══════════════════════════════════════════════════════════════════════════════
def generate_modification_custody_petition(data: dict) -> bytes:
    doc = _new_doc()
    county       = data.get("county", "").upper() or "____________"
    pet_name     = data.get("petitioner_name", "").upper()
    pet_address  = data.get("petitioner_address", "")
    pet_rel      = data.get("petitioner_relationship", "mother/father")
    resp_name    = data.get("respondent_name", "").upper()
    resp_address = data.get("respondent_address", "")
    resp_rel     = data.get("respondent_relationship", "father/mother")
    mod_type     = data.get("modification_type", "custody")  # "custody" or "visitation"
    orig_court   = data.get("original_court", "Family Court")
    orig_county  = data.get("original_court_county", county)
    orig_docket  = data.get("original_docket", "____________")
    order_date   = _fmt_date(data.get("order_date", ""))
    order_terms  = data.get("order_terms", "[specify terms of original order]")
    change_circs = data.get("change_of_circumstances",
                            "[describe change of circumstances]")
    mod_request  = data.get("modification_requested",
                            "[describe requested modification]")
    names   = data.get("child_names", [])
    dobs    = data.get("child_dobs",  [])
    addrs   = data.get("child_addresses", [])
    genders = data.get("child_genders",  [])
    n = len(names)
    ch = _child_count_word(n)

    petition_title = f"PETITION FOR MODIFICATION\nOF ORDER OF {mod_type.upper()}"
    _court_header(doc, county, "Docket No.", petition_title,
                  pet_name, pet_rel, resp_name, resp_rel)

    _attorney_opener(doc, pet_name,
                     f"for modification of the existing order of {mod_type}")

    # Para 1 — relationship
    _p(doc, f"1.  Petitioner, {pet_name}, is the biological {pet_rel} of the {ch} who "
            "are the subject of this proceeding and resides at "
            f"{pet_address}.", space_after=4)

    # Para 2 — Respondent
    _p(doc, f"2.  Respondent, {resp_name}, the biological {resp_rel} of the {ch}, "
            f"resides at {resp_address}.", space_after=4)

    # Para 3 — children table
    p3 = doc.add_paragraph()
    _run(p3, f"3.  The names, addresses and dates of birth of the {ch} affected by the order are:")
    _children_table(doc, names, dobs, addrs, genders)

    # Para 4 — original action
    _p(doc, f"4.  Petitioner was a party in an action filed in the {orig_court} of the State of "
            f"New York, {orig_county} County, Docket/Index No. {orig_docket}.", space_after=4)

    # Para 5 — original order
    _p(doc, f"5.  A judgment/order, dated {order_date}, was entered directing the parties as "
            f"follows: {order_terms}. A true copy of the order is attached and made a part of "
            "this Petition.", space_after=4)

    # Para 6 — change of circumstances
    _p(doc, f"6.  Upon information and belief, since the entry of that order, there has been a "
            f"substantial change of circumstances in that {change_circs}.", space_after=4)

    # Para 7 — requested modification
    _p(doc, f"7.  Because of this change of circumstances, the order should be modified as "
            f"follows: {mod_request}.", space_after=4)

    # Para 8 — Native American
    _p(doc, f"8.  The subject {ch} {'is' if n == 1 else 'are'} not Native-American "
            f"{'Child' if n == 1 else 'Children'} subject to the Indian Child Welfare Act of 1978 "
            "(25 U.S.C. §§ 1901-1963).", space_after=4)

    # Para 9 — no prior application
    _p(doc, "9.  No previous application has been made to any court or judge for the relief "
            "requested in this Petition.", space_after=4)

    # WHEREFORE
    doc.add_paragraph()
    p_where = _p(doc, space_after=6)
    _run(p_where, "WHEREFORE, ", bold=True)
    _run(p_where, f"Petitioner respectfully requests that this Court modify the existing order of "
                  f"{mod_type} as requested herein and for such other and further relief as the "
                  "Court may deem just and proper.")

    _attorney_block(doc)
    _attorney_verification(doc)
    _client_affirmation(doc, pet_name.title())

    return _doc_bytes(doc)


# ═══════════════════════════════════════════════════════════════════════════════
#  3. ENFORCEMENT OF CUSTODY / VISITATION
# ═══════════════════════════════════════════════════════════════════════════════
def generate_enforcement_custody_petition(data: dict) -> bytes:
    doc = _new_doc()
    county       = data.get("county", "").upper() or "____________"
    pet_name     = data.get("petitioner_name", "").upper()
    pet_address  = data.get("petitioner_address", "")
    pet_rel      = data.get("petitioner_relationship", "mother/father")
    resp_name    = data.get("respondent_name", "").upper()
    resp_address = data.get("respondent_address", "")
    resp_rel     = data.get("respondent_relationship", "father/mother")
    enf_type     = data.get("enforcement_type", "custody")
    orig_court   = data.get("original_court", "Family Court")
    orig_county  = data.get("original_court_county", county)
    orig_docket  = data.get("original_docket", "____________")
    order_date   = _fmt_date(data.get("order_date", ""))
    order_terms  = data.get("order_terms", "[specify terms of original order]")
    violation    = data.get("violation_description",
                            "[describe how Respondent violated the order]")
    names   = data.get("child_names", [])
    dobs    = data.get("child_dobs",  [])
    addrs   = data.get("child_addresses", [])
    genders = data.get("child_genders",  [])
    n = len(names)
    ch = _child_count_word(n)

    petition_title = f"PETITION FOR ENFORCEMENT\nOF ORDER OF {enf_type.upper()}"
    _court_header(doc, county, "Docket No.", petition_title,
                  pet_name, pet_rel, resp_name, resp_rel)

    # Contempt warning
    p_warn = _p(doc, space_after=8)
    _run(p_warn, "⚠  WARNING: ", bold=True)
    _run(p_warn, "THE PURPOSE OF THE HEARING REQUESTED IN THIS PETITION IS TO PUNISH ")
    _run(p_warn, resp_name, bold=True)
    _run(p_warn, " FOR CONTEMPT OF COURT, WHICH MAY INCLUDE SANCTIONS OF A FINE OR "
                 "IMPRISONMENT OR BOTH. FAILURE TO APPEAR IN COURT MAY RESULT IN IMMEDIATE "
                 "ARREST AND IMPRISONMENT FOR CONTEMPT OF COURT.")

    doc.add_paragraph()
    _attorney_opener(doc, pet_name,
                     f"for enforcement of the existing order of {enf_type}")

    _p(doc, f"1.  Petitioner, {pet_name}, is the biological {pet_rel} of the {ch} who "
            "are the subject of this proceeding and resides at "
            f"{pet_address}.", space_after=4)

    _p(doc, f"2.  Respondent, {resp_name}, the biological {resp_rel} of the {ch}, "
            f"resides at {resp_address}.", space_after=4)

    p3 = doc.add_paragraph()
    _run(p3, f"3.  The {ch} who {'is' if n == 1 else 'are'} the subject of this proceeding:")
    _children_table(doc, names, dobs, addrs, genders)

    _p(doc, f"4.  Petitioner was a party in an action filed in the {orig_court} of the State of "
            f"New York, {orig_county} County, Docket/Index No. {orig_docket}.", space_after=4)

    _p(doc, f"5.  A judgment/order, dated {order_date}, was entered directing the parties as "
            f"follows: {order_terms}. A true copy of the order is attached and made a part of "
            "this Petition.", space_after=4)

    _p(doc, f"6.  Upon information and belief, Respondent, {resp_name}, has failed to comply "
            f"with the terms of the order in that {violation}.", space_after=4)

    _p(doc, "7.  No previous application has been made to any Court or judge for the relief "
            "requested in this Petition.", space_after=4)

    doc.add_paragraph()
    p_where = _p(doc, space_after=6)
    _run(p_where, "WHEREFORE, ", bold=True)
    _run(p_where, f"Petitioner respectfully requests that this Court enforce the order of "
                  f"{enf_type} against Respondent and for such other and further relief as the "
                  "Court may deem just and proper.")

    _attorney_block(doc)
    _attorney_verification(doc)
    _client_affirmation(doc, pet_name.title())

    return _doc_bytes(doc)


# ═══════════════════════════════════════════════════════════════════════════════
#  4. CHILD SUPPORT PETITION
# ═══════════════════════════════════════════════════════════════════════════════
def generate_child_support_petition(data: dict) -> bytes:
    doc = _new_doc()
    county        = data.get("county", "").upper() or "____________"
    pet_name      = data.get("petitioner_name", "").upper()
    pet_address   = data.get("petitioner_address", "")
    pet_rel       = data.get("petitioner_relationship", "mother/father")
    resp_name     = data.get("respondent_name", "").upper()
    resp_address  = data.get("respondent_address", "not known")
    resp_rel      = data.get("respondent_relationship", "father/mother")
    paternity_how = data.get("paternity_established",
                             "The father is named on the child's birth certificate.")
    employer_known = data.get("employer_known", "no")
    employer_info  = data.get("employer_info", "")
    iv_d_apply     = data.get("iv_d_apply", "yes")
    health_ins     = data.get("health_insurance", "yes")
    names   = data.get("child_names", [])
    dobs    = data.get("child_dobs",  [])
    genders = data.get("child_genders",  [])
    n = len(names)
    ch = _child_count_word(n)
    is_are = "are" if n != 1 else "is"

    # Caption (support form style)
    _p(doc, "FAMILY COURT OF THE STATE OF NEW YORK", bold=True,
       align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0)
    _p(doc, f"COUNTY OF {county}", bold=True,
       align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    _add_separator(doc, "-", 70)

    tbl = doc.add_table(rows=1, cols=2)
    tbl.style = "Table Grid"
    tbl.autofit = False
    tbl.columns[0].width = Inches(3.5)
    tbl.columns[1].width = Inches(2.5)
    left_cell  = tbl.rows[0].cells[0]
    right_cell = tbl.rows[0].cells[1]
    for cell in [left_cell, right_cell]:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcBorders = OxmlElement("w:tcBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            border = OxmlElement(f"w:{side}")
            border.set(qn("w:val"), "none")
            tcBorders.append(border)
        tcPr.append(tcBorders)

    def _cp(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT):
        p = cell.add_paragraph(text)
        p.alignment = align
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after  = Pt(2)
        for run in p.runs:
            run.bold = bold
            run.font.name = "Times New Roman"
            run.font.size = Pt(12)

    left_cell.paragraphs[0].clear()
    _cp(left_cell, "In the Matter of a Proceeding for Support")
    _cp(left_cell, "Under Article 4 of the Family Court Act")
    _cp(left_cell, "")
    _cp(left_cell, pet_name, bold=True)
    _cp(left_cell, "Petitioner,")
    _cp(left_cell, "")
    _cp(left_cell, "-against-")
    _cp(left_cell, "")
    _cp(left_cell, resp_name, bold=True)
    _cp(left_cell, "Respondent.")

    right_cell.paragraphs[0].clear()
    _cp(right_cell, "Docket No.", align=WD_ALIGN_PARAGRAPH.RIGHT)
    _cp(right_cell, "", align=WD_ALIGN_PARAGRAPH.RIGHT)
    _cp(right_cell, "SUPPORT PETITION", bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)
    _cp(right_cell, "(Individual)", align=WD_ALIGN_PARAGRAPH.RIGHT)

    _add_separator(doc, "-", 70)
    doc.add_paragraph()

    # Opener
    _attorney_opener(doc, pet_name,
                     "for support on behalf of Petitioner")

    _p(doc, f"2a.  Petitioner resides at: {pet_address}.", space_after=4)
    _p(doc, f"2b.  Respondent resides at: {resp_address}.", space_after=4)

    _p(doc, f"3.  Petitioner is authorized to originate this proceeding because "
            f"Respondent and Petitioner have the {ch} named below in common.", space_after=4)

    # Children paragraph
    p4 = _p(doc, f"4.  Respondent is chargeable with the support of the following {ch}:",
            space_after=4)

    # Children table (simplified for support)
    tbl2 = doc.add_table(rows=1, cols=2)
    tbl2.style = "Table Grid"
    hdr = tbl2.rows[0]
    hdr.cells[0].text = "NAME"
    hdr.cells[1].text = "DATE OF BIRTH"
    for cell in hdr.cells:
        cell.paragraphs[0].runs[0].bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(11)
        cell.paragraphs[0].runs[0].font.name = "Times New Roman"
    for idx, name in enumerate(names):
        row = tbl2.add_row()
        row.cells[0].text = name
        row.cells[1].text = dobs[idx] if idx < len(dobs) else ""
        for cell in row.cells:
            cell.paragraphs[0].runs[0].font.size = Pt(11)
            cell.paragraphs[0].runs[0].font.name = "Times New Roman"
    doc.add_paragraph()

    _p(doc, f"5.  {paternity_how}", space_after=4)

    if employer_known.lower() == "yes" and employer_info:
        _p(doc, f"6.  Respondent's employer is: {employer_info}.", space_after=4)
    else:
        _p(doc, "6.  It is not known if Respondent has an employer as defined in Civil Practice "
                "Law and Rule 5241(a) as a source of income. Respondent's employer's name or "
                "address is not known.", space_after=4)

    if iv_d_apply.lower() == "yes":
        _p(doc, "7.  I am applying for child support services from the Support Collection Unit "
                "(the IV-D program pursuant to Title 6-A of the Social Services Law) through the "
                "filing of this Petition.", space_after=4)
    else:
        _p(doc, "7.  I do not wish to apply for child support services from the Support Collection "
                "Unit at this time.", space_after=4)

    _p(doc, "8.  No previous application has been made to any judge or court, including a Native "
            "American tribunal, or is presently pending before any judge or court, for the relief "
            "requested in this petition.", space_after=4)

    doc.add_paragraph()
    p_where = _p(doc, space_after=6)
    _run(p_where, "WHEREFORE, ", bold=True)
    hs = ("that Respondent be required to exercise the option of additional coverage for health "
          "insurance in favor of Petitioner and the above-named "
          f"{ch}, and for such other and further relief as the law provides."
          if health_ins.lower() == "yes" else
          "and for such other and further relief as the law provides.")
    _run(p_where, f"I am requesting that this Court issue an order of support directing Respondent "
                  f"to pay fair and reasonable support, {hs}")

    # Statutory note
    doc.add_paragraph()
    note_para = _p(doc, space_after=6)
    _run(note_para,
         "NOTE: A COURT ORDER OF SUPPORT RESULTING FROM A PROCEEDING COMMENCED BY THIS "
         "APPLICATION (PETITION) SHALL BE ADJUSTED BY THE APPLICATION OF A COST OF LIVING "
         "ADJUSTMENT AT THE DIRECTION OF THE SUPPORT COLLECTION UNIT NO EARLIER THAN "
         "TWENTY-FOUR MONTHS AFTER SUCH ORDER IS ISSUED, LAST MODIFIED OR LAST ADJUSTED, "
         "UPON THE REQUEST OF ANY PARTY TO THE ORDER. SUCH COST OF LIVING ADJUSTMENT SHALL "
         "BE ON NOTICE TO BOTH PARTIES WHO, IF THEY OBJECT TO THE COST OF LIVING ADJUSTMENT, "
         "SHALL HAVE THE RIGHT TO BE HEARD BY THE COURT AND TO PRESENT EVIDENCE WHICH THE COURT "
         "WILL CONSIDER IN ADJUSTING THE CHILD SUPPORT ORDER IN ACCORDANCE WITH SECTION FOUR "
         "HUNDRED THIRTEEN OF THE FAMILY COURT ACT, KNOWN AS THE CHILD SUPPORT STANDARDS ACT.",
         size=10)

    _attorney_block(doc)
    _attorney_verification(doc)
    _client_affirmation(doc, pet_name.title())

    return _doc_bytes(doc)


# ═══════════════════════════════════════════════════════════════════════════════
#  5. MODIFICATION OF CHILD SUPPORT
# ═══════════════════════════════════════════════════════════════════════════════
def generate_modification_support_petition(data: dict) -> bytes:
    doc = _new_doc()
    county         = data.get("county", "").upper() or "____________"
    pet_name       = data.get("petitioner_name", "").upper()
    pet_address    = data.get("petitioner_address", "")
    pet_rel        = data.get("petitioner_relationship", "father/mother")
    resp_name      = data.get("respondent_name", "").upper()
    resp_address   = data.get("respondent_address", "")
    orig_court     = data.get("original_court", "Supreme Court")
    orig_county    = data.get("original_court_county", county)
    orig_docket    = data.get("original_docket", "____________")
    order_date     = data.get("order_date", "____________")
    order_terms    = data.get("order_terms",
                              "[specify terms of original support order]")
    mod_basis      = data.get("modification_basis", "substantial_change")
    change_circs   = data.get("change_of_circumstances",
                              "[describe change of circumstances]")
    mod_request    = data.get("modification_requested",
                              "[describe requested modification]")
    arrears_reason = data.get("arrears_reason", "")
    names   = data.get("child_names", [])
    dobs    = data.get("child_dobs",  [])
    n = len(names)
    ch = _child_count_word(n)

    _p(doc, "FAMILY COURT OF THE STATE OF NEW YORK", bold=True,
       align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0)
    _p(doc, f"COUNTY OF {county}", bold=True,
       align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    _add_separator(doc, "-", 70)

    # Simple caption for modification
    tbl = doc.add_table(rows=1, cols=2)
    tbl.style = "Table Grid"
    tbl.autofit = False
    tbl.columns[0].width = Inches(3.5)
    tbl.columns[1].width = Inches(2.5)
    left_cell  = tbl.rows[0].cells[0]
    right_cell = tbl.rows[0].cells[1]
    for cell in [left_cell, right_cell]:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcBorders = OxmlElement("w:tcBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            border = OxmlElement(f"w:{side}")
            border.set(qn("w:val"), "none")
            tcBorders.append(border)
        tcPr.append(tcBorders)

    def _cp(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT):
        p = cell.add_paragraph(text)
        p.alignment = align
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after  = Pt(2)
        for run in p.runs:
            run.bold = bold
            run.font.name = "Times New Roman"
            run.font.size = Pt(12)

    left_cell.paragraphs[0].clear()
    _cp(left_cell, "In The Matter of a Proceeding for Support")
    _cp(left_cell, "Under Article 4 of the Family Court Act")
    _cp(left_cell, "")
    _cp(left_cell, pet_name, bold=True)
    _cp(left_cell, "Petitioner,")
    _cp(left_cell, "")
    _cp(left_cell, "-against-")
    _cp(left_cell, "")
    _cp(left_cell, resp_name, bold=True)
    _cp(left_cell, "Respondent.")
    right_cell.paragraphs[0].clear()
    _cp(right_cell, "File #:", align=WD_ALIGN_PARAGRAPH.RIGHT)
    _cp(right_cell, "Docket #:", align=WD_ALIGN_PARAGRAPH.RIGHT)
    _cp(right_cell, "", align=WD_ALIGN_PARAGRAPH.RIGHT)
    _cp(right_cell, "PETITION FOR MODIFICATION", bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)
    _cp(right_cell, "OF SUPPORT", bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)

    _add_separator(doc, "-", 70)
    doc.add_paragraph()

    # Opener
    _attorney_opener(doc, pet_name,
                     "for modification of the existing order of support")

    _p(doc, f"Petitioner is the {pet_rel} of the {ch}.", space_after=4)
    _p(doc, f"Petitioner resides at {pet_address}.", space_after=4)
    _p(doc, f"Respondent, {resp_name}, and Petitioner have the following {ch} in common:",
       space_after=4)

    # Children table
    tbl2 = doc.add_table(rows=1, cols=2)
    tbl2.style = "Table Grid"
    hdr = tbl2.rows[0]
    hdr.cells[0].text = "Children's Name"
    hdr.cells[1].text = "Date of Birth"
    for cell in hdr.cells:
        cell.paragraphs[0].runs[0].bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(11)
        cell.paragraphs[0].runs[0].font.name = "Times New Roman"
    for idx, name in enumerate(names):
        row = tbl2.add_row()
        row.cells[0].text = name
        row.cells[1].text = dobs[idx] if idx < len(dobs) else ""
        for cell in row.cells:
            cell.paragraphs[0].runs[0].font.size = Pt(11)
            cell.paragraphs[0].runs[0].font.name = "Times New Roman"
    doc.add_paragraph()

    resp_role = data.get("respondent_relationship", "mother/father")
    _p(doc, f"Respondent is the {resp_role} of the {ch}.", space_after=4)
    _p(doc, f"Respondent resides at {resp_address}.", space_after=4)
    _p(doc, f"Petitioner was a party in an action filed in the {orig_court}, {orig_county} County, "
            f"Docket/Index No. {orig_docket}.", space_after=4)
    _p(doc, f"A judgment/order, dated {order_date}, was entered directing the parties as follows: "
            f"{order_terms}. A true copy of the order is attached and made a part of this Petition.",
       space_after=4)

    # Basis for modification
    if mod_basis == "substantial_change":
        basis_text = (f"there has been a substantial change of circumstances in that {change_circs}.")
    elif mod_basis == "three_years":
        basis_text = ("three years have passed since the order was entered, last modified or adjusted.")
    elif mod_basis == "income_change":
        basis_text = (f"there has been a change in a party's gross income by fifteen percent or more "
                      f"since the order was entered, specifically: {change_circs}.")
    else:
        basis_text = change_circs

    _p(doc, f"Upon information and belief, since the entry of the order, {basis_text}", space_after=4)
    _p(doc, f"The order should be modified as follows: {mod_request}.", space_after=4)

    if arrears_reason:
        _p(doc, f"Petitioner did not make an earlier application for relief because: "
                f"{arrears_reason}.", space_after=4)

    _p(doc, "No previous application has been made to any judge or court, including a Native "
            "American tribunal, or is presently pending before any judge or court, for the relief "
            "requested in this petition.", space_after=4)

    doc.add_paragraph()
    p_where = _p(doc, space_after=6)
    _run(p_where, "WHEREFORE, ", bold=True)
    _run(p_where, f"the Petitioner requests that this Court modify the existing order of support "
                  f"as requested herein and for such other and further relief as the Court may deem "
                  "just and proper.")

    _attorney_block(doc)
    _attorney_verification(doc)
    _client_affirmation(doc, pet_name.title())

    return _doc_bytes(doc)


# ═══════════════════════════════════════════════════════════════════════════════
#  6. FINANCIAL DISCLOSURE AFFIRMATION (Form 4-17)
# ═══════════════════════════════════════════════════════════════════════════════
def generate_financial_disclosure(data: dict) -> bytes:
    doc = _new_doc()
    county     = data.get("county", "").upper() or "____________"
    pet_name   = data.get("petitioner_name", "").upper()
    pet_address = data.get("petitioner_address", "")
    party_role = data.get("party_role", "Petitioner")
    resp_name  = data.get("respondent_name", "").upper()

    # Caption
    _p(doc, "FAMILY COURT OF THE STATE OF NEW YORK", bold=True,
       align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0)
    _p(doc, f"COUNTY OF {county}", bold=True,
       align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    _add_separator(doc, "-", 70)

    tbl = doc.add_table(rows=1, cols=2)
    tbl.style = "Table Grid"
    tbl.autofit = False
    tbl.columns[0].width = Inches(3.5)
    tbl.columns[1].width = Inches(2.5)
    left_cell  = tbl.rows[0].cells[0]
    right_cell = tbl.rows[0].cells[1]
    for cell in [left_cell, right_cell]:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcBorders = OxmlElement("w:tcBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            border = OxmlElement(f"w:{side}")
            border.set(qn("w:val"), "none")
            tcBorders.append(border)
        tcPr.append(tcBorders)

    def _cp(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT):
        p = cell.add_paragraph(text)
        p.alignment = align
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after  = Pt(2)
        for run in p.runs:
            run.bold = bold
            run.font.name = "Times New Roman"
            run.font.size = Pt(12)

    left_cell.paragraphs[0].clear()
    _cp(left_cell, "In the Matter of a Proceeding for Support")
    _cp(left_cell, "")
    _cp(left_cell, pet_name, bold=True)
    _cp(left_cell, f"{party_role},")
    _cp(left_cell, "")
    _cp(left_cell, "-against-")
    _cp(left_cell, "")
    _cp(left_cell, resp_name, bold=True)
    _cp(left_cell, "Respondent.")
    right_cell.paragraphs[0].clear()
    _cp(right_cell, "Docket No.", align=WD_ALIGN_PARAGRAPH.RIGHT)
    _cp(right_cell, "", align=WD_ALIGN_PARAGRAPH.RIGHT)
    _cp(right_cell, "FINANCIAL DISCLOSURE", bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)
    _cp(right_cell, "AFFIRMATION", bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)

    _add_separator(doc, "-", 70)
    doc.add_paragraph()

    # Notice block
    _p(doc, "NOTICE: You are required to attach to this form the following documents:",
       bold=True, space_after=4)
    for item in [
        "Current and representative paycheck stub(s);",
        "Copies of your most recently filed state and federal income tax returns, including all forms;",
        "A copy of the W-2 wage and tax statement(s) submitted with the returns;",
        "Information relating to health insurance plans available for the child(ren), including costs;",
        "Information relating to accident and life insurance plans.",
    ]:
        _p(doc, f"• {item}", space_before=0, space_after=2)

    doc.add_paragraph()

    # Affirmation opener
    p_intro = _p(doc, space_after=8)
    _run(p_intro, f"I, {pet_name}, the ({party_role}) herein, residing at {pet_address}, ")
    _run(p_intro, "affirm and state that the following is an accurate statement of my income "
                  "from all sources, my liabilities, my assets and my net worth, from whatever "
                  "sources, and whatever kind and nature, and wherever situated:")

    # ── Section I: Income ──────────────────────────────────────────────────
    def _section(doc, title):
        _p(doc, title, bold=True, space_before=10, space_after=4)

    def _income_row(doc, label, field_name, val=""):
        para = _p(doc, space_after=2)
        _run(para, f"{label}: ")
        _run(para, val if val else "$ __________________ per __________")

    _section(doc, "I. INCOME FROM ALL SOURCES")

    _p(doc, "a. Wages and Salaries", bold=True, space_after=2)
    employer_name  = data.get("employer_name", "")
    employer_addr  = data.get("employer_address", "")
    gross_income   = data.get("gross_income", "")
    federal_tax    = data.get("federal_tax", "")
    state_tax      = data.get("state_tax", "")
    nyc_tax        = data.get("nyc_tax", "")
    other_ded      = data.get("other_deductions", "")
    household_size = data.get("household_size", "")
    num_dependents = data.get("num_dependents", "")
    other_hh_income= data.get("other_household_income", "")

    for lbl, val in [
        ("Employer Name",    employer_name),
        ("Employer Address", employer_addr),
        ("Gross Income",     f"$ {gross_income}" if gross_income else ""),
        ("Federal Income Tax (withheld)", f"$ {federal_tax}" if federal_tax else ""),
        ("NY State Tax (withheld)",       f"$ {state_tax}"  if state_tax  else ""),
        ("NYC/Yonkers Tax",               f"$ {nyc_tax}"    if nyc_tax    else ""),
        ("Other Payroll Deductions",      other_ded),
        ("Members in Household",          household_size),
        ("Number of Dependents",          num_dependents),
        ("Income of Other Household Members", other_hh_income),
    ]:
        _income_row(doc, lbl, lbl.lower().replace(" ", "_"), val or "")

    _p(doc, "b. Self-Employment Income", bold=True, space_before=6, space_after=2)
    self_emp = data.get("self_employment_income", "")
    _p(doc, self_emp if self_emp else "$ __________________ per __________  (describe): ________________________",
       space_after=4)

    _p(doc, "c. Interest / Dividend Income", bold=True, space_before=6, space_after=2)
    interest = data.get("interest_income", "")
    _p(doc, interest if interest else "$ __________________ per __________", space_after=4)

    _p(doc, "d. Other Income / Benefits", bold=True, space_before=6, space_after=2)
    other_income_items = [
        ("Workers Compensation",          data.get("workers_comp", "")),
        ("Disability Benefits",           data.get("disability", "")),
        ("Unemployment Insurance",        data.get("unemployment", "")),
        ("Social Security Benefits",      data.get("social_security", "")),
        ("Veterans Benefits",             data.get("veterans_benefits", "")),
        ("Pensions/Retirement",           data.get("pension", "")),
        ("SSI",                           data.get("ssi", "")),
        ("Public Assistance",             data.get("public_assistance", "")),
        ("SNAP (Food Stamps)",            data.get("snap", "")),
    ]
    for lbl, val in other_income_items:
        _p(doc, f"{lbl}: {val if val else '$ __________ per __________'}",
           space_before=0, space_after=2)

    # ── Section II: Assets ─────────────────────────────────────────────────
    _section(doc, "II. ASSETS")

    real_prop  = data.get("real_property", "")
    vehicles   = data.get("vehicles", "")
    bank_accts = data.get("bank_accounts", "")
    other_assets = data.get("other_assets", "")
    ira_401k   = data.get("ira_401k", "")

    for lbl, val in [
        ("Real Property (address, value, mortgage)", real_prop),
        ("Vehicles (make, model, year, value)",      vehicles),
        ("Bank / Savings Accounts",                  bank_accts),
        ("Other Assets (stocks, crypto, etc.)",      other_assets),
        ("IRA / 401k / Deferred Compensation",       ira_401k),
    ]:
        _p(doc, f"{lbl}: {val if val else '________________________________'}", space_after=3)

    # ── Section III: Deductions ────────────────────────────────────────────
    _section(doc, "III. DEDUCTIONS FROM INCOME")
    deduction_items = [
        ("Unreimbursed employee business expenses", data.get("bus_expenses", "")),
        ("Maintenance paid to spouse (not a party)", data.get("maintenance_paid", "")),
        ("Child support paid for non-subject children", data.get("other_child_support", "")),
        ("Social Security / Medicare taxes",          data.get("fica", "")),
        ("NYC/Yonkers Income Tax",                    data.get("nyc_tax_ded", "")),
    ]
    for lbl, val in deduction_items:
        _p(doc, f"{lbl}: {val if val else '$ ______________'}", space_after=3)

    # ── Section IV: Health Insurance ──────────────────────────────────────
    _section(doc, "IV. HEALTH INSURANCE & OTHER BENEFITS")
    health_avail = data.get("health_insurance_available", "")
    health_cost  = data.get("health_insurance_cost", "")
    life_ins     = data.get("life_insurance", "")
    _p(doc, f"Health insurance available for child(ren): {health_avail or '_______________'}",
       space_after=3)
    _p(doc, f"Cost to add child(ren) to plan: {health_cost or '$ _______________'}",
       space_after=3)
    _p(doc, f"Life / Accident Insurance: {life_ins or '_______________'}", space_after=6)

    # Affirmation signature
    doc.add_page_break()
    _p(doc, "AFFIRMATION", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=12)
    _p(doc, (
        f"I, {pet_name}, the {party_role} in the above-entitled proceeding, have read the "
        "foregoing Financial Disclosure Affirmation and affirm, under the penalties of perjury "
        "under the laws of the State of New York, that the information set forth herein is true "
        "and accurate to the best of my knowledge, information and belief. I understand that "
        "this document may be filed in a court of law and that false statements may subject me "
        "to criminal penalties."
    ), space_after=24)
    _signature_line(doc, label=f"{pet_name} — {party_role}")
    _p(doc, "Date: ___________________________", space_before=18, space_after=0)

    doc.add_paragraph()
    _attorney_block(doc)

    return _doc_bytes(doc)
 of my knowledge, information and belief. I understand that "
        "this document may be filed in a court of law and that false statements may subject me "
        "to criminal penalties."
    ), space_after=24)
    _signature_line(doc, label=f"{pet_name} — {party_role}")
    _p(doc, "Date: ___________________________", space_before=18, space_after=0)

    doc.add_paragraph()
    _attorney_block(doc)

    return _doc_bytes(doc)
