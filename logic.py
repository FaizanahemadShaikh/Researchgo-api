from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, ns
from datetime import datetime
import os
import re


# ---------------- HELPER FUNCTIONS ----------------

def set_paragraph_spacing(paragraph, space_before=0, space_after=6, line_spacing=1.0):
    """Set proper spacing for paragraphs"""
    paragraph.paragraph_format.space_before = Pt(space_before)
    paragraph.paragraph_format.space_after = Pt(space_after)
    paragraph.paragraph_format.line_spacing = line_spacing


def add_main_title(doc, text):
    """Add main title - 26pt, Dark Blue, Bold, Times New Roman"""
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name = "Times New Roman"   
    run.font.size = Pt(26)
    run.bold = True
    run.font.color.rgb = RGBColor(0, 51, 102)  # Dark Blue
    
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, space_before=0, space_after=12, line_spacing=1.0)
    return p


def add_heading(doc, text, level=1):
    """Add section heading - 14pt, Dark Blue, Bold, Times New Roman"""
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name = "Times New Roman"   
    run.font.size = Pt(14)
    run.bold = True
    run.font.color.rgb = RGBColor(0, 51, 102)  # Dark Blue

    set_paragraph_spacing(p, space_before=12, space_after=6, line_spacing=1.0)
    
    # Add to TOC
    p.style = f'Heading {level}'
    return p


def add_paragraph(doc, text):
    """Add body text - 12pt, Black, Times New Roman, JUSTIFIED"""
    if not text or text.strip() == "":
        return None
    
    # Split into actual paragraphs (double newline or more)
    paragraphs = re.split(r'\n\s*\n', text)
    
    result_paragraphs = []
    for para_text in paragraphs:
        if para_text.strip():
            # Replace single newlines with spaces
            para_text = para_text.replace('\n', ' ').strip()
            
            p = doc.add_paragraph()
            run = p.add_run(para_text)
            run.font.name = "Times New Roman"
            run.font.size = Pt(12)
            run.font.color.rgb = RGBColor(0, 0, 0)  # Black
            
            # JUSTIFIED alignment for professional look
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            set_paragraph_spacing(p, space_before=0, space_after=6, line_spacing=1.0)
            result_paragraphs.append(p)
    
    return result_paragraphs[0] if result_paragraphs else None


def add_ai_summary(doc, summary_text):
    """Add AI-generated summary paragraph"""
    if not summary_text or summary_text.strip() == "":
        return None
        
    p = doc.add_paragraph()
    
    run_label = p.add_run("AI Summary: ")
    run_label.bold = True
    run_label.font.name = "Times New Roman"
    run_label.font.size = Pt(12)
    run_label.font.color.rgb = RGBColor(0, 51, 102) # Dark Blue
    
    run_text = p.add_run(summary_text)
    run_text.italic = True
    run_text.font.name = "Times New Roman"
    run_text.font.size = Pt(12)
    
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_paragraph_spacing(p, space_before=6, space_after=12, line_spacing=1.0)
    return p


def add_centered_paragraph(doc, text, size=12, bold=False, color=(0, 0, 0)):
    """Add centered paragraph with custom formatting"""
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = RGBColor(*color)

    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, space_before=6, space_after=8, line_spacing=1.0)
    return p


def add_page_break(doc):
    """Add page break"""
    doc.add_page_break()


def add_index_page(doc, data):
    """Add properly formatted index page with page numbers"""
    add_heading(doc, "Table of Contents", level=1)
    
    # Index entries with page numbers
    index_entries = []
    page_num = 3  # Starting page (after title and TOC pages)
    section_num = 1  # Sequential section numbering
    
    # Abstract
    index_entries.append(("Abstract", page_num))
    page_num += 1
    
    # Introduction
    if data.get("introduction"):
        index_entries.append((f"{section_num}. Introduction", page_num))
        page_num += 1
        section_num += 1
    
    # Literature Review
    if data.get("related_work"):
        index_entries.append((f"{section_num}. Literature Review", page_num))
        page_num += 1
        section_num += 1
    
    # Methodology
    if data.get("methodology"):
        index_entries.append((f"{section_num}. Methodology / Proposed System", page_num))
        page_num += 1
        section_num += 1
    
    # Implementation
    if data.get("implementation"):
        index_entries.append((f"{section_num}. Implementation / Experimental Setup", page_num))
        page_num += 1
        section_num += 1
    
    # Results
    if data.get("results"):
        index_entries.append((f"{section_num}. Results and Discussion", page_num))
        page_num += 1
        section_num += 1
    
    # Conclusion
    if data.get("conclusion"):
        index_entries.append((f"{section_num}. Conclusion", page_num))
        page_num += 1
        section_num += 1
    
    # Acknowledgment
    if data.get("acknowledgment") and data["acknowledgment"].strip():
        index_entries.append(("Acknowledgment", page_num))
        page_num += 1
    
    # References
    if data.get("references") and data["references"].strip():
        index_entries.append(("References", page_num))
        page_num += 1
    
    # Appendix
    if data.get("appendix") and data["appendix"].strip():
        index_entries.append(("Appendix", page_num))
    
    # Create index entries with dotted lines and page numbers
    for entry_name, entry_page in index_entries:
        p = doc.add_paragraph()
        
        # Add section name
        run_title = p.add_run(entry_name)
        run_title.font.name = "Times New Roman"
        run_title.font.size = Pt(12)
        run_title.font.color.rgb = RGBColor(0, 0, 0)
        
        # Add tab with leader dots
        tab_stops = p.paragraph_format.tab_stops
        tab_stops.add_tab_stop(Inches(5.5))
        
        # Add dots and page number
        run_dots = p.add_run("\t")
        run_page = p.add_run(str(entry_page))
        run_page.font.name = "Times New Roman"
        run_page.font.size = Pt(12)
        run_page.font.color.rgb = RGBColor(0, 0, 0)
        
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_paragraph_spacing(p, space_before=0, space_after=4, line_spacing=1.0)


def set_margins(doc):
    """Set IEEE standard margins (1 inch all sides)"""
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)


def parse_references(references_text):
    """Parse references intelligently - handle multi-line references"""
    if not references_text or not references_text.strip():
        return []
    
    # Split by common reference patterns
    lines = references_text.split('\n')
    
    parsed_refs = []
    current_ref = []
    
    for line in lines:
        line = line.strip()
        if not line:
            continue
            
        # Check if line starts with a reference number pattern
        if re.match(r'^[\[\(]?\d+[\]\)]\.?\s', line):
            # New reference found
            if current_ref:
                parsed_refs.append(' '.join(current_ref))
            # Remove the number prefix and start new reference
            current_ref = [re.sub(r'^[\[\(]?\d+[\]\)]\.?\s*', '', line)]
        else:
            # Continuation of current reference
            current_ref.append(line)
    
    # Add the last reference
    if current_ref:
        parsed_refs.append(' '.join(current_ref))
    
    # If no pattern found, treat each line as a separate reference
    if not parsed_refs:
        parsed_refs = [line.strip() for line in lines if line.strip()]
    
    return parsed_refs


# ---------------- MAIN LOGIC ----------------

def generate_research_paper(data: dict):
    """Generate IEEE formatted research paper"""
    
    doc = Document()
    
    # Set proper margins
    set_margins(doc)

    # ---------------- TITLE PAGE ----------------
    add_main_title(doc, data["title"])
    
    add_centered_paragraph(
        doc, 
        data["authors"], 
        size=12, 
        bold=False, 
        color=(0, 0, 0)
    )
    
    add_centered_paragraph(
        doc,
        f"Paper Format: IEEE Standard",
        size=11,
        bold=False,
        color=(64, 64, 64)
    )
    
    add_centered_paragraph(
        doc,
        f"Generated on: {datetime.now().strftime('%d %B %Y')}",
        size=11,
        bold=False,
        color=(64, 64, 64)
    )

    add_page_break(doc)

    # ---------------- TABLE OF CONTENTS / INDEX PAGE ----------------
    add_index_page(doc, data)
    add_page_break(doc)

    # ---------------- ABSTRACT ----------------
    add_heading(doc, "Abstract", level=1)
    add_paragraph(doc, data["abstract"])
    
    p = doc.add_paragraph()
    set_paragraph_spacing(p, space_before=6, space_after=12, line_spacing=1.0)

    # ---------------- NUMBERED SECTIONS ----------------
    section_num = 1
    
    # ---------------- INTRODUCTION ----------------
    if data.get("introduction"):
        add_heading(doc, f"{section_num}. Introduction", level=1)
        if data.get("introduction_summary"):
            add_ai_summary(doc, data["introduction_summary"])
        add_paragraph(doc, data["introduction"])
        section_num += 1

    # ---------------- LITERATURE REVIEW ----------------
    if data.get("related_work"):
        add_heading(doc, f"{section_num}. Literature Review", level=1)
        if data.get("related_work_summary"):
            add_ai_summary(doc, data["related_work_summary"])
        add_paragraph(doc, data["related_work"])
        section_num += 1

    # ---------------- METHODOLOGY ----------------
    if data.get("methodology"):
        add_heading(doc, f"{section_num}. Methodology / Proposed System", level=1)
        if data.get("methodology_summary"):
            add_ai_summary(doc, data["methodology_summary"])
        add_paragraph(doc, data["methodology"])
        section_num += 1

    # ---------------- IMPLEMENTATION ----------------
    if data.get("implementation"):
        add_heading(doc, f"{section_num}. Implementation / Experimental Setup", level=1)
        if data.get("implementation_summary"):
            add_ai_summary(doc, data["implementation_summary"])
        add_paragraph(doc, data["implementation"])
        section_num += 1

    # ---------------- RESULTS ----------------
    if data.get("results"):
        add_heading(doc, f"{section_num}. Results and Discussion", level=1)
        if data.get("results_summary"):
            add_ai_summary(doc, data["results_summary"])
        add_paragraph(doc, data["results"])
        section_num += 1

    # ---------------- CONCLUSION ----------------
    if data.get("conclusion"):
        add_heading(doc, f"{section_num}. Conclusion", level=1)
        if data.get("conclusion_summary"):
            add_ai_summary(doc, data["conclusion_summary"])
        add_paragraph(doc, data["conclusion"])
        section_num += 1

    # ---------------- ACKNOWLEDGMENT ----------------
    if data.get("acknowledgment") and data["acknowledgment"].strip():
        add_heading(doc, "Acknowledgment", level=1)
        add_paragraph(doc, data["acknowledgment"])

    # ---------------- REFERENCES ----------------
    if data.get("references") and data["references"].strip():
        add_heading(doc, "References", level=1)
        
        # Parse references properly
        ref_list = parse_references(data["references"])
        
        for idx, ref in enumerate(ref_list, 1):
            p = doc.add_paragraph()
            
            # Add reference number
            run_num = p.add_run(f"[{idx}] ")
            run_num.font.name = "Times New Roman"
            run_num.font.size = Pt(12)
            run_num.font.bold = True
            run_num.font.color.rgb = RGBColor(0, 0, 0)
            
            # Add reference text
            run_text = p.add_run(ref)
            run_text.font.name = "Times New Roman"
            run_text.font.size = Pt(12)
            run_text.font.color.rgb = RGBColor(0, 0, 0)
            
            # Justified alignment for references
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            set_paragraph_spacing(p, space_before=0, space_after=6, line_spacing=1.0)

    # ---------------- APPENDIX ----------------
    if data.get("appendix") and data["appendix"].strip():
        add_page_break(doc)
        add_heading(doc, "Appendix", level=1)
        add_paragraph(doc, data["appendix"])

    # ---------------- SAVE DOCUMENT ----------------
    os.makedirs("output", exist_ok=True)
    file_path = "output/Research_Paper_IEEE.docx"
    doc.save(file_path)

    return file_path