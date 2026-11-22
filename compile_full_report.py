import os
import sys
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

from report_front_matter import create_front_matter
from report_ch1_ch2 import add_chapter_1, add_chapter_2
from report_ch3_ch4 import add_chapter_3, add_chapter_4
from report_ch5_ch6 import add_chapter_5, add_chapter_6

def build_document():
    print("Initializing docx Document...")
    doc = docx.Document()

    # Configure primary section geometry (1.0 inch margins)
    section = doc.sections[0]
    section.top_margin = Inches(1.0)
    section.bottom_margin = Inches(1.0)
    section.left_margin = Inches(1.0)
    section.right_margin = Inches(1.0)
    section.page_width = Inches(8.27)  # A4 standard
    section.page_height = Inches(11.69) # A4 standard

    # Configure styles
    styles = doc.styles
    normal_style = styles['Normal']
    normal_style.font.name = 'Times New Roman'
    normal_style.font.size = Pt(12)
    normal_style.font.color.rgb = RGBColor(0, 0, 0)
    normal_style.paragraph_format.line_spacing = 1.5
    normal_style.paragraph_format.space_after = Pt(6)

    # Configure headers and footers
    header = section.header
    p_hdr = header.paragraphs[0]
    p_hdr.text = "DTU Minor Project Report (CO401) | Plant Disease Prediction Using Lightweight Deep Learning"
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_hdr.runs[0].font.name = "Times New Roman"
    p_hdr.runs[0].font.size = Pt(8.5)
    p_hdr.runs[0].font.italic = True
    p_hdr.runs[0].font.color.rgb = RGBColor(120, 120, 120)

    footer = section.footer
    p_ftr = footer.paragraphs[0]
    p_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # Add page number field to footer
    r_ftr = p_ftr.add_run("Page ")
    r_ftr.font.name = "Times New Roman"
    r_ftr.font.size = Pt(9.5)
    fldSimple = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls('w'))
    p_ftr._p.append(fldSimple)
    r_ftr2 = p_ftr.add_run(" of ")
    r_ftr2.font.name = "Times New Roman"
    r_ftr2.font.size = Pt(9.5)
    fldSimple2 = parse_xml(r'<w:fldSimple %s w:instr="NUMPAGES"/>' % nsdecls('w'))
    p_ftr._p.append(fldSimple2)

    print("Adding Front Matter...")
    create_front_matter(doc)

    print("Adding Chapter 1 and Chapter 2...")
    add_chapter_1(doc)
    add_chapter_2(doc)

    print("Adding Chapter 3 and Chapter 4...")
    add_chapter_3(doc)
    add_chapter_4(doc)

    print("Adding Chapter 5, Chapter 6, and References...")
    add_chapter_5(doc)
    add_chapter_6(doc)

    output_path = r"D:\archive\plant-disease-prediction\Plant_Disease_Prediction_DTU_BTP_Report.docx"
    doc.save(output_path)
    alt_path = r"D:\archive\Plant_Disease_Prediction_DTU_BTP_Report.docx"
    doc.save(alt_path)
    print(f"Document successfully created and saved to: {output_path} and {alt_path}")

if __name__ == "__main__":
    build_document()
