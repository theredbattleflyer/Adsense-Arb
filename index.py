import re
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

def generate_report_docx(markdown_text, output_filename="AdSense_Arbitrage_V9_Manual.docx"):
    """
    Parses the Markdown text and generates a formatted DOCX manual.
    """
    doc = Document()
    
    # --- Styles Configuration ---
    # Set default font to something professional like Calibri or Arial
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Calibri'
    font.size = Pt(11)

    # Configure Heading Styles
    for i in range(1, 4):
        h_style = doc.styles[f'Heading {i}']
        h_font = h_style.font
        h_font.name = 'Arial'
        h_font.bold = True
        h_font.color.rgb = RGBColor(0, 51, 102) # Dark Blue
        if i == 1:
            h_font.size = Pt(24)
        elif i == 2:
            h_font.size = Pt(18)
        elif i == 3:
            h_font.size = Pt(14)

    # --- Title Page ---
    title = doc.add_heading('ADSENSE ARBITRAGE — V9 DETAILED EDITION', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph('\n')
    subtitle = doc.add_paragraph('A Comprehensive Technical Manual and Strategic Report\nfor High-Volume Media Buyers')
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.style = 'Quote'
    doc.add_paragraph('\n' * 4)
    meta = doc.add_paragraph('Version: 9.0 (RSOC & Compliance Focused)\nDate: November 2025')
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_page_break()
    
    # --- Parsing Logic ---
    lines = markdown_text.split('\n')
    current_table = False
    table_data =

    for line in lines:
        line = line.strip()
        
        # Skip metadata already used
        if line.startswith("# ADSENSE") or line.startswith("Version:") or line.startswith("Date:"):
            continue
        if line == "---":
            doc.add_paragraph('_' * 50).alignment = WD_ALIGN_PARAGRAPH.CENTER
            continue

        # Headings
        if line.startswith('## '):
            doc.add_heading(line.replace('## ', ''), level=1)
        elif line.startswith('### '):
            doc.add_heading(line.replace('### ', ''), level=2)
        elif line.startswith('#### '):
            doc.add_heading(line.replace('#### ', ''), level=3)
            
        # Tables
        elif line.startswith('|'):
            current_table = True
            row = [cell.strip() for cell in line.strip('|').split('|')]
            if '---' in row: # Skip separator line
                continue
            table_data.append(row)
            
        # Process end of table or standard text
        else:
            if current_table:
                # Flush table to doc
                if table_data:
                    rows = len(table_data)
                    cols = len(table_data)
                    table = doc.add_table(rows=rows, cols=cols)
                    table.style = 'Table Grid'
                    for r, row_content in enumerate(table_data):
                        for c, cell_content in enumerate(row_content):
                            if c < cols:
                                cell = table.cell(r, c)
                                cell.text = cell_content
                                # Bold headers
                                if r == 0:
                                    for paragraph in cell.paragraphs:
                                        for run in paragraph.runs:
                                            run.font.bold = True
                    doc.add_paragraph() # Spacer
                table_data =
                current_table = False

            # Bullet Points
            if line.startswith('* ') or line.startswith('- '):
                doc.add_paragraph(line[2:], style='List Bullet')
            # Numbered Lists
            elif re.match(r'^\d+\.', line):
                text = re.sub(r'^\d+\.\s*', '', line)
                doc.add_paragraph(text, style='List Number')
            # Equations (LaTeX visualization as text for now)
            elif line.startswith('$$'):
                doc.add_paragraph(line.replace('$$', ''), style='Quote')
            # Standard Text
            elif line:
                doc.add_paragraph(line)

    doc.save(output_filename)
    print(f"Report generated: {output_filename}")

# Note: In a live environment, the 'markdown_text' variable would contain the full report content.
