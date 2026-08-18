# /// script
# dependencies = [
#   "python-docx",
#   "mistletoe",
#   "requests",
# ]
# ///

import os
import sys
import base64
import requests
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
import mistletoe
from mistletoe.block_token import Heading, Paragraph, List, ListItem, Table, CodeFence, BlockCode
from mistletoe.span_token import RawText, Strong, Emphasis, Link, InlineCode, LineBreak

def add_hyperlink(paragraph, url, text):
    """
    Adds a native hyperlink to a paragraph.
    """
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)

    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')

    # Style: Blue and Single Underline
    c = OxmlElement('w:color')
    c.set(qn('w:val'), '0563C1')
    rPr.append(c)

    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)

    new_run.append(rPr)

    text_node = OxmlElement('w:t')
    text_node.text = text
    new_run.append(text_node)

    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink

def get_link_text(tokens):
    """
    Recursively extract string representation from inline tokens.
    """
    text = ""
    for token in tokens:
        if isinstance(token, RawText):
            text += token.content
        elif hasattr(token, 'children') and token.children:
            text += get_link_text(token.children)
    return text

def add_inline_text(paragraph, tokens, is_bold=False, is_italic=False, is_code=False):
    """
    Format and append inline elements to a paragraph.
    """
    if not tokens:
        return
        
    for token in tokens:
        if isinstance(token, RawText):
            run = paragraph.add_run(token.content)
            run.bold = is_bold
            run.italic = is_italic
            if is_code:
                run.font.name = 'Consolas'
                run.font.size = Pt(9.5)
                run.font.color.rgb = RGBColor(199, 37, 78)
        elif isinstance(token, Strong):
            add_inline_text(paragraph, token.children, is_bold=True, is_italic=is_italic, is_code=is_code)
        elif isinstance(token, Emphasis):
            add_inline_text(paragraph, token.children, is_bold=is_bold, is_italic=True, is_code=is_code)
        elif isinstance(token, InlineCode):
            content = token.children[0].content if token.children else ""
            run = paragraph.add_run(content)
            run.font.name = 'Consolas'
            run.font.size = Pt(9.5)
            run.font.color.rgb = RGBColor(199, 37, 78)
        elif isinstance(token, Link):
            link_text = get_link_text(token.children)
            add_hyperlink(paragraph, token.target, link_text)
        elif isinstance(token, LineBreak):
            paragraph.add_run("\n")

def set_cell_shading(cell, color_hex):
    """
    Apply background shading color to a table cell.
    """
    tcPr = cell._element.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)

def style_header_cell(cell):
    """
    Styles table headers to be dark blue with white bold text.
    """
    set_cell_shading(cell, "1A5276")
    for p in cell.paragraphs:
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.space_before = Pt(2)
        for r in p.runs:
            r.bold = True
            r.font.color.rgb = RGBColor(255, 255, 255)

def embed_mermaid_diagram(doc, mermaid_code):
    """
    Renders Mermaid diagram to PNG using mermaid.ink and inserts it centered.
    """
    try:
        # Base64 URL-safe encode
        graph_bytes = mermaid_code.strip().encode("utf-8")
        base64_bytes = base64.urlsafe_b64encode(graph_bytes)
        base64_string = base64_bytes.decode("ascii")
        
        url = f"https://mermaid.ink/img/{base64_string}"
        
        response = requests.get(url, timeout=15)
        if response.status_code == 200:
            temp_filename = "temp_mermaid.png"
            with open(temp_filename, "wb") as f:
                f.write(response.content)
            
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            
            run = p.add_run()
            run.add_picture(temp_filename, width=Inches(6.0))
            
            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cap.paragraph_format.space_after = Pt(12)
            run_cap = p_cap.add_run("Figure: Architecture Diagram (Rendered from Mermaid)")
            run_cap.italic = True
            run_cap.font.size = Pt(9.0)
            run_cap.font.color.rgb = RGBColor(102, 102, 102)
            
            os.remove(temp_filename)
            return
    except Exception as e:
        print(f"Warning: Failed to render Mermaid diagram dynamically: {e}", file=sys.stderr)
        
    # Fallback code block formatting
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.5)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    
    pPr = p._element.get_or_add_pPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="FFF8E1"/>')
    pPr.append(shd)
    
    pbdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:left w:val="single" w:sz="24" w:space="4" w:color="FFB300"/></w:pBdr>')
    pPr.append(pbdr)
    
    run_err = p.add_run("[Mermaid Diagram Fallback - Could not render image online]\n\n")
    run_err.bold = True
    run_err.font.size = Pt(9.5)
    
    run_code = p.add_run(mermaid_code.strip())
    run_code.font.name = 'Consolas'
    run_code.font.size = Pt(9.0)

def render_blocks(blocks, doc, list_style=None):
    """
    Walk AST blocks recursively and construct python-docx elements.
    """
    for block in blocks:
        if isinstance(block, Heading):
            text = get_link_text(block.children)
            h = doc.add_heading(text, level=block.level)
            
            for r in h.runs:
                r.font.name = 'Calibri'
                if block.level == 1:
                    r.font.size = Pt(18)
                    r.font.color.rgb = RGBColor(26, 82, 118) # Dark Blue
                elif block.level == 2:
                    r.font.size = Pt(14)
                    r.font.color.rgb = RGBColor(46, 134, 193) # Medium Blue
                elif block.level == 3:
                    r.font.size = Pt(12)
                    r.font.color.rgb = RGBColor(51, 51, 51) # Dark Charcoal
                    
            h.paragraph_format.space_before = Pt(12)
            h.paragraph_format.space_after = Pt(6)
            h.paragraph_format.keep_with_next = True

        elif isinstance(block, Paragraph):
            p_style = list_style if list_style else 'Normal'
            p = doc.add_paragraph(style=p_style)
            p.paragraph_format.space_after = Pt(6)
            add_inline_text(p, block.children)

        elif isinstance(block, List):
            sub_style = 'List Number' if block.start is not None else 'List Bullet'
            for item in block.children:
                render_blocks(item.children, doc, list_style=sub_style)

        elif isinstance(block, (CodeFence, BlockCode)):
            is_mermaid = False
            if isinstance(block, CodeFence) and block.language:
                is_mermaid = block.language.strip().lower() == 'mermaid'
            
            content = block.content if hasattr(block, 'content') else "".join(get_link_text(c.children) for c in block.children)
            
            if is_mermaid:
                embed_mermaid_diagram(doc, content)
            else:
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Inches(0.5)
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(6)
                
                pPr = p._element.get_or_add_pPr()
                shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F5F5F5"/>')
                pPr.append(shd)
                
                pbdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:left w:val="single" w:sz="24" w:space="4" w:color="CCCCCC"/></w:pBdr>')
                pPr.append(pbdr)

                run = p.add_run(content.strip())
                run.font.name = 'Consolas'
                run.font.size = Pt(9.0)
                run.font.color.rgb = RGBColor(51, 51, 51)

        elif isinstance(block, Table):
            rows = block.children
            if not rows:
                continue
            
            num_rows = len(rows)
            num_cols = len(rows[0].children)
            
            table = doc.add_table(rows=num_rows, cols=num_cols, style='Table Grid')
            table.autofit = True
            
            for r_idx, row_token in enumerate(rows):
                for c_idx, cell_token in enumerate(row_token.children):
                    cell = table.cell(r_idx, c_idx)
                    p = cell.paragraphs[0]
                    p.paragraph_format.space_after = Pt(2)
                    p.paragraph_format.space_before = Pt(2)
                    add_inline_text(p, cell_token.children)
                    
                    if r_idx == 0:
                        style_header_cell(cell)
                    else:
                        if r_idx % 2 == 0:
                            set_cell_shading(cell, "F9FAFC")

def setup_document(doc):
    # Set standard 1-inch margins
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)
        
    # Setup Normal Style Font
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Calibri'
    font.size = Pt(11)
    font.color.rgb = RGBColor(51, 51, 51)

def md_to_docx(md_path, output_docx_path):
    if not os.path.exists(md_path):
        print(f"Error: Markdown file {md_path} does not exist.", file=sys.stderr)
        sys.exit(1)

    with open(md_path, "r", encoding="utf-8") as f:
        md_text = f.read()

    doc = docx.Document()
    setup_document(doc)
    
    # Parse markdown into mistletoe AST
    parsed = mistletoe.Document(md_text)
    
    # Render AST
    render_blocks(parsed.children, doc)
    
    # Save the output file
    doc.save(output_docx_path)
    print(f"Saved: {output_docx_path}")

if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: md_to_docx.py <input.md> <output.docx>", file=sys.stderr)
        sys.exit(1)

    md_input = sys.argv[1]
    docx_output = sys.argv[2]
    md_to_docx(md_input, docx_output)
