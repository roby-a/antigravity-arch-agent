# /// script
# dependencies = [
#   "python-docx",
# ]
# ///

import os
import sys
import docx
from docx.document import Document
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph

def iter_block_items(parent):
    """
    Yield each paragraph and table child within parent, in document order.
    """
    if isinstance(parent, Document):
        parent_elm = parent.element.body
    elif isinstance(parent, _Cell):
        parent_elm = parent._tc
    else:
        raise ValueError("Invalid parent type")

    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)

def format_paragraph_text(p):
    """
    Extracts text from a paragraph, applying markdown bold/italic formatting based on runs.
    """
    text = ""
    for run in p.runs:
        run_text = run.text
        if not run_text:
            continue
        
        is_bold = run.bold
        is_italic = run.italic
        
        # Check style names as fallback
        if run.style:
            style_name = run.style.name.lower()
            if "bold" in style_name:
                is_bold = True
            if "italic" in style_name:
                is_italic = True

        stripped = run_text.strip()
        if not stripped:
            text += run_text
            continue

        # Preserve spacing around formatted text
        left_space = run_text[:len(run_text) - len(run_text.lstrip())]
        right_space = run_text[len(run_text.rstrip()):]

        formatted = stripped
        if is_bold:
            formatted = f"**{formatted}**"
        if is_italic:
            formatted = f"*{formatted}*"

        text += left_space + formatted + right_space
    return text

def docx_to_markdown(docx_path):
    if not os.path.exists(docx_path):
        print(f"Error: File {docx_path} does not exist.", file=sys.stderr)
        sys.exit(1)

    doc = docx.Document(docx_path)
    markdown_lines = []
    
    for block in iter_block_items(doc):
        if isinstance(block, Paragraph):
            style_name = block.style.name if block.style else ""
            text = format_paragraph_text(block)
            
            if not text.strip():
                # Add empty line if it's an empty paragraph
                if not text:
                    markdown_lines.append("")
                continue

            if style_name.startswith("Heading 1"):
                markdown_lines.append(f"\n# {text}")
            elif style_name.startswith("Heading 2"):
                markdown_lines.append(f"\n## {text}")
            elif style_name.startswith("Heading 3"):
                markdown_lines.append(f"\n### {text}")
            elif style_name.startswith("Heading 4"):
                markdown_lines.append(f"\n#### {text}")
            elif style_name == "List Bullet":
                markdown_lines.append(f"* {text}")
            elif style_name == "List Number":
                markdown_lines.append(f"1. {text}")
            else:
                markdown_lines.append(text)
        
        elif isinstance(block, Table):
            markdown_lines.append("") # Spacer
            table_lines = []
            for i, row in enumerate(block.rows):
                row_cells = []
                for cell in row.cells:
                    # Collect and merge text from cell paragraphs
                    cell_text = " ".join(format_paragraph_text(p).strip() for p in cell.paragraphs if p.text.strip())
                    cell_text = cell_text.replace("\n", "<br>").replace("|", "\\|")
                    row_cells.append(cell_text)
                
                table_lines.append("| " + " | ".join(row_cells) + " |")
                
                if i == 0:
                    # Header separator row
                    dividers = ["---"] * len(row.cells)
                    table_lines.append("| " + " | ".join(dividers) + " |")
            
            markdown_lines.extend(table_lines)
            markdown_lines.append("") # Spacer

    return "\n".join(markdown_lines)

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: docx_to_md.py <input.docx>", file=sys.stderr)
        sys.exit(1)

    input_docx = sys.argv[1]
    md_content = docx_to_markdown(input_docx)
    print(md_content)
