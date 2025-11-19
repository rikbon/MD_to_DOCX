# -*- coding: utf-8 -*-
"""
A script to convert a Markdown file to a DOCX file.

This script provides functionality to convert a given Markdown file (.md)
into a Microsoft Word document (.docx), preserving basic formatting such
as headings, paragraphs, and bold text. It also includes an automatically
generated Table of Contents (TOC) at the beginning of the document.

:author: Rik Bon
:email: rikbon@gmail.com
:version: 0.7
"""

import sys
import os
import re
import io
import requests
from docx import Document
from docx.shared import RGBColor, Pt, Inches
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def add_horizontal_rule(paragraph, border_color="000000", border_width=12):
    """
    Adds a bottom border to a paragraph to simulate a horizontal rule.
    """
    pPr = paragraph._element.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    pPr.insert_element_before(pBdr, 
        'w:shd', 'w:tabs', 'w:suppressOverlap', 'w:jc', 'w:ind', 'w:contextualSpacing', 'w:spacing', 'w:rhymeDelim', 'w:bidi',
        'w:textDirection', 'w:webHidden', 'w:framePr', 'w:fldAtEnd', 'w:noResolve', 'w:rsidR', 'w:rsidRPr', 'w:ins',
        'w:del', 'w:cr', 'w:onBehalfOf', 'w:adjustRightInd', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:autoSpaceDZ',
        'w:bdr', 'w:cd', 'w:cnfStyle', 'w:divId', 'w:frameIfMissing', 'w:jcl', 'w:keepLines', 'w:keepNext',
        'w:kIns', 'w:kDel', 'w:lvl', 'w:numPr', 'w:outlineLvl', 'w:pageBreakBefore', 'w:pBdr', 'w:pPrChange',
        'w:rPr', 'w:sectPr', 'w:snapToGrid', 'w:spacing', 'w:suppressAutoHyphens', 'w:textboxTightWrap',
        'w:textAlignment', 'w:textDirection', 'w:textOrientation', 'w:topLinePunct', 'w:widowControl', 'w:wordWrap',
        'w:zOrder'
    )
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), str(border_width))
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), border_color)
    pBdr.append(bottom)

def add_image_from_url(document, url, width=None, height=None):
    try:
        response = requests.get(url, stream=True)
        response.raise_for_status()
        image_stream = io.BytesIO(response.content)
        if width and height:
            document.add_picture(image_stream, width=Inches(width), height=Inches(height))
        elif width:
            document.add_picture(image_stream, width=Inches(width))
        elif height:
            document.add_picture(image_stream, height=Inches(height))
        else:
            document.add_picture(image_stream)
    except requests.exceptions.RequestException as e:
        print(f"Error downloading image from {url}: {e}")

def add_hyperlink(paragraph, url, text, color=None, underline=True):
    """
    Adds a hyperlink to a paragraph.
    """
    part = paragraph.part
    rId = part.relate_to(url, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)

    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), rId)

    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')

    if color is not None:
        c = OxmlElement('w:color')
        c.set(qn('w:val'), str(color)[1:])
        rPr.append(c)

    if underline:
        u = OxmlElement('w:u')
        u.set(qn('w:val'), 'single')
        rPr.append(u)

    new_run.append(rPr)
    new_run.text = text
    hyperlink.append(new_run)

    paragraph._element.append(hyperlink)
    return new_run

def add_toc(document):
    """
    Adds a Table of Contents placeholder to the document.
    """
    paragraph = document.add_paragraph()
    run = paragraph.add_run()
    fldChar = OxmlElement('w:fldChar')
    fldChar.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = 'TOC \\o "1-3" \\h \\z \\u'
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'separate')
    fldChar3 = OxmlElement('w:t')
    fldChar3.text = "Right-click to update field."
    fldChar2.append(fldChar3)
    fldChar4 = OxmlElement('w:fldChar')
    fldChar4.set(qn('w:fldCharType'), 'end')
    r_element = run._r
    r_element.append(fldChar)
    r_element.append(instrText)
    r_element.append(fldChar2)
    r_element.append(fldChar4)
    p_element = paragraph._p

def add_formatted_runs(paragraph_obj, text):
    # Regex to find markdown links
    link_regex = r'\[([^\]]+)\]\(([^)]+)\)'
    
    parts = re.split(link_regex, text)
    
    i = 0
    while i < len(parts):
        text_part = parts[i]
        
        tokens = re.split(r'(\*\*\*|\*\*|`|~~|\\*|__|_)', text_part)
        tokens = [token for token in tokens if token] # remove empty strings

        bold = False
        italic = False
        strike = False
        code = False

        j = 0
        while j < len(tokens):
            token = tokens[j]
            if token == '***':
                bold = not bold
                italic = not italic
            elif token == '**' or token == '__':
                bold = not bold
            elif token == '*' or token == '_':
                italic = not italic
            elif token == '~~':
                strike = not strike
            elif token == '`':
                code = not code
            else:
                run = paragraph_obj.add_run(token)
                run.bold = bold
                run.italic = italic
                run.font.strike = strike
                if code:
                    run.font.name = 'Courier New'
            j += 1

        if i + 1 < len(parts):
            link_text = parts[i+1]
            link_url = parts[i+2]
            add_hyperlink(paragraph_obj, link_url, link_text, color=RGBColor(0x00, 0x00, 0xFF))

        i += 3

def convert_md_to_docx(md_file_path):
    """
    Converts a Markdown file to a DOCX file with a Table of Contents.
    """
    if not os.path.exists(md_file_path):
        print(f"Error: File not found at {md_file_path}")
        return

    document = Document()
    document.add_heading('Table of Contents', level=1)
    add_toc(document)

    with open(md_file_path, 'r') as f:
        md_text = f.read()

def convert_md_to_docx(md_file_path):
    """
    Converts a Markdown file to a DOCX file with a Table of Contents.
    """
    if not os.path.exists(md_file_path):
        print(f"Error: File not found at {md_file_path}")
        return

    document = Document()
    document.add_heading('Table of Contents', level=1)
    add_toc(document)

    with open(md_file_path, 'r') as f:
        md_text = f.read()

    lines = md_text.splitlines()
    
    current_paragraph_lines = []
    in_code_block = False
    code_block_content = []
    in_blockquote = False
    blockquote_lines = []
    in_list = False
    list_lines = []

    def process_current_paragraph():
        nonlocal current_paragraph_lines
        if current_paragraph_lines:
            p = document.add_paragraph()
            add_formatted_runs(p, ' '.join(current_paragraph_lines))
            current_paragraph_lines = []

    def process_blockquote():
        nonlocal in_blockquote, blockquote_lines
        if blockquote_lines:
            p = document.add_paragraph(style='Quote')
            add_formatted_runs(p, ' '.join(blockquote_lines))
            blockquote_lines = []
        in_blockquote = False

    def process_list():
        nonlocal in_list, list_lines
        if list_lines:
            # This is still simplified and needs proper list parsing
            for item_line in list_lines:
                indent_level = len(item_line) - len(item_line.lstrip(' '))
                stripped_line = item_line.lstrip(' ')
                if stripped_line.startswith('- '):
                    list_text = stripped_line[2:]
                    # Cap list level at 3
                    level = min(indent_level // 2 + 1, 3)
                    list_style = f'List Bullet {level}' if level > 1 else 'List Bullet'
                    add_formatted_runs(document.add_paragraph(style=list_style), list_text)
                elif re.match(r'^\d+\. ', stripped_line):
                    list_text = stripped_line.split('. ', 1)[1]
                    # Cap list level at 3
                    level = min(indent_level // 2 + 1, 3)
                    list_style = f'List Number {level}' if level > 1 else 'List Number'
                    add_formatted_runs(document.add_paragraph(style=list_style), list_text)
                else: # Continuation of list item
                    add_formatted_runs(document.add_paragraph(), stripped_line) # This is not ideal
            list_lines = []
        in_list = False

    for line in lines:
        stripped_line = line.strip()

        # Handle blank lines
        if stripped_line == '':
            process_current_paragraph()
            process_blockquote()
            process_list()
            document.add_paragraph('') # Add a blank paragraph for separation
            continue

        # Code block handling
        if line.startswith('```'):
            process_current_paragraph()
            process_blockquote()
            process_list()
            if in_code_block:
                p = document.add_paragraph()
                run = p.add_run('\n'.join(code_block_content))
                run.font.name = 'Courier New'
                run.font.size = Pt(10)
                code_block_content = []
                in_code_block = False
            else:
                in_code_block = True
            continue

        if in_code_block:
            code_block_content.append(line)
            continue

        # Blockquote handling
        if line.startswith('> '):
            process_current_paragraph()
            process_list()
            blockquote_lines.append(line[2:])
            in_blockquote = True
            continue
        elif in_blockquote and not line.startswith('> '): # End of blockquote
            process_blockquote()

        # List handling
        if line.startswith('- ') or re.match(r'^\d+\. ', line.lstrip()):
            process_current_paragraph()
            process_blockquote()
            list_lines.append(line)
            in_list = True
            continue
        elif in_list and not (line.startswith('- ') or re.match(r'^\d+\. ', line.lstrip())): # End of list
            process_list()

        # Headings
        if line.startswith('# '):
            process_current_paragraph()
            process_blockquote()
            process_list()
            document.add_heading(line[2:], level=1)
        elif line.startswith('## '):
            process_current_paragraph()
            process_blockquote()
            process_list()
            document.add_heading(line[3:], level=2)
        elif line.startswith('### '):
            process_current_paragraph()
            process_blockquote()
            process_list()
            document.add_heading(line[4:], level=3)
        # Horizontal Rule
        elif line == '---':
            process_current_paragraph()
            process_blockquote()
            process_list()
            add_horizontal_rule(document.add_paragraph())
        # Images
        elif re.match(r'!\[([^\]]*)\]\(([^)]*)\)', line):
            process_current_paragraph()
            process_blockquote()
            process_list()
            match = re.match(r'!\[([^\]]*)\]\(([^)]*)\)', line)
            alt_text = match.group(1)
            full_url_string = match.group(2)

            url = full_url_string
            width = None
            height = None

            dimension_match = re.search(r' =(\d+(?:\.\d+)?)x(\d+(?:\.\d+)?)', full_url_string)
            if dimension_match:
                width = float(dimension_match.group(1))
                height = float(dimension_match.group(2))
                url = full_url_string.split(' =')[0]

            add_image_from_url(document, url, width, height)
        # Regular paragraph text
        else:
            current_paragraph_lines.append(line)

    # Process any remaining content at the end of the document
    process_current_paragraph()
    process_blockquote()
    process_list()

    docx_file_path = os.path.splitext(md_file_path)[0] + '.docx'
    document.save(docx_file_path)
    print(f"Successfully converted {md_file_path} to {docx_file_path}")

    docx_file_path = os.path.splitext(md_file_path)[0] + '.docx'
    document.save(docx_file_path)
    print(f"Successfully converted {md_file_path} to {docx_file_path}")

if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("Usage: python convert.py <input.md>")
    else:
        md_file_path = sys.argv[1]
        if not md_file_path.endswith('.md'):
            print("Error: Input file must be a Markdown file (.md)")
        else:
            convert_md_to_docx(md_file_path)
