# -*- coding: utf-8 -*-
"""
A script to convert a Markdown file to a DOCX file.

This script provides functionality to convert a given Markdown file (.md)
into a Microsoft Word document (.docx), preserving basic formatting such
as headings, paragraphs, and bold text. It also includes an automatically
generated Table of Contents (TOC) at the beginning of the document.

:author: Rik Bon
:email: rikbon@gmail.com
:version: 1.0
"""

import sys
import os
import re
import io
import argparse
import requests
from docx import Document
from docx.shared import RGBColor, Pt, Inches
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


class MarkdownConverter:
    def __init__(self, input_file):
        self.input_file = input_file
        self.document = Document()
        self.current_paragraph_lines = []
        self.code_block_content = []
        self.blockquote_lines = []
        self.list_lines = []
        
        # State flags
        self.in_code_block = False
        self.in_blockquote = False
        self.in_list = False

    def add_horizontal_rule(self, paragraph, border_color="000000", border_width=12):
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

    def add_image_from_url(self, url, width=None, height=None):
        try:
            response = requests.get(url, stream=True)
            response.raise_for_status()
            image_stream = io.BytesIO(response.content)
            if width and height:
                self.document.add_picture(image_stream, width=Inches(width), height=Inches(height))
            elif width:
                self.document.add_picture(image_stream, width=Inches(width))
            elif height:
                self.document.add_picture(image_stream, height=Inches(height))
            else:
                self.document.add_picture(image_stream)
        except requests.exceptions.RequestException as e:
            print(f"Error downloading image from {url}: {e}")
        except Exception as e:
             print(f"Error adding image: {e}")

    def add_hyperlink(self, paragraph, url, text, color=None, underline=True):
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

    def add_toc(self):
        """
        Adds a Table of Contents placeholder to the document.
        """
        paragraph = self.document.add_paragraph()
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

    def add_formatted_runs(self, paragraph_obj, text):
        # Regex to find markdown links
        link_regex = r'\[([^\]]+)\]\(([^)]+)\)'
        
        parts = re.split(link_regex, text)
        
        i = 0
        while i < len(parts):
            text_part = parts[i]
            
            # Helper to split by delimiters while keeping them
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
                self.add_hyperlink(paragraph_obj, link_url, link_text, color=RGBColor(0x00, 0x00, 0xFF))

            i += 3

    def flush_paragraph(self):
        if self.current_paragraph_lines:
            p = self.document.add_paragraph()
            self.add_formatted_runs(p, ' '.join(self.current_paragraph_lines))
            self.current_paragraph_lines = []

    def flush_blockquote(self):
        if self.blockquote_lines:
            p = self.document.add_paragraph(style='Quote')
            self.add_formatted_runs(p, ' '.join(self.blockquote_lines))
            self.blockquote_lines = []
        self.in_blockquote = False

    def flush_list(self):
        if self.list_lines:
            for item_line in self.list_lines:
                indent_level = len(item_line) - len(item_line.lstrip(' '))
                stripped_line = item_line.lstrip(' ')
                if stripped_line.startswith('- '):
                    list_text = stripped_line[2:]
                    # Cap list level at 3
                    level = min(indent_level // 2 + 1, 3)
                    list_style = f'List Bullet {level}' if level > 1 else 'List Bullet'
                    try:
                         self.add_formatted_runs(self.document.add_paragraph(style=list_style), list_text)
                    except KeyError:
                        # Fallback if style doesn't exist
                        p = self.document.add_paragraph(style='List Paragraph')
                        self.add_formatted_runs(p, list_text)

                elif re.match(r'^\d+\. ', stripped_line):
                    list_text = stripped_line.split('. ', 1)[1]
                    # Cap list level at 3
                    level = min(indent_level // 2 + 1, 3)
                    list_style = f'List Number {level}' if level > 1 else 'List Number'
                    try:
                        self.add_formatted_runs(self.document.add_paragraph(style=list_style), list_text)
                    except KeyError:
                        # Fallback if style doesn't exist
                        p = self.document.add_paragraph(style='List Paragraph')
                        self.add_formatted_runs(p, list_text)
                else: # Continuation of list item
                    self.add_formatted_runs(self.document.add_paragraph(), stripped_line) 

            self.list_lines = []
        self.in_list = False

    def flush_all(self):
        self.flush_paragraph()
        self.flush_blockquote()
        self.flush_list()

    def process_code_block(self, line):
        if line.startswith('```'):
            self.flush_all()
            if self.in_code_block:
                p = self.document.add_paragraph()
                run = p.add_run('\n'.join(self.code_block_content))
                run.font.name = 'Courier New'
                run.font.size = Pt(10)
                self.code_block_content = []
                self.in_code_block = False
            else:
                self.in_code_block = True
            return True
        
        if self.in_code_block:
            self.code_block_content.append(line)
            return True
        return False

    def convert(self, output_path=None):
        if not os.path.exists(self.input_file):
            print(f"Error: File not found at {self.input_file}")
            return

        self.document.add_heading('Table of Contents', level=1)
        self.add_toc()

        with open(self.input_file, 'r', encoding='utf-8') as f:
            md_text = f.read()

        lines = md_text.splitlines()

        for line in lines:
            stripped_line = line.strip()

            # Handle blank lines
            if stripped_line == '':
                self.flush_all()
                if not self.in_code_block:
                    self.document.add_paragraph('') # Add a blank paragraph for separation
                continue

            # Code block handling
            if self.process_code_block(line):
                continue

            # Blockquote handling
            if line.startswith('> '):
                self.flush_paragraph()
                self.flush_list()
                self.blockquote_lines.append(line[2:])
                self.in_blockquote = True
                continue
            elif self.in_blockquote and not line.startswith('> '): # End of blockquote
                self.flush_blockquote()

            # List handling
            if line.startswith('- ') or re.match(r'^\d+\. ', line.lstrip()):
                self.flush_paragraph()
                self.flush_blockquote()
                self.list_lines.append(line)
                self.in_list = True
                continue
            elif self.in_list and not (line.startswith('- ') or re.match(r'^\d+\. ', line.lstrip())): # End of list
                self.flush_list()

            # Headings
            if line.startswith('# '):
                self.flush_all()
                self.document.add_heading(line[2:], level=1)
            elif line.startswith('## '):
                self.flush_all()
                self.document.add_heading(line[3:], level=2)
            elif line.startswith('### '):
                self.flush_all()
                self.document.add_heading(line[4:], level=3)
            # Horizontal Rule
            elif line == '---':
                self.flush_all()
                self.add_horizontal_rule(self.document.add_paragraph())
            # Images
            elif re.match(r'!\[([^\]]*)\]\(([^)]*)\)', line):
                self.flush_all()
                match = re.match(r'!\[([^\]]*)\]\(([^)]*)\)', line)
                # alt_text = match.group(1) # Unused for now
                full_url_string = match.group(2)

                url = full_url_string
                width = None
                height = None

                dimension_match = re.search(r' =(\d+(?:\.\d+)?)x(\d+(?:\.\d+)?)', full_url_string)
                if dimension_match:
                    width = float(dimension_match.group(1))
                    height = float(dimension_match.group(2))
                    url = full_url_string.split(' =')[0]

                self.add_image_from_url(url, width, height)
            # Regular paragraph text
            else:
                self.current_paragraph_lines.append(line)

        # Process any remaining content at the end of the document
        self.flush_all()

        if output_path is None:
            output_path = os.path.splitext(self.input_file)[0] + '.docx'
        
        try:
            self.document.save(output_path)
            print(f"Successfully converted {self.input_file} to {output_path}")
        except Exception as e:
            print(f"Error saving document: {e}")

def main():
    parser = argparse.ArgumentParser(description="Convert Markdown to DOCX.")
    parser.add_argument("input_file", help="Path to the input Markdown file.")
    parser.add_argument("-o", "--output", help="Path to the output DOCX file.", default=None)
    
    args = parser.parse_args()

    if not args.input_file.endswith('.md'):
         print("Error: Input file must be a Markdown file (.md)")
         sys.exit(1)

    converter = MarkdownConverter(args.input_file)
    converter.convert(args.output)

if __name__ == "__main__":
    main()
