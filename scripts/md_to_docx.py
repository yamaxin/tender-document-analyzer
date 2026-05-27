#!/usr/bin/env python3
"""
Markdown转DOCX转换脚本
用于将招标文件分析报告和废标条款核查对照表从Markdown转换为DOCX格式

使用方式:
    PYTHONPATH=/usr/local/lib/python3.14/site-packages python3 md_to_docx.py <输入md文件> <输出docx文件>

注意: Mac系统python-docx安装在 /usr/local/lib/python3.14/site-packages
"""

import re
import sys
import os

sys.path.insert(0, '/usr/local/lib/python3.14/site-packages')

from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn


def md_to_docx(md_path, docx_path):
    """将Markdown文件转换为DOCX格式"""
    
    with open(md_path, 'r', encoding='utf-8') as f:
        content = f.read()
    
    doc = Document()
    
    # Set default font
    style = doc.styles['Normal']
    style.font.name = '微软雅黑'
    style.font.size = Pt(10.5)
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    
    lines = content.split('\n')
    i = 0
    
    while i < len(lines):
        line = lines[i]
        
        # Skip HTML comments
        if line.strip().startswith('<!--'):
            i += 1
            continue
        
        # Table detection
        if '|' in line and line.strip().startswith('|'):
            table_rows = []
            while i < len(lines) and '|' in lines[i] and lines[i].strip().startswith('|'):
                table_rows.append(lines[i])
                i += 1
            
            rows_data = []
            for row in table_rows:
                # Skip separator rows (only contains -, :, |, space)
                cleaned = row.replace('-', '').replace(':', '').replace('|', '').replace(' ', '').replace('\n', '')
                if cleaned == '':
                    continue
                cells = [c.strip() for c in row.split('|')[1:-1]]
                rows_data.append(cells)
            
            if len(rows_data) >= 2:
                num_cols = max(len(cells) for cells in rows_data)
                tbl = doc.add_table(rows=len(rows_data), cols=num_cols)
                tbl.style = 'Table Grid'
                
                for r_idx, cells in enumerate(rows_data):
                    for c_idx, cell_text in enumerate(cells):
                        cell = tbl.rows[r_idx].cells[c_idx]
                        cell.text = cell_text
                        
                        if r_idx == 0:  # Header row
                            for para in cell.paragraphs:
                                for run in para.runs:
                                    run.bold = True
                                    run.font.size = Pt(9.5)
                                    run.font.name = '微软雅黑'
                                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                        else:
                            for para in cell.paragraphs:
                                for run in para.runs:
                                    run.font.size = Pt(9)
                                    run.font.name = '微软雅黑'
                                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            
            # Add spacing after table
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(6)
            continue
        
        # Heading 1
        if line.startswith('# ') and not line.startswith('## '):
            text = line[2:].strip()
            p = doc.add_heading(text, level=1)
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(6)
            for run in p.runs:
                run.font.name = '微软雅黑'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                run.font.size = Pt(15)
                run.bold = True
        
        # Heading 2
        elif line.startswith('## ') and not line.startswith('### '):
            text = line[3:].strip()
            p = doc.add_heading(text, level=2)
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            for run in p.runs:
                run.font.name = '微软雅黑'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                run.font.size = Pt(13)
                run.bold = True
        
        # Heading 3
        elif line.startswith('### '):
            text = line[4:].strip()
            p = doc.add_heading(text, level=3)
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(3)
            for run in p.runs:
                run.font.name = '微软雅黑'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                run.font.size = Pt(11)
                run.bold = True
        
        # Blockquote
        elif line.startswith('>'):
            p = doc.add_paragraph(line[1:].strip(), style='Quote')
            p.paragraph_format.space_after = Pt(3)
        
        # Horizontal rule
        elif line.strip() in ['---', '***', '___']:
            pass
        
        # Regular paragraph
        elif line.strip():
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(3)
            
            text = line
            # Split by **bold** markers
            parts = re.split(r'(\*\*[^*]+\*\*)', text)
            for part in parts:
                if part.startswith('**') and part.endswith('**'):
                    run = p.add_run(part[2:-2])
                    run.bold = True
                    run.font.name = '微软雅黑'
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                    run.font.size = Pt(10.5)
                elif part:
                    run = p.add_run(part)
                    run.font.name = '微软雅黑'
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                    run.font.size = Pt(10.5)
        else:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(0)
        
        i += 1
    
    doc.save(docx_path)
    print(f"✓ 已保存: {docx_path}")


if __name__ == '__main__':
    if len(sys.argv) != 3:
        print("使用方法: python3 md_to_docx.py <输入md文件> <输出docx文件>")
        sys.exit(1)
    
    md_path = sys.argv[1]
    docx_path = sys.argv[2]
    
    if not os.path.exists(md_path):
        print(f"错误: 文件不存在 {md_path}")
        sys.exit(1)
    
    md_to_docx(md_path, docx_path)
