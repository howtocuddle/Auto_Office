"""
Document creation and editing tools for Xiaomaomi.
"""

import os
import json
import re
from pathlib import Path

from ..registry import tool, get_tool_model

WORKSPACE = Path(os.getenv('XIAOMAOMI_WORKSPACE', '/tmp/xiaomaomi/workspace'))


def _ensure_workspace():
    WORKSPACE.mkdir(parents=True, exist_ok=True)


def _resolve_path(p: str) -> Path:
    path = Path(p).expanduser()
    return path if path.is_absolute() else WORKSPACE / p


@tool(name="document", description="Create and edit documents (docx/pdf/xlsx/pptx)",
      args={"action": "create/add_paragraph/add_heading/add_table/write_cell/append_row/add_slide/read",
            "filename": "Output file path",
            "content": "Content/data (format depends on action)"},
      requires_confirmation=True, category="document")
def document(action: str, filename: str, content: str = None) -> str:
    """
    Unified document tool for creation and editing.
    
    Actions:
      - create: Create new file (content = text content)
      - add_paragraph: Add paragraph to docx
      - add_heading: Add heading (content = "Text|Level")
      - add_table: Add table (content = CSV or JSON array)
      - write_cell: Write to xlsx cell (content = "A1|value")
      - append_row: Append row to xlsx (content = "val1,val2,val3")
      - add_slide: Add pptx slide (content = "Title|Body")
      - read: Read document content
    """
    _ensure_workspace()
    path = WORKSPACE / filename if not os.path.isabs(filename) else Path(filename)
    ext = path.suffix.lower()
    
    try:
        if action == "create":
            if ext == '.docx':
                from docx import Document
                doc = Document()
                lines = (content or "").strip().split('\n')
                if lines:
                    doc.add_heading(lines[0], 0)
                    for line in lines[1:]:
                        if line.strip():
                            doc.add_paragraph(line)
                doc.save(str(path))
            elif ext == '.pdf':
                from reportlab.pdfgen import canvas
                from reportlab.lib.pagesizes import letter
                c = canvas.Canvas(str(path), pagesize=letter)
                y = 750
                for line in (content or "").split('\n'):
                    c.drawString(40, y, line[:80])
                    y -= 15
                    if y < 50:
                        c.showPage()
                        y = 750
                c.save()
            elif ext == '.xlsx':
                from openpyxl import Workbook
                wb = Workbook()
                for line in (content or "").split('\n'):
                    if line.strip():
                        wb.active.append(line.split(','))
                wb.save(str(path))
            elif ext == '.pptx':
                from pptx import Presentation
                prs = Presentation()
                slide = prs.slides.add_slide(prs.slide_layouts[0])
                lines = (content or "").strip().split('\n')
                if lines and slide.shapes.title:
                    slide.shapes.title.text = lines[0]
                if len(lines) > 1 and len(slide.placeholders) > 1:
                    slide.placeholders[1].text = '\n'.join(lines[1:])
                prs.save(str(path))
            elif ext in ['.txt', '.md']:
                path.write_text(content or "")
            else:
                return f"Unsupported format: {ext}"
            return f"Created: {path}"
            
        elif action == "add_paragraph" and ext == '.docx':
            from docx import Document
            doc = Document(str(path)) if path.exists() else Document()
            doc.add_paragraph(content or "")
            doc.save(str(path))
            return "Paragraph added."
            
        elif action == "add_heading" and ext == '.docx':
            from docx import Document
            doc = Document(str(path)) if path.exists() else Document()
            parts = (content or "Heading|1").split('|')
            text, level = parts[0], int(parts[1]) if len(parts) > 1 else 1
            doc.add_heading(text, level)
            doc.save(str(path))
            return f"Heading (L{level}) added."
            
        elif action == "add_table" and ext == '.docx':
            from docx import Document
            doc = Document(str(path)) if path.exists() else Document()
            try:
                rows = json.loads(content)
            except:
                rows = [line.split(',') for line in content.strip().split('\n')]
            if rows:
                table = doc.add_table(rows=len(rows), cols=len(rows[0]))
                for i, row in enumerate(rows):
                    for j, val in enumerate(row):
                        table.cell(i, j).text = str(val)
            doc.save(str(path))
            return "Table added."
            
        elif action == "write_cell" and ext == '.xlsx':
            from openpyxl import load_workbook, Workbook
            wb = load_workbook(str(path)) if path.exists() else Workbook()
            parts = content.split('|', 1)
            cell, value = parts[0], parts[1] if len(parts) > 1 else ""
            wb.active[cell] = value
            wb.save(str(path))
            return f"Written to {cell}."
            
        elif action == "append_row" and ext == '.xlsx':
            from openpyxl import load_workbook, Workbook
            wb = load_workbook(str(path)) if path.exists() else Workbook()
            wb.active.append(content.split(','))
            wb.save(str(path))
            return "Row appended."
            
        elif action == "add_slide" and ext == '.pptx':
            from pptx import Presentation
            prs = Presentation(str(path)) if path.exists() else Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            parts = (content or "|").split('|')
            if slide.shapes.title:
                slide.shapes.title.text = parts[0]
            if len(parts) > 1 and len(slide.placeholders) > 1:
                slide.placeholders[1].text = parts[1]
            prs.save(str(path))
            return "Slide added."
            
        elif action == "read":
            if not path.exists():
                return f"Not found: {path}"
            if ext == '.docx':
                from docx import Document
                doc = Document(str(path))
                return '\n'.join(p.text for p in doc.paragraphs)[:5000]
            elif ext == '.xlsx':
                from openpyxl import load_workbook
                wb = load_workbook(str(path))
                return '\n'.join(str(row) for row in wb.active.iter_rows(values_only=True))[:5000]
            elif ext in ['.txt', '.md']:
                return path.read_text()[:5000]
            else:
                return f"Cannot read: {ext}"
        else:
            return f"Invalid action '{action}' for {ext}"
            
    except ImportError as e:
        return f"Missing library: {e}"
    except Exception as e:
        return f"Error: {e}"


def _create_pptx(path: Path, data: dict) -> str:
    """Create a PowerPoint presentation from structured data."""
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.enum.shapes import MSO_SHAPE
    
    prs = Presentation()
    
    # Title slide
    if 'title' in data:
        slide = prs.slides.add_slide(prs.slide_layouts[0])
        if slide.shapes.title:
            slide.shapes.title.text = data['title']
        if slide.placeholders[1] and 'subtitle' in data:
            slide.placeholders[1].text = data['subtitle']
    
    for slide_data in data.get('slides', []):
        layout_idx = slide_data.get('layout', 1)
        
        # Auto-detect layout
        if 'layout' not in slide_data:
            if 'image_path' in slide_data:
                layout_idx = 5
                if 'bullets' in slide_data:
                    layout_idx = 1
            elif 'content' in slide_data:
                 layout_idx = 3
        
        slide = prs.slides.add_slide(prs.slide_layouts[layout_idx])
        
        if slide.shapes.title and 'title' in slide_data:
            slide.shapes.title.text = slide_data['title']
        
        # Bullets
        if 'bullets' in slide_data:
            body = None
            for shape in slide.placeholders:
                if shape.placeholder_format.idx == 1:
                    body = shape
                    break
            if body:
                tf = body.text_frame
                tf.clear()
                for i, bullet in enumerate(slide_data['bullets']):
                    p = tf.add_paragraph() if i > 0 else tf.paragraphs[0]
                    p.text = bullet
                    p.level = 0
                    p.font.size = Pt(18)
                    if 'color' in slide_data:
                        try:
                            c = slide_data['color']
                            p.font.color.rgb = RGBColor(c[0], c[1], c[2])
                        except: pass

        # Image
        if 'image_path' in slide_data:
            img_path = _resolve_path(slide_data['image_path'])
            if img_path.exists():
                if layout_idx == 1:
                    left = Inches(5.5)
                    top = Inches(2)
                    height = Inches(4.5)
                    slide.shapes.add_picture(str(img_path), left, top, height=height)
                else:
                    left = Inches(1)
                    top = Inches(2)
                    height = Inches(5)
                    slide.shapes.add_picture(str(img_path), left, top, height=height)

        # Charts
        if 'charts' in slide_data:
            for chart_data in slide_data['charts']:
                chart_type = chart_data.get('type', 'bar').lower()
                cdata = CategoryChartData()
                cdata.categories = chart_data.get('categories', [])
                for series in chart_data.get('series', []):
                    cdata.add_series(series['name'], series['values'])
                
                x, y, cx, cy = Inches(2), Inches(2), Inches(6), Inches(4.5)
                if 'position' in chart_data:
                    p = chart_data['position']
                    x, y, cx, cy = Inches(p[0]), Inches(p[1]), Inches(p[2]), Inches(p[3])
                
                type_map = {
                    'bar': XL_CHART_TYPE.COLUMN_CLUSTERED,
                    'pie': XL_CHART_TYPE.PIE,
                    'line': XL_CHART_TYPE.LINE
                }
                slide.shapes.add_chart(type_map.get(chart_type, XL_CHART_TYPE.COLUMN_CLUSTERED), x, y, cx, cy, cdata)

        # Shapes
        if 'shapes' in slide_data:
            for shape_data in slide_data['shapes']:
                shape_type = shape_data.get('type', 'rect').lower()
                x, y, cx, cy = Inches(1), Inches(1), Inches(1), Inches(1)
                if 'position' in shape_data:
                    p = shape_data['position']
                    x, y, cx, cy = Inches(p[0]), Inches(p[1]), Inches(p[2]), Inches(p[3])
                
                shape_map = {
                    'rect': MSO_SHAPE.RECTANGLE,
                    'oval': MSO_SHAPE.OVAL,
                    'arrow': MSO_SHAPE.RIGHT_ARROW,
                    'textbox': MSO_SHAPE.RECTANGLE # Textbox handled differently usually, but using rect for simplicity
                }
                
                if shape_type == 'textbox':
                    shape = slide.shapes.add_textbox(x, y, cx, cy)
                else:
                    shape = slide.shapes.add_shape(shape_map.get(shape_type, MSO_SHAPE.RECTANGLE), x, y, cx, cy)
                
                if 'text' in shape_data:
                    shape.text = shape_data['text']
                
                if 'color' in shape_data:
                    try:
                        c = shape_data['color']
                        shape.fill.solid()
                        shape.fill.fore_color.rgb = RGBColor(c[0], c[1], c[2])
                    except: pass

    prs.save(str(path))
    return f"Created: {path}"


def _create_xlsx(path: Path, data: dict) -> str:
    """Create an Excel spreadsheet from structured data."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, LineChart, Reference
    
    wb = Workbook()
    ws = wb.active
    
    if 'title' in data:
        ws.title = data['title'][:31]
    
    # Styles
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                         top=Side(style='thin'), bottom=Side(style='thin'))
    
    # Headers
    headers = data.get('headers', [])
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border
    
    # Data
    for row_idx, row_data in enumerate(data.get('rows', []), start=2):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            if isinstance(value, (int, float)):
                cell.number_format = '#,##0.00'
    
    # Auto-fit columns
    for col in range(1, len(headers) + 1):
        col_letter = get_column_letter(col)
        ws.column_dimensions[col_letter].width = 15

    # Charts
    if 'charts' in data:
        for chart_data in data['charts']:
            chart_type = chart_data.get('type', 'bar').lower()
            title = chart_data.get('title', 'Chart')
            
            if chart_type == 'bar':
                chart = BarChart()
            else:
                chart = LineChart()
            
            chart.title = title
            chart.style = 10
            
            # Assuming data starts at row 2, col 2 (values) and categories at col 1
            # This is a simplification; robust implementation would need exact ranges
            data_ref = Reference(ws, min_col=2, min_row=1, max_row=len(data.get('rows', []))+1, max_col=len(headers))
            cats_ref = Reference(ws, min_col=1, min_row=2, max_row=len(data.get('rows', []))+1)
            
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            
            ws.add_chart(chart, "E2") # Place chart at E2

    wb.save(str(path))
    return f"Created: {path}"


def _create_docx(path: Path, data: dict) -> str:
    """Create a Word document from structured data."""
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    
    doc = Document()
    
    # Title
    if 'title' in data:
        doc.add_heading(data['title'], 0)
    
    if 'subtitle' in data:
        p = doc.add_paragraph(data['subtitle'])
        p.style = 'Subtitle'
    
    # Sections
    for section in data.get('sections', []):
        level = section.get('level', 1)
        if 'heading' in section:
            doc.add_heading(section['heading'], level)
        
        for para in section.get('content', []):
            p = doc.add_paragraph(para)
            if 'style' in section:
                try: p.style = section['style']
                except: pass
        
        # Tables
        if 'table' in section:
            rows = section['table']
            if rows:
                table = doc.add_table(rows=len(rows), cols=len(rows[0]))
                table.style = 'Table Grid'
                for i, row in enumerate(rows):
                    for j, val in enumerate(row):
                        cell = table.cell(i, j)
                        cell.text = str(val)
                        if i == 0: # Header row
                            for paragraph in cell.paragraphs:
                                for run in paragraph.runs:
                                    run.font.bold = True

    doc.save(str(path))
    return f"Created: {path}"


def _create_odt(path: Path, data: dict) -> str:
    """Create an ODT document from structured data."""
    try:
        from odf.opendocument import OpenDocumentText
        from odf.text import H, P
        
        doc = OpenDocumentText()
        
        if 'title' in data:
            h = H(outlinelevel=1, text=data['title'])
            doc.text.addElement(h)
        
        for para in data.get('paragraphs', []):
            p = P(text=para)
            doc.text.addElement(p)
        
        for section in data.get('sections', []):
            if 'heading' in section:
                level = section.get('level', 1)
                h = H(outlinelevel=level, text=section['heading'])
                doc.text.addElement(h)
            for para in section.get('content', []):
                p = P(text=para)
                doc.text.addElement(p)
        
        doc.save(str(path))
        return f"Created: {path}"
        
    except ImportError:
        txt_path = path.with_suffix('.txt')
        content = data.get('title', '') + '\n\n'
        content += '\n\n'.join(data.get('paragraphs', []))
        txt_path.write_text(content)
        return f"Created: {txt_path} (odfpy not installed, saved as txt)"


@tool(name="office", description="AI-powered document creation and editing",
      args={"instruction": "What to create/edit", "filename": "Output filename"},
      requires_confirmation=True, category="document")
def office(instruction: str, filename: str) -> str:
    """
    Use AI to generate professional office documents.
    
    Supports: .docx, .pptx, .xlsx, .odt, .txt, .md
    """
    _ensure_workspace()
    path = WORKSPACE / filename if not os.path.isabs(filename) else Path(filename)
    ext = path.suffix.lower()
    
    format_prompts = {
        '.docx': """Generate a professional Word document. Return ONLY valid JSON:
{
  "title": "Document Title",
  "subtitle": "Optional Subtitle",
  "sections": [
    {"heading": "Section Title", "level": 1, "content": ["paragraph 1"], "style": "Normal"},
    {"heading": "Data Table", "level": 2, "table": [["Header1", "Header2"], ["Val1", "Val2"]]}
  ]
}""",
        '.pptx': """Generate a professional presentation. Return ONLY valid JSON:
{
  "title": "Presentation Title",
  "slides": [
    {"title": "Slide Title", "bullets": ["Point 1"], "image_path": "/path/to/img.jpg"},
    {"title": "Chart Slide", "charts": [{"type": "bar", "categories": ["A", "B"], "series": [{"name": "S1", "values": [10, 20]}]}]},
    {"title": "Shapes", "shapes": [{"type": "rect", "text": "Box", "position": [1, 2, 2, 1], "color": [255, 0, 0]}]}
  ]
}""",
        '.xlsx': """Generate spreadsheet data. Return ONLY valid JSON:
{
  "title": "Sheet Title",
  "headers": ["Category", "Value1", "Value2"],
  "rows": [
    ["A", 10, 20],
    ["B", 30, 40]
  ],
  "charts": [{"type": "bar", "title": "Data Chart"}]
}""",
        '.odt': """Generate a document structure. Return ONLY valid JSON:
{
  "title": "Document Title",
  "paragraphs": ["Paragraph 1 content", "Paragraph 2 content"]
}""",
    }
    
    if ext in ['.txt', '.md']:
        format_prompt = "Generate the content as plain text/markdown. Be professional and well-structured."
    elif ext not in format_prompts:
        return f"Unsupported format: {ext}. Supported: docx, pptx, xlsx, odt, txt, md"
    else:
        format_prompt = format_prompts[ext]
    
    try:
        from ...providers import get_provider
        
        model = get_tool_model('office')
        provider = get_provider('openrouter', model=model)
        
        messages = [
            {"role": "system", "content": f"You are a professional document creator. {format_prompt}"},
            {"role": "user", "content": f"Create content for: {instruction}"}
        ]
        
        response = provider.generate(messages, temperature=0.7, max_tokens=2048)
        
        if ext in ['.txt', '.md']:
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(response)
            return f"Created: {path}"
        
        json_text = response
        if '```json' in response:
            json_text = response.split('```json')[1].split('```')[0]
        elif '```' in response:
            json_text = response.split('```')[1].split('```')[0]
        
        try:
            data = json.loads(json_text.strip())
        except json.JSONDecodeError:
            match = re.search(r'\{[\s\S]*\}', response)
            if match:
                data = json.loads(match.group())
            else:
                return _create_simple_doc(path, ext, instruction, response)
        
        path.parent.mkdir(parents=True, exist_ok=True)
        
        if ext == '.docx':
            return _create_docx(path, data)
        elif ext == '.pptx':
            return _create_pptx(path, data)
        elif ext == '.xlsx':
            return _create_xlsx(path, data)
        elif ext == '.odt':
            return _create_odt(path, data)
            
    except ImportError as e:
        return f"Missing library: {e}"
    except Exception as e:
        return f"Error creating document: {e}"
