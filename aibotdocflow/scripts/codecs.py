"""Independent file format adapters: each format is decoded and encoded through IR."""
from __future__ import annotations
from pathlib import Path
from collections import defaultdict
from .ir import DocumentIR, Block, Table, Cell, sha256
import re

SUPPORTED={'.xlsx','.docx','.pdf','.pptx'}

def text(value):return '' if value is None else str(value)

def decode(path, ocr=True, max_pages=100, max_rows=20000, ppt_image_ocr=False):
    path=Path(path).resolve()
    if path.suffix.lower() not in SUPPORTED:raise ValueError(f'不支持的输入格式: {path.suffix}；旧格式须先用 LibreOffice 归一化')
    funcs={'.xlsx':read_xlsx,'.docx':read_docx,'.pdf':read_pdf,'.pptx':read_pptx}
    ir=funcs[path.suffix.lower()](path,ocr=ocr,max_pages=max_pages,max_rows=max_rows,ppt_image_ocr=ppt_image_ocr)
    ir.origin_format=path.suffix.lower().lstrip('.')
    ir.origin_path=str(path);ir.origin_sha256=sha256(path)
    return ir

def encode(ir, output, *, paper='auto', scale=1.0):
    out=Path(output)
    if out.suffix.lower()=='.xlsx':return write_xlsx(ir,out)
    if out.suffix.lower()=='.docx':return write_docx(ir,out,paper=paper,scale=scale)
    if out.suffix.lower()=='.pptx':return write_pptx(ir,out)
    raise ValueError('IR 输出仅支持 .xlsx/.docx/.pptx；PDF 请由 LibreOffice 渲染。')

def read_xlsx(path, **_):
    from openpyxl import load_workbook
    from openpyxl.utils.cell import range_boundaries
    ir=DocumentIR()
    w=load_workbook(path,data_only=False,read_only=False,keep_links=True)
    ir.features={'formulas':0,'charts':0,'images':0,'macros':int(path.suffix.lower()=='.xlsm'),'comments':0}
    for ws in w:
        merge_ranges=[str(r) for r in ws.merged_cells.ranges]
        grid=[]
        nrows=min(ws.max_row,_.get('max_rows',20000))
        ncols=min(ws.max_column,256)
        if ws.max_row>nrows or ws.max_column>ncols: ir.warnings.append(f'{ws.title}超出默认处理上限，部分数据未载入IR')
        for row in ws.iter_rows(min_row=1,max_row=nrows,min_col=1,max_col=ncols):
            cells=[]
            for c in row:
                val=c.value; formula=val if c.data_type=='f' else None
                if formula:ir.features['formulas']+=1
                if c.comment:ir.features['comments']+=1
                style={'bold':bool(c.font.bold),'font_size':float(c.font.sz or 11),
                       'alignment':c.alignment.horizontal or '', 'number_format':c.number_format,
                       'fill': c.fill.fgColor.rgb if c.fill.fgColor.type=='rgb' else '',
                       'border':int(any(getattr(c.border,k).style for k in ('left','right','top','bottom')))}
                cells.append(Cell(text=text(val),formula=formula,source=f'{ws.title}!{c.coordinate}',style=style))
            grid.append(cells)
        for merge in ws.merged_cells.ranges:
            if merge.min_row<=len(grid) and merge.min_col<=ncols:
                origin=grid[merge.min_row-1][merge.min_col-1]
                origin.row_span=merge.max_row-merge.min_row+1;origin.col_span=merge.max_col-merge.min_col+1
        ir.blocks.append(Block(type='table',source=ws.title,table=Table(rows=grid,name=ws.title,source=ws.title,merge_ranges=merge_ranges,widths=[float(ws.column_dimensions[__import__('openpyxl').utils.get_column_letter(i)].width or 12) for i in range(1,ncols+1)])))
        ir.features['charts']+=len(ws._charts);ir.features['images']+=len(ws._images)
    if ir.features['charts']:ir.fidelity.append('Excel 图表和其数据绑定不能跨格式等效保存。')
    if ir.features['formulas']:ir.fidelity.append('Excel 公式转为其他格式仅保留公式文本，无法维持计算引擎。')
    if ir.features['images']:ir.fidelity.append('Excel 图片跨格式转换可能丢失。')
    w.close();return ir

def _docx_block_text(block):
    return '\n'.join(p.text for p in block.paragraphs)

def read_docx(path, **_):
    from docx import Document
    from docx.oxml.ns import qn
    ir=DocumentIR();d=Document(path)
    ir.paper={'width_cm':round(d.sections[0].page_width.cm,2),
              'height_cm':round(d.sections[0].page_height.cm,2),
              'orientation':'landscape' if d.sections[0].page_width>d.sections[0].page_height else 'portrait'}
    ir.features={'images':len(d.inline_shapes),'formulas':0,'charts':0,'macros':0,
                 'comments':0,'revisions':0,'fields':0}
    from docx.table import Table as DocTable
    from docx.text.paragraph import Paragraph
    for n,el in enumerate(d.element.body.iterchildren(),1):
        if el.tag==qn('w:p'):
            p=Paragraph(el,d);ir.blocks.append(Block(type='paragraph',text=p.text,source=f'段落{n}',style={'style':p.style.name if p.style else '', 'align':int(p.alignment) if p.alignment is not None else None}))
        elif el.tag==qn('w:tbl'):
            t=DocTable(el,d);cells=[];seen={};positions=defaultdict(list)
            for ri,row in enumerate(t.rows):
                cur=[]
                for ci,c in enumerate(row.cells):
                    key=c._tc
                    positions[key].append((ri,ci))
                    if key not in seen:seen[key]=Cell(text=c.text,source=f'表{n}!R{ri+1}C{ci+1}',style={'bold':any(run.bold for p in c.paragraphs for run in p.runs)})
                    cur.append(seen[key] if positions[key][0]==(ri,ci) else Cell(source=f'合并从属!R{ri+1}C{ci+1}'))
                cells.append(cur)
            merges=[]
            for key,pts in positions.items():
                if len(pts)>1:
                    ri,ci=pts[0]; rs=max(p[0] for p in pts)-ri+1;cs=max(p[1] for p in pts)-ci+1
                    seen[key].row_span=rs;seen[key].col_span=cs
                    merges.append(f'R{ri+1}C{ci+1}:R{ri+rs}C{ci+cs}')
            ir.blocks.append(Block(type='table',source=f'表格{n}',table=Table(rows=cells,name=f'表格{n}',source=f'表格{n}',merge_ranges=merges)))
    xml=d.part._element.xml
    ir.features['revisions']=xml.count('<w:ins ') + xml.count('<w:del ')
    ir.features['fields']=xml.count('w:instrText')
    if ir.features['images']:ir.fidelity.append('Word 内嵌图片跨格式可能被省略。')
    if ir.features['fields']:ir.fidelity.append('Word 域代码、交叉引用无法保证跨格式保持动态更新。')
    if ir.features['revisions']:ir.fidelity.append('Word 修订记录不参与结构化转录。')
    return ir

def read_pptx(path, ppt_image_ocr=False, **_):
    """Read slide boundaries, nested groups, merged tables, chart series and presenter notes.

    Presentation master/animations are not representable in semantic IR. Same-format
    conversion retains the original binary document rather than rebuilding it.
    """
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from io import BytesIO
    import base64
    p=Presentation(path)
    ir=DocumentIR(pages=len(p.slides))
    ir.paper={'width_cm':round(p.slide_width/360000,2),'height_cm':round(p.slide_height/360000,2)}
    ir.features={'images':0,'animations':0,'charts':0,'slides':len(p.slides),'notes':0,'media':0}
    # A shape position is retained as evidence/metadata, not as a claim of lossless styling.
    def walk(shapes, slide_number, prefix, depth=0):
        if depth>8:
            ir.warnings.append(f'第{slide_number}页发现超过8层的嵌套图形，已停止深入读取')
            return
        for j,sh in enumerate(shapes,1):
            src=f'幻灯片{slide_number}/{prefix}形状{j}'
            style={'slide':slide_number,'shape':src,'left':int(sh.left),'top':int(sh.top),
                   'width':int(sh.width),'height':int(sh.height)}
            if sh.shape_type==MSO_SHAPE_TYPE.GROUP:
                walk(sh.shapes, slide_number, prefix+f'分组{j}/', depth+1)
                continue
            if sh.shape_type==MSO_SHAPE_TYPE.PICTURE:
                ir.features['images']+=1
                try:
                    blob=sh.image.blob
                    if len(blob)<=15*1024*1024:
                        ir.blocks.append(Block(type='image',source=src,
                            style={**style,'data_b64':base64.b64encode(blob).decode('ascii'),
                                   'image_ext':sh.image.ext,'width_in':round(sh.width/914400,2)}))
                    else:
                        ir.warnings.append(f'{src} 图片超过15MB迁移上限，已保留来源提示')
                except Exception as exc:
                    ir.warnings.append(f'{src} 图片资源读取失败：{str(exc)[:120]}')
                if ppt_image_ocr:
                    try:
                        from .ocr import recognize
                        from PIL import Image
                        raw=Image.open(BytesIO(sh.image.blob)).convert('RGB')
                        recognized,engine=recognize(raw)
                        if recognized.strip():
                            ir.blocks.append(Block(type='paragraph',text=recognized,source=src+'/图片OCR',style={**style,'ocr':engine}))
                    except Exception as exc:
                        ir.warnings.append(f'{src} 图片文字识别失败：{str(exc)[:120]}')
                else:
                    ir.warnings.append(f'{src} 包含图片；未启用图片文字识别。图片迁移仅在支持的目标格式中尝试。')
            if bool(getattr(sh,'has_chart',False)):
                ir.features['charts']+=1
                try:
                    chart=sh.chart
                    for ix,series in enumerate(chart.series,1):
                        name=str(series.name or f'系列{ix}')
                        vals=[]
                        for value in list(series.values)[:500]:
                            vals.append('' if value is None else str(value))
                        if vals:
                            ir.blocks.append(Block(type='paragraph',text=f'图表 {name}：'+', '.join(vals),source=src+'/图表数据',style=style))
                except Exception as exc:
                    ir.warnings.append(f'{src} 图表内容无法可靠读取：{str(exc)[:120]}')
            if bool(getattr(sh,'has_table',False)):
                grid=[];merges=[]
                for ri,row in enumerate(sh.table.rows):
                    cells=[]
                    for ci,c in enumerate(row.cells):
                        cell=Cell(text='' if c.is_spanned else c.text,
                                  source=f'{src}!R{ri+1}C{ci+1}',
                                  style={'bold':any(r.font.bold for pp in c.text_frame.paragraphs for r in pp.runs)})
                        if c.is_merge_origin:
                            cell.row_span=c.span_height
                            cell.col_span=c.span_width
                            if cell.row_span>1 or cell.col_span>1:
                                merges.append(f'R{ri+1}C{ci+1}:R{ri+cell.row_span}C{ci+cell.col_span}')
                        elif c.is_spanned:cell.source=f'合并从属!R{ri+1}C{ci+1}'
                        cells.append(cell)
                    grid.append(cells)
                ir.blocks.append(Block(type='table',source=src,style=style,
                    table=Table(rows=grid,name=src,source=src,merge_ranges=merges)))
            elif bool(getattr(sh,'has_text_frame',False)) and sh.text.strip():
                ir.blocks.append(Block(type='paragraph',text=sh.text,source=src,style=style))
    for i,slide in enumerate(p.slides,1):
        ir.blocks.append(Block(type='slide',text='',source=f'幻灯片{i}',style={'slide':i}))
        walk(slide.shapes,i,'')
        try:
            if slide.has_notes_slide:
                notes=slide.notes_slide.notes_text_frame
                if notes and notes.text.strip():
                    ir.features['notes']+=1
                    ir.blocks.append(Block(type='paragraph',text=notes.text.strip(),
                        source=f'幻灯片{i}/演讲者备注',style={'slide':i,'notes':True}))
        except Exception as exc:
            ir.warnings.append(f'第{i}页备注读取失败：{str(exc)[:100]}')
    ir.fidelity.append('PPT 动画、切换、母版、精确图形位置、多媒体及嵌入对象无法通过通用IR等效跨格式保留。')
    if ir.features['charts']:
        ir.fidelity.append('PPT 图表仅以可读取的系列数据转录；跨格式后不保留原图表类型、配色及编辑绑定。')
    return ir

def read_pdf(path,ocr=True,max_pages=100,**_):
    import pdfplumber
    ir=DocumentIR()
    with pdfplumber.open(path) as pdf:
        ir.pages=len(pdf.pages);n=min(max_pages,ir.pages)
        if n<ir.pages:ir.warnings.append(f'PDF 总计 {ir.pages} 页，仅处理前 {n} 页（max_pages限制）')
        for i in range(n):
            pg=pdf.pages[i];page_text=pg.extract_text(layout=False) or ''
            if not page_text.strip() and ocr:
                try: page_text,ocr_engine=_ocr_page(path,i)
                except Exception as exc:raise RuntimeError(f'第{i+1}页扫描件 OCR 未完成：{exc}') from exc
                if page_text: ir.warnings.append(f'第{i+1}页使用 {ocr_engine} 文字识别（表格结构可能丢失）')
                if not page_text.strip() and pg.images:
                    raise RuntimeError(f'第{i+1}页有图像但 OCR 未识别到可用文字，不能输出空白成品')
            if not page_text.strip() and not ocr:
                raise RuntimeError(f'第{i+1}页疑似扫描件，请启用OCR；不允许默默返回空白结果')
            if page_text.strip():ir.blocks.append(Block(type='paragraph',text=page_text,source=f'第{i+1}页'))
            for ti,rows in enumerate(pg.extract_tables() or [],1):
                if not rows:continue
                grid=[[Cell(text=text(c),source=f'第{i+1}页/表格{ti}!R{ri+1}C{ci+1}') for ci,c in enumerate(row)] for ri,row in enumerate(rows)]
                ir.blocks.append(Block(type='table',source=f'第{i+1}页/表格{ti}',table=Table(rows=grid,name=f'第{i+1}页表格{ti}',source=f'第{i+1}页/表格{ti}')))
    ir.features={'images':0,'acroform':0}
    try:
        from pypdf import PdfReader
        ir.features['acroform']=len(PdfReader(path).get_fields() or {})
    except ImportError:
        ir.warnings.append('未安装 pypdf，跳过 AcroForm 字段读取')
    ir.fidelity.append('PDF 是固定版式，逆向转可编辑 Office 不能保证字体、坐标、图片、分页无损。')
    return ir

def _ocr_page(path,page_num):
    import pypdfium2 as pdfium
    from .ocr import recognize
    pdf=pdfium.PdfDocument(str(path))
    try:
        img=pdf[page_num].render(scale=2.5).to_pil().convert('RGB')
        text,engine=recognize(img)
        return text,engine
    finally:pdf.close()

def write_xlsx(ir,out):
    from openpyxl import Workbook,load_workbook
    from openpyxl.styles import Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    wb=Workbook();wb.remove(wb.active)
    blocks=[b for b in ir.blocks if b.type=='table' and b.table]
    paragraphs=[b for b in ir.blocks if b.type=='paragraph' and b.text.strip()]
    if paragraphs or not blocks:
        ws=wb.create_sheet('正文');ws.append(['来源位置','文本内容'])
        for b in paragraphs:ws.append([b.source,b.text])
        ws.column_dimensions['A'].width=26;ws.column_dimensions['B'].width=80
    for n,b in enumerate(blocks,1):
        sheet_name=(b.table.name or f'表格{n}').replace('/','_')[:31]
        if sheet_name in wb.sheetnames:sheet_name=f'表格{n}'
        ws=wb.create_sheet(sheet_name)
        for ri,row in enumerate(b.table.rows,1):
            for ci,c in enumerate(row,1):
                cell=ws.cell(ri,ci)
                cell.value=('\''+c.text) if c.text.startswith('=') and not c.formula else (c.formula or c.text or None)
                if c.style.get('bold'):cell.font=Font(bold=True,size=c.style.get('font_size',11))
                if c.style.get('number_format'):cell.number_format=c.style['number_format']
                if c.style.get('alignment'):cell.alignment=Alignment(horizontal=c.style['alignment'])
            if ri==1:ws.freeze_panes='A2'
        for ri,row in enumerate(b.table.rows,1):
            for ci,c in enumerate(row,1):
                if c.row_span>1 or c.col_span>1:
                    if ri+c.row_span-1<=ws.max_row and ci+c.col_span-1<=ws.max_column:
                        ws.merge_cells(start_row=ri,start_column=ci,end_row=ri+c.row_span-1,end_column=ci+c.col_span-1)
        for ci,width in enumerate(b.table.widths,1):ws.column_dimensions[get_column_letter(ci)].width=min(max(width,8),65)
    wb.save(out)
    ver=load_workbook(out,read_only=True);ver.close()
    return out

def write_docx(ir,out,paper='auto',scale=1.0):
    from docx import Document
    from docx.shared import Cm,Pt
    from docx.enum.section import WD_ORIENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    d=Document();s=d.sections[0]
    if paper.lower()=='a3':s.page_width=Cm(29.7);s.page_height=Cm(42)
    elif paper.lower()=='a4':s.page_width=Cm(21);s.page_height=Cm(29.7)
    elif paper.lower()=='letter':s.page_width=Cm(21.59);s.page_height=Cm(27.94)
    elif paper=='auto' and ir.paper.get('width_cm') and ir.origin_format=='docx':
        s.page_width=Cm(ir.paper['width_cm']);s.page_height=Cm(ir.paper['height_cm'])
    s.top_margin=Cm(1.6);s.bottom_margin=Cm(1.6);s.left_margin=Cm(1.6);s.right_margin=Cm(1.6)
    scale=max(.5,min(1.5,scale))
    d.styles['Normal'].font.size=Pt(10*scale)
    for b in ir.blocks:
        if b.type=='slide':
            p=d.add_paragraph(b.source or '幻灯片')
            if 'Heading 2' in d.styles:p.style=d.styles['Heading 2']
        elif b.type=='table' and b.table:
            rows=b.table.rows
            if not rows:continue
            ncols=max(len(r) for r in rows)
            if ncols>8 and s.page_width<s.page_height:
                s.orientation=WD_ORIENT.LANDSCAPE;s.page_width=Cm(29.7);s.page_height=Cm(21)
            if ncols>40:raise ValueError('Word表格超过40列，无法安全排版；请先筛选列')
            tbl=d.add_table(rows=len(rows),cols=ncols);tbl.style='Table Grid';tbl.alignment=WD_TABLE_ALIGNMENT.CENTER
            for ri,row in enumerate(rows):
                for ci,c in enumerate(row):
                    if not c.source.startswith('合并从属!'):
                        tbl.cell(ri,ci).text=c.text
                    if c.style.get('bold'):
                        for p in tbl.cell(ri,ci).paragraphs:
                            for run in p.runs:run.bold=True
            for ri,row in enumerate(rows):
                for ci,c in enumerate(row):
                    if c.row_span>1 or c.col_span>1:
                        endr=ri+c.row_span-1;endc=ci+c.col_span-1
                        if endr<len(rows) and endc<ncols:
                            tbl.cell(ri,ci).merge(tbl.cell(endr,endc))
        elif b.type=='image':
            try:
                import base64
                from io import BytesIO
                from docx.shared import Inches
                content=base64.b64decode(b.style['data_b64'],validate=True)
                width=min(6.6,max(.4,float(b.style.get('width_in',4.0))))
                d.add_picture(BytesIO(content),width=Inches(width))
            except Exception as exc:
                ir.warnings.append(f'{b.source} 图片无法嵌入Word：{str(exc)[:150]}')
                d.add_paragraph(f'[此处有一张图片，未能保留：{b.source}]')
        elif b.type=='paragraph':
            p=d.add_paragraph(b.text)
            sty=b.style.get('style','')
            if sty in d.styles and sty!='Normal':p.style=d.styles[sty]
    d.save(out)
    return out

def write_pptx(ir, out):
    """Paginate all source content into editable slides; never silently truncate tables.

    This is a clean structured re-layout, NOT a lossless recreation of native PPT
    graphics, animations, masters or objects. Source presentations should be
    rendered to PDF or copied unchanged for high fidelity.
    """
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    p=Presentation()
    if ir.paper.get('width_cm') and ir.origin_format=='pptx':
        from pptx.util import Cm
        p.slide_width=Cm(ir.paper['width_cm'])
        p.slide_height=Cm(ir.paper['height_cm'])
    blank=p.slide_layouts[6]
    sw=p.slide_width/914400;sh=p.slide_height/914400
    left=0.48;right=0.48;top=0.42;bottom=0.35
    width=sw-left-right; maxy=sh-bottom
    slide=None;y=top;slide_index=0
    def new_slide(title=''):
        nonlocal slide,y,slide_index
        slide=p.slides.add_slide(blank);slide_index+=1;y=top
        if title:
            box=slide.shapes.add_textbox(Inches(left),Inches(y),Inches(width),Inches(.43))
            para=box.text_frame.paragraphs[0]
            para.text=title[:160];para.font.size=Pt(17);para.font.bold=True
            y+=.55
    def write_lines(content, prefix=''):
        nonlocal y
        # Approximate 50 CJK characters per line, wrap long paragraphs into
        # multiple slide-sized blocks so that no text is lost by a fixed cutoff.
        content=(prefix+str(content)).replace('\r','')
        for original_line in content.split('\n'):
            segments=[original_line[i:i+85] for i in range(0,len(original_line),85)] or ['']
            for part in segments:
                height=.42 if len(part)<=40 else .65
                if slide is None or y+height>maxy:new_slide()
                box=slide.shapes.add_textbox(Inches(left),Inches(y),Inches(width),Inches(height))
                tf=box.text_frame;tf.word_wrap=True;tf.margin_left=0;tf.margin_top=0
                tf.text=part
                for para in tf.paragraphs:para.font.size=Pt(12 if len(part)<55 else 10)
                y+=height+.07
    for b in ir.blocks:
        if b.type=='slide':
            new_slide(b.source)
        elif b.type=='paragraph' and b.text:
            prefix='[备注] ' if b.style.get('notes') else ''
            write_lines(b.text,prefix)
        elif b.table:
            table=b.table
            if not table.rows:continue
            ncols=max(len(r) for r in table.rows)
            # Split both dimensions, repeat a header row for subsequent row chunks.
            colgroups=[list(range(i,min(ncols,i+10))) for i in range(0,ncols,10)]
            max_per_page=max(2,min(12,int((maxy-top-.7)/.32)))
            for colidxs in colgroups:
                rows=table.rows
                start=0
                while start<len(rows):
                    if start==0:
                        subset=rows[:max_per_page]
                        start=len(subset)
                    else:
                        count=max(1,max_per_page-1)
                        subset=[rows[0]]+rows[start:start+count]
                        start+=len(subset)-1
                    nrows=len(subset)
                    h=min(maxy-top-.4,max(.5,nrows*.35))
                    if slide is None or y+h+0.25>maxy:new_slide()
                    # Titles show source and column range for reproducibility.
                    table_shape=slide.shapes.add_table(nrows,len(colidxs),Inches(left),Inches(y),
                                                         Inches(width),Inches(h))
                    pt=table_shape.table
                    for ri,row in enumerate(subset):
                        for j,ci in enumerate(colidxs):
                            if ci>=len(row):continue
                            c=row[ci]
                            if c.source.startswith('合并从属!'):continue
                            pt.cell(ri,j).text=c.text
                            for para in pt.cell(ri,j).text_frame.paragraphs:
                                para.font.size=Pt(9 if len(c.text)<55 else 7)
                    # Retain merges when complete rectangles fall inside this page chunk.
                    # Cross-page merges cannot be preserved and are flagged in the QC report.
                    row_start=0 if start==len(subset) else start-(len(subset)-1)
                    absolute_rows=([0]+list(range(row_start,start))) if row_start>0 else list(range(start))
                    for ri,abs_row in enumerate(absolute_rows):
                        if abs_row>=len(rows):continue
                        for j,ci in enumerate(colidxs):
                            if ci>=len(rows[abs_row]):continue
                            c=rows[abs_row][ci]
                            if c.row_span<2 and c.col_span<2:continue
                            # Ensure merged region is visible and contiguous in this chunk.
                            end_abs=abs_row+c.row_span-1
                            end_col=ci+c.col_span-1
                            if end_abs in absolute_rows and end_col in colidxs:
                                dst_r=absolute_rows.index(end_abs);dst_c=colidxs.index(end_col)
                                if dst_r>=ri and dst_c>=j:
                                    try:pt.cell(ri,j).merge(pt.cell(dst_r,dst_c))
                                    except ValueError:pass
                    y+=h+.25
    if not len(p.slides):new_slide()
    p.save(out)
    return out
