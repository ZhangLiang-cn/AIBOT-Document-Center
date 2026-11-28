"""Synthetic-only end-to-end tests, no user documents or real uploaded filenames."""
from pathlib import Path
import sys, json, subprocess, os
from pptx import Presentation
from pptx.util import Inches
from docx import Document
from openpyxl import Workbook,load_workbook
import pytest

ROOT=Path(__file__).resolve().parents[1]/'aibotdocflow'
SCRIPTS=ROOT/'scripts'

def cmd(*args):
    p=subprocess.run([sys.executable,str(SCRIPTS/'run.py'),*map(str,args)],cwd=ROOT,
                     capture_output=True,text=True,timeout=120)
    try:d=json.loads(p.stdout)
    except Exception:raise AssertionError(f'invalid JSON {p.returncode}: {p.stdout} {p.stderr}')
    assert p.returncode==0, d
    return d

def make_pptx(path):
    p=Presentation();sl=p.slides.add_slide(p.slide_layouts[6]);box=sl.shapes.add_textbox(Inches(.7),Inches(.5),Inches(6),Inches(.6));box.text='第一页标题'
    t=sl.shapes.add_table(3,3,Inches(.5),Inches(1.2),Inches(8),Inches(2.5)).table
    t.cell(0,0).text='项目名称';t.cell(0,1).text='金额';t.cell(0,2).text='说明'
    t.cell(1,0).text='示例项目';t.cell(1,1).text='1234';t.cell(1,2).text='示例说明'
    t.cell(2,0).text='合并字段';t.cell(2,1).text='合并内容';t.cell(2,1).merge(t.cell(2,2))
    sl2=p.slides.add_slide(p.slide_layouts[6]);sl2.shapes.add_textbox(Inches(.5),Inches(.5),Inches(6),Inches(1)).text='第二页的关键文字 ABC123'
    sl2.notes_slide.notes_text_frame.text='内部备注示例'
    p.save(path)

def test_pptx_decode_merge_notes(tmp_path):
    from pathlib import Path
    sys.path.insert(0,str(SCRIPTS))
    from documentflow_engine.codecs import decode
    f=tmp_path/'虚构PPT.pptx';make_pptx(f)
    ir=decode(f)
    assert ir.features['slides']==2
    assert ir.features['notes']>=1
    assert '第二页的关键文字 ABC123' in ir.plain_text()
    assert any(b.table and b.table.merge_ranges for b in ir.blocks)

def test_pptx_to_word_excel_pdf(tmp_path):
    f=tmp_path/'来源文件A.pptx';make_pptx(f)
    for ext in ('docx','xlsx','pdf'):
        dst=tmp_path/f'成品_{ext}.{ext}'
        res=cmd('convert','--source',f,'--to',ext,'--out',dst)
        assert dst.is_file() and dst.stat().st_size>0
        assert Path(res['report']).is_file() and Path(res['preview']).is_file()
        if ext=='docx':
            body='\n'.join(p.text for p in Document(dst).paragraphs)
            assert '第一页标题' in body and '第二页的关键文字 ABC123' in body
        if ext=='xlsx':
            w=load_workbook(dst,read_only=True)
            text=' '.join(str(c.value) for sh in w for row in sh for c in row)
            assert '第二页的关键文字 ABC123' in text
            w.close()

def test_excel_to_pptx_without_truncation(tmp_path):
    w=Workbook();ws=w.active;ws.append(['标题','数字'])
    for i in range(1,52):ws.append([f'测试记录{i:02d}',f'记录值{i:02d}'])
    f=tmp_path/'来源文件A.xlsx';w.save(f)
    dst=tmp_path/'结果.pptx';res=cmd('convert','--source',f,'--out',dst,'--to','pptx')
    p=Presentation(dst)
    assert len(p.slides)>=4
    words=' '.join(sh.text for sl in p.slides for sh in sl.shapes if sh.has_text_frame)
    cells=' '.join(c.text for sl in p.slides for sh in sl.shapes if sh.has_table for row in sh.table.rows for c in row.cells)
    assert '测试记录01' in words+cells and '测试记录51' in words+cells
    assert Path(res['preview']).is_file()

def test_pptx_template_plan_and_apply(tmp_path):
    src=tmp_path/'来源文件B.docx'
    d=Document();d.add_paragraph('员工姓名：测试人员甲');d.add_paragraph('所属部门：演示研发部');d.save(src)
    p=Presentation();sl=p.slides.add_slide(p.slide_layouts[6])
    box=sl.shapes.add_textbox(Inches(.3),Inches(.3),Inches(4),Inches(.6));box.text='员工姓名：{{员工姓名}}'
    t=sl.shapes.add_table(2,2,Inches(.3),Inches(1),Inches(7),Inches(1.1)).table
    t.cell(0,0).text='所属部门';t.cell(0,1).text=''
    template=tmp_path/'目标模板.pptx';p.save(template)
    profile=tmp_path/'匹配.yaml';pr=cmd('plan','--sources',src,'--template',template,'--out',profile)
    assert pr['fillable_targets']>=2
    import yaml
    val=yaml.safe_load(profile.read_text('utf-8'))
    assert any(m['type']=='ppt_placeholder' for m in val['mappings'])
    assert any(m['type']=='ppt_table_blank' for m in val['mappings'])
    for m in val['mappings']:
        if m['status']!='ready' and m['source_field']:
            m['approved']=True
    profile.write_text(yaml.safe_dump(val,allow_unicode=True,sort_keys=False),encoding='utf-8')
    dst=tmp_path/'填报.pptx'
    out=cmd('apply','--sources',src,'--template',template,'--profile',profile,'--out',dst,'--confirmed')
    ppt=Presentation(dst)
    assert '测试人员甲' in ppt.slides[0].shapes[0].text
    assert '演示研发部' in ppt.slides[0].shapes[1].table.cell(0,1).text
    assert out['filled']==2

def test_doctor_and_no_overwrite(tmp_path):
    res=cmd('doctor');assert res['version']=='2.1.1'
    assert res['can_read_pptx'] and res['can_create_pptx']
    p=tmp_path/'原始.pptx';make_pptx(p)
    proc=subprocess.run([sys.executable,str(SCRIPTS/'run.py'),'convert','--source',str(p),'--out',str(p)],cwd=ROOT,capture_output=True,text=True,timeout=30)
    assert proc.returncode!=0 and '禁止覆盖' in proc.stdout or '已存在' in proc.stdout

def test_docx_pdf_to_pptx(tmp_path):
    d=Document();d.add_heading('演示说明',0)
    d.add_paragraph('内容片段A：'+('文字数据示例。'*75))
    d.add_paragraph('结束标识 ZXCV001')
    src=tmp_path/'来源文件A.docx';d.save(src)
    ppt=tmp_path/'Word生成.pptx'
    cmd('convert','--source',src,'--to','pptx','--out',ppt)
    def all_text(path):
        p=Presentation(path)
        return '\n'.join(sh.text for slide in p.slides for sh in slide.shapes if sh.has_text_frame)
    assert '结束标识 ZXCV001' in all_text(ppt)
    assert all_text(ppt).count('文字数据示例')>=70
    pdf=tmp_path/'PDF原件.pdf'
    cmd('convert','--source',src,'--to','pdf','--out',pdf)
    dst=tmp_path/'PDF生成.pptx'
    cmd('convert','--source',pdf,'--to','pptx','--out',dst)
    assert '结束标识 ZXCV001' in all_text(dst)


def test_pptx_batch_from_excel(tmp_path):
    w=Workbook();ws=w.active
    ws.append(['员工姓名','所属部门']);ws.append(['测试人员甲','研发演示部']);ws.append(['测试人员乙','行政演示部'])
    source=tmp_path/'来源文件A.xlsx';w.save(source)
    p=Presentation();sl=p.slides.add_slide(p.slide_layouts[6]);sl.shapes.add_textbox(Inches(.2),Inches(.2),Inches(6),Inches(.5)).text='员工姓名：{{员工姓名}}'
    sl.shapes.add_textbox(Inches(.2),Inches(1),Inches(6),Inches(.5)).text='所属部门：{{所属部门}}'
    template=tmp_path/'目标模板.pptx';p.save(template)
    profile=tmp_path/'方案.yaml'
    cmd('plan','--sources',source,'--template',template,'--out',profile)
    import yaml
    data=yaml.safe_load(profile.read_text('utf-8'))
    for m in data['mappings']:
        if m['source_field']:m['approved']=True
    profile.write_text(yaml.safe_dump(data,allow_unicode=True,sort_keys=False),encoding='utf-8')
    out=tmp_path/'批量';result=cmd('batch','--source',source,'--template',template,'--profile',profile,'--outdir',out,'--confirmed')
    assert result['success']==2
    a=Presentation(out/'第0001份.pptx');b=Presentation(out/'第0002份.pptx')
    assert '测试人员甲' in a.slides[0].shapes[0].text
    assert '测试人员乙' in b.slides[0].shapes[0].text


def test_pptx_same_format_preserves_all_binary_parts(tmp_path):
    import hashlib
    src=tmp_path/'来源文件A.pptx';make_pptx(src)
    dst=tmp_path/'副本.pptx'
    ret=cmd('convert','--source',src,'--to','pptx','--out',dst)
    assert hashlib.sha256(src.read_bytes()).digest()==hashlib.sha256(dst.read_bytes()).digest()
    assert ret['status']=='passed'

def test_ppt_image_embedded_in_word(tmp_path):
    from PIL import Image,ImageDraw
    img=tmp_path/'虚构插图.png'
    canvas=Image.new('RGB',(350,200),'white')
    ImageDraw.Draw(canvas).rectangle((25,35,280,160),fill='#76c9ee')
    canvas.save(img)
    src=tmp_path/'来源文件A.pptx'
    pp=Presentation();slide=pp.slides.add_slide(pp.slide_layouts[6])
    slide.shapes.add_textbox(Inches(.2),Inches(.2),Inches(6),Inches(.5)).text='配图说明'
    slide.shapes.add_picture(str(img),Inches(.3),Inches(1.0),width=Inches(3))
    pp.save(src)
    dst=tmp_path/'含插图.docx'
    result=cmd('convert','--source',src,'--to','docx','--out',dst)
    assert len(Document(dst).inline_shapes)==1
    assert result['text_coverage']==1.0
