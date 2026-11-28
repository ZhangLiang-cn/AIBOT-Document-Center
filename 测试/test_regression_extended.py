import json,sys,subprocess
from pathlib import Path
import pytest
from openpyxl import Workbook,load_workbook
from docx import Document
from pptx import Presentation
ROOT=Path(__file__).resolve().parents[1]/'aibotdocflow'
sys.path.insert(0,str(ROOT/'scripts'))
from documentflow_engine.codecs import decode,encode
from documentflow_engine.template import make_profile,upgrade_profile,extract_fields,inspect,save_profile,compare_template
from documentflow_engine.ir import DocumentIR, Block
from documentflow_engine.verify import char_coverage
from documentflow_engine.office import convert as lo_convert,command as lo_command
CLI=str(ROOT/'scripts'/'run.py')

def invoke(*args):
    r=subprocess.run([sys.executable,CLI,*map(str,args)],capture_output=True,text=True)
    return r.returncode,json.loads(r.stdout)

def test_pptx_to_docx(tmp_path):
    p=Presentation();s=p.slides.add_slide(p.slide_layouts[5]);s.shapes.title.text='每周例会';tb=s.shapes.add_table(2,2,0,1000000,5000000,2000000).table;tb.cell(0,0).text='部门';tb.cell(0,1).text='负责人';tb.cell(1,0).text='行政';tb.cell(1,1).text='员工甲';f=tmp_path/'来源文件A.pptx';p.save(f)
    ir=decode(f);out=tmp_path/'目标.docx';encode(ir,out)
    assert ir.stats()['tables']==1 and '每周例会' in decode(out).plain_text()

def test_legacy_xls_conversion(tmp_path):
    if not lo_command():pytest.skip('LibreOffice unavailable')
    w=Workbook();w.active['A1']='测试记录';src=tmp_path/'来源文件A.xlsx';w.save(src)
    older=lo_convert(src,'xls',tmp_path/'旧版');ret,res=invoke('convert','--source',older,'--to','xlsx','--out',tmp_path/'新版.xlsx')
    assert ret==0 and res['ok'] and load_workbook(tmp_path/'新版.xlsx').active['A1'].value=='测试记录'

def test_explicit_profile_upgrade(tmp_path):
    doc=Document();doc.add_paragraph('项目名称：示例项目');src=tmp_path/'来源文件A.docx';doc.save(src)
    wb=Workbook();ws=wb.active;ws.title='表单';ws['A1']='项目名称';old=tmp_path/'目标模板.xlsx';wb.save(old)
    profile=make_profile(decode(src),old)
    ws['A2']='金额';wb.save(old)
    new,diff=upgrade_profile(profile,old)
    assert '表单!B2' in diff['added'] and '表单!B1' in diff['retained']
    assert [x for x in new['mappings'] if x['target']=='表单!B2'][0]['status']=='review'

def test_profile_extra_prose_not_fillable(tmp_path):
    w=Workbook();w.active['A1']='项目名称';w.active['B1']='';w.active['D8']='说明：请认真核对';f=tmp_path/'目标模板.xlsx';w.save(f)
    assert {t['target'] for t in inspect(f)}=={'Sheet!B1'}

def test_key_value_vs_dataset(tmp_path):
    w=Workbook();s=w.active;s.append(['项目名称','合同金额','部门']);s.append(['甲','10','行政']);s.append(['乙','20','技术']);f=tmp_path/'来源文件A.xlsx';w.save(f)
    fields=extract_fields(decode(f))
    assert {x['value'] for x in fields['项目名称']}=={'甲','乙'}
    assert '合同金额' in fields and {x['value'] for x in fields['合同金额']}=={'10','20'}

def test_same_format_never_rebuilds(tmp_path):
    d=Document();d.add_paragraph('测试内容');f=tmp_path/'来源文件A.docx';d.save(f)
    out=tmp_path/'备份文件.docx';ret,res=invoke('convert','--source',f,'--to','docx','--out',out)
    assert ret==0 and f.read_bytes()==out.read_bytes()

def test_convert_invalid_format_guard(tmp_path):
    p=tmp_path/'来源文件A.xyz';p.write_text('x')
    code,r=invoke('convert','--source',p,'--to','docx','--out',tmp_path/'out.docx')
    assert code>0 and r['ok'] is False

def test_docx_bookmark_detected(tmp_path):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    d=Document();p=d.add_paragraph('填写区域');b=OxmlElement('w:bookmarkStart');b.set(qn('w:id'),'9');b.set(qn('w:name'),'表单字段');p._p.append(b);f=tmp_path/'目标模板.docx';d.save(f)
    found=inspect(f);assert any(x['type']=='bookmark_review' for x in found)

def test_text_coverage_is_not_exact_semantic_equivalence():
    assert char_coverage('ABCD','DCBA')==1

def test_missing_ocr_guard(tmp_path):
    from reportlab.pdfgen import canvas
    from PIL import Image
    png=tmp_path/'图片.png';Image.new('RGB',(200,200),'white').save(png)
    p=tmp_path/'扫描文件.pdf';c=canvas.Canvas(str(p));c.drawImage(str(png),20,20,120,120);c.save()
    code,r=invoke('convert','--source',p,'--to','docx','--out',tmp_path/'识别结果.docx')
    assert code>0 and 'OCR' in r['error']

def test_report_metrics_detect_structural_loss():
    from documentflow_engine.verify import structural_metrics
    a=DocumentIR(blocks=[Block(type='table')]);b=DocumentIR()
    assert structural_metrics(a,b)['consistency'] is None
