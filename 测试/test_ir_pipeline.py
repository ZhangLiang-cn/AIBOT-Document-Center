import sys, json, subprocess
from pathlib import Path
import pytest,yaml
from openpyxl import Workbook,load_workbook
from docx import Document
from PIL import Image
ROOT=Path(__file__).resolve().parents[1]/'aibotdocflow'
sys.path.insert(0,str(ROOT/'scripts'))
from documentflow_engine.codecs import decode,encode
from documentflow_engine.template import (inspect,make_profile,save_profile,load_profile,compare_template,apply_template,extract_fields)
from documentflow_engine.office import convert as lo_convert,command as lo_command,normalized_source
from documentflow_engine.ir import DocumentIR,Block,Table,Cell
from documentflow_engine.verify import char_coverage
CLI=str(ROOT/'scripts'/'run.py')

def run(*args):
    p=subprocess.run([sys.executable,CLI,*map(str,args)],capture_output=True,text=True)
    try:result=json.loads(p.stdout)
    except:pytest.fail(str(p.stderr)+'\n'+p.stdout)
    return p.returncode,result

@pytest.fixture
def samples(tmp_path):
    src=tmp_path/'来源文件A.xlsx';w=Workbook();s=w.active;s.title='源表';s['A1']='项目名称';s['B1']='示例工程';s['A2']='合同金额';s['B2']='9000';s['A3']='备注';s['B3']='正常';s.merge_cells('A4:C4');s['A4']='合并标题';s['A5']='计算';s['B5']='=2+3';w.save(src)
    dw=Document();dw.add_paragraph('项目名称：示例工程');dw.add_paragraph('合同金额：9000');dw.add_paragraph('备注：正常');tbl=dw.add_table(rows=2,cols=2);tbl.cell(0,0).text='标签';tbl.cell(0,1).text='内容';tbl.cell(1,0).text='姓名';tbl.cell(1,1).text='测试员';doc=tmp_path/'来源文件B.docx';dw.save(doc)
    tem=tmp_path/'目标模板.xlsx';w=Workbook();s=w.active;s.title='表单';s['A1']='项目名称';s['A2']='合同金额';s['A3']='备注';s['B1'].number_format='@';s['B2'].number_format='@';w.save(tem)
    wt=tmp_path/'目标模板.docx';d=Document();d.add_paragraph('项目名称：______');d.add_paragraph('金额：{{合同金额}}，再次金额：{{合同金额}}');t=d.add_table(rows=1,cols=2);t.cell(0,0).text='备注';d.save(wt)
    return src,doc,tem,wt

def test_ir_xlsx_preserves_merge(samples):
    ir=decode(samples[0]);assert ir.stats()['merges']==1;assert ir.stats()['formulas']==1

def test_ir_roundtrip_merge(samples,tmp_path):
    ir=decode(samples[0]);out=tmp_path/'结果.docx';encode(ir,out);j=decode(out)
    assert j.stats()['merges']==1
    assert j.stats()['rows']==ir.stats()['rows'];assert char_coverage(ir.plain_text(),j.plain_text())==1

def test_ir_word_to_excel_contains_text(samples,tmp_path):
    ir=decode(samples[1]);out=tmp_path/'结果.xlsx';encode(ir,out)
    w=load_workbook(out);assert '正文' in w.sheetnames and '项目名称：示例工程' in w['正文']['B2'].value
    assert char_coverage(ir.plain_text(),decode(out).plain_text())==1

def test_ir_json_rehydrates(samples):
    ir=decode(samples[0]);assert DocumentIR.from_dict(ir.to_dict()).stats()==ir.stats()

def test_xlsx_template_no_spurious_below(samples):
    targets=inspect(samples[2]); assert set(t['target'] for t in targets)=={'表单!B1','表单!B2','表单!B3'}

def test_word_template_detects_blank_and_placeholder(samples):
    items=inspect(samples[3]);assert any(x['type']=='paragraph_blank' for x in items)
    assert sum(x['type']=='placeholder' for x in items)==1
    assert any(x['type']=='table_blank' for x in items)

def test_profile_yaml_and_original_template_preserved(samples,tmp_path):
    ir=decode(samples[1]);profile=make_profile(ir,samples[2]);p=tmp_path/'映射.yaml';save_profile(profile,p)
    assert '项目名称' in p.read_text(encoding='utf-8')
    prof=load_profile(p)
    orig=samples[2].read_bytes();out=tmp_path/'填写结果.xlsx'
    changes,_=apply_template(prof,ir,samples[2],out)
    assert len(changes)==3 and samples[2].read_bytes()==orig
    w=load_workbook(out);assert w['表单']['B1'].value=='示例工程';assert w['表单']['B1'].number_format=='@'

def test_word_template_write_all_occurrences(samples,tmp_path):
    ir=decode(samples[1]);prof=make_profile(ir,samples[3]);assert all(x['status']=='ready' for x in prof['mappings'] if x['source_field'])
    out=tmp_path/'填写Word.docx';changes,_=apply_template(prof,ir,samples[3],out)
    doc=Document(out);joined='\n'.join(p.text for p in doc.paragraphs)
    assert joined.count('9000')==2 and '示例工程' in joined
    assert doc.tables[0].cell(0,1).text=='正常'

def test_changed_source_refused(samples,tmp_path):
    p=tmp_path/'字段.yaml';run('plan','--sources',samples[1],'--template',samples[2],'--out',p)
    d=Document(samples[1]);d.add_paragraph('新内容');d.save(samples[1]);out=tmp_path/'拒绝.xlsx'
    ret,res=run('apply','--sources',samples[1],'--template',samples[2],'--profile',p,'--out',out,'--confirmed')
    assert ret and not res['ok'] and not out.exists()

def test_template_same_schema_modified_still_usable(samples,tmp_path):
    ir=decode(samples[1]);p=make_profile(ir,samples[2]);w=load_workbook(samples[2]);w.active['D10']='说明：已升级';w.save(samples[2])
    d=compare_template(p,samples[2]);assert d['sha256_changed'] and d['unchanged']
    out=tmp_path/'改版.xlsx';apply_template(p,ir,samples[2],out)
    assert out.exists()

def test_template_schema_change_flagged(samples,tmp_path):
    ir=decode(samples[1]);p=make_profile(ir,samples[2]);w=load_workbook(samples[2]);w.active['A1']='不同字段';w.save(samples[2]);d=compare_template(p,samples[2]);assert not d['unchanged']

def test_missing_preserved_empty(samples,tmp_path):
    ir=decode(samples[1]);profile=make_profile(ir,samples[2]);profile['mappings'][1]['source_field']='';profile['mappings'][1]['status']='missing'
    out=tmp_path/'遗漏.xlsx';changes,_=apply_template(profile,ir,samples[2],out)
    w=load_workbook(out);assert w['表单']['B2'].value is None

def test_low_confidence_requires_approval(samples,tmp_path):
    ir=decode(samples[1]);profile=make_profile(ir,samples[2]);profile['mappings'][0]['status']='review';profile['mappings'][0]['approved']=False
    with pytest.raises(ValueError,match='批准'):apply_template(profile,ir,samples[2],tmp_path/'拒绝.xlsx')

def test_cli_convert_report_png(samples,tmp_path):
    if not lo_command():pytest.skip('No LibreOffice')
    o=tmp_path/'成品.docx';ret,result=run('convert','--source',samples[0],'--to','docx','--out',o)
    assert ret==0 and result['ok'] and o.exists()
    report=Path(result['report']);assert report.exists();json.loads(report.read_text())
    png=Path(result['preview']);assert png.exists();im=Image.open(png);assert im.width>100
    ret2,r2=run('convert','--source',samples[0],'--to','docx','--out',o)
    assert ret2 and not r2['ok']

def test_pdf_roundtrip_preview(samples,tmp_path):
    if not lo_command():pytest.skip('No LibreOffice')
    out=tmp_path/'成品.pdf';ret,res=run('convert','--source',samples[1],'--to','pdf','--out',out)
    assert ret==0 and res['ok'] and Path(res['preview']).exists()
    assert decode(out).stats()['characters']>5

def test_legacy_doc_via_lo(samples,tmp_path):
    if not lo_command():pytest.skip('No LibreOffice')
    doc=lo_convert(samples[1],'doc',tmp_path/'legacy')
    output=tmp_path/'新版.docx';ret,res=run('convert','--source',doc,'--to','docx','--out',output)
    assert ret==0 and res['ok'] and output.exists()

def test_batch_xlsx_to_word(samples,tmp_path):
    src=tmp_path/'批量来源.xlsx';w=Workbook();s=w.active;s.append(['项目名称','合同金额','备注']);s.append(['案例一','10','甲']);s.append(['案例二','20','乙']);w.save(src)
    profile=make_profile(decode(src),samples[3]);p=tmp_path/'批量映射.yaml';save_profile(profile,p)
    outdir=tmp_path/'批量输出';ret,res=run('batch','--source',src,'--template',samples[3],'--profile',p,'--outdir',outdir,'--confirmed')
    assert ret==0 and res['success']==2
    assert '案例一' in '\n'.join(x.text for x in Document(outdir/'第0001份.docx').paragraphs)

def test_fail_scanned_pdf_without_ocr(tmp_path):
    from reportlab.pdfgen import canvas
    from PIL import Image,ImageDraw
    image=tmp_path/'扫描.png';im=Image.new('RGB',(500,200),'white');ImageDraw.Draw(im).text((20,40),'sample scan',fill='black');im.save(image)
    pdf=tmp_path/'扫描件.pdf';p=canvas.Canvas(str(pdf));p.drawImage(str(image),20,450,400,150);p.save()
    from documentflow_engine.ocr import capabilities
    ret,res=run('convert','--source',pdf,'--to','xlsx','--out',tmp_path/'识别.xlsx')
    if capabilities()['available']:
        assert ret==0 and res['ok'] and (tmp_path/'识别.xlsx').exists()
    else:
        assert ret!=0 and not res['ok'] and 'OCR' in res['error']

def test_ir_no_overwrite_original(samples,tmp_path):
    ret,res=run('convert','--source',samples[0],'--to','xlsx','--out',samples[0])
    assert ret!=0 and not res['ok']

def test_doctor_reports_capabilities():
    ret,res=run('doctor');assert ret==0 and 'can_ocr' in res and 'libreoffice' in res
