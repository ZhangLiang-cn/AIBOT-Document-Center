"""Unified CLI for WorkBuddy. JSON stdout; no guessing, no overwrites."""
from __future__ import annotations
from pathlib import Path
import argparse, tempfile, json, shutil, importlib.util, sys, os
from .ir import DocumentIR,sha256
from . import __version__
from .codecs import decode,encode
from .office import normalized_source,convert as lo_convert,command as lo_command
from .verify import verify


def output_json(v):print(json.dumps(v,ensure_ascii=False,indent=2))

def ocr_test():
    """Run an actual local Chinese OCR inference on a synthetic, non-sensitive image."""
    from .ocr import capabilities,recognize
    info=capabilities()
    if not info['available']:
        return {'ok':False,'status':'unavailable','message':'缺少可用的中文 OCR 环境', 'diagnosis':info}
    try:
        from PIL import Image,ImageDraw,ImageFont
        candidates=[r'C:\Windows\Fonts\msyh.ttc',r'C:\Windows\Fonts\simsun.ttc',
                    '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',
                    '/usr/share/fonts/truetype/wqy/wqy-microhei.ttc']
        path=next((p for p in candidates if Path(p).exists()),None)
        if not path:return {'ok':False,'status':'unverified','message':'未找到本机支持中文的字体，无法构建中文 OCR 自测图片。', 'diagnosis':info}
        img=Image.new('RGB',(1400,320),'white')
        ImageDraw.Draw(img).text((90,80),'示例编号 123456',font=ImageFont.truetype(path,76),fill='black')
        recognized,engine=recognize(img)
        matched='123456' in recognized.replace(' ','')
        return {'ok':matched,'status':'passed' if matched else 'review_required','engine':engine,
                'recognized_text':recognized[:300],
                'message':'本次仅为合成图片 OCR 自测，不能代替复杂扫描件真实验收。'}
    except Exception as exc:
        return {'ok':False,'status':'failed','message':'OCR 自测失败：'+str(exc)[:400]}

def doctor():
    mods=['openpyxl','docx','pdfplumber','pypdfium2','yaml','PIL','pptx','rapidocr','onnxruntime','pypdf']
    found={m:importlib.util.find_spec(m) is not None for m in mods}
    lo=lo_command()
    from .ocr import capabilities
    ocr=capabilities()
    return {'version':__version__,'libreoffice':{'installed':bool(lo),'path':lo,'required':True},
           'python':sys.version.split()[0],'modules':found,
           'can_read_pptx':found['pptx'],'can_create_pptx':found['pptx'], 'can_convert_office':bool(lo and all(found.get(x) for x in ('openpyxl','docx','pptx','pdfplumber','pypdfium2'))),
           'can_ocr':ocr['available'],
           'ocr_engines':ocr,
           'missing_install_commands':
              ['pip install -r requirements.txt'] if not all(found[m] for m in ('openpyxl','docx','pdfplumber','pypdfium2','yaml','PIL','pptx','pypdf')) else [],
           'ocr_install_command':'经用户同意后执行 scripts/配置中文OCR.ps1；如已有中文 Tesseract，可无需安装 RapidOCR' if not ocr['available'] else None,
           'warning':'转换能力按依赖实测决定，缺少 LibreOffice 时禁止声称支持旧格式或 PDF 渲染。'}

def require_output(out):
    p=Path(out).expanduser().resolve()
    if p.exists():raise FileExistsError(f'目标文件已存在，禁止覆盖：{p}')
    if not p.parent.exists():raise FileNotFoundError(f'输出文件夹不存在：{p.parent}')
    return p

def checks_source(infile,out):
    src=Path(infile).expanduser().resolve()
    if not src.is_file():raise FileNotFoundError(f'来源文件不存在：{src}')
    if src==out:raise ValueError('禁止覆盖原件')
    if src.stat().st_size>500*1024*1024:raise ValueError('单文件超过500MB安全限制')
    return src

def prepare_ir(paths,tmp,ocr,max_pages,ppt_image_ocr=False):
    from .codecs import decode
    combined=DocumentIR()
    for i,path in enumerate(paths):
        src,notice=normalized_source(path,tmp)
        ir=decode(src,ocr=ocr,max_pages=max_pages,ppt_image_ocr=ppt_image_ocr)
        combined.blocks.extend(ir.blocks);combined.features={k:combined.features.get(k,0)+v for k,v in ir.features.items()}
        combined.warnings.extend(ir.warnings);combined.fidelity.extend(ir.fidelity)
        if notice:combined.warnings.append(notice)
        combined.pages+=ir.pages
    if len(paths)==1:
        combined.origin_format=Path(paths[0]).suffix.lower().lstrip('.')
        combined.origin_path=str(Path(paths[0]).resolve())
        combined.origin_sha256=sha256(paths[0])
    else:combined.origin_format='multi';combined.origin_sha256=';'.join(sha256(p) for p in paths)
    return combined

def run_convert(a):
    dst=require_output(a.out);src=checks_source(a.source,dst)
    output_type=(a.to or dst.suffix.lstrip('.')).lower().lstrip('.')
    if a.from_format and src.suffix.lower().lstrip('.')!=a.from_format.lower().lstrip('.'):
        raise ValueError('--from 与实际输入扩展名不一致')
    if dst.suffix.lower()!='.'+output_type:raise ValueError('--to 与输出文件扩展名不一致')
    if output_type not in {'docx','xlsx','pptx','pdf','doc','xls','ppt'}:
        raise ValueError('输出格式不支持')
    if a.profile or a.template:
        if not a.template or not a.profile:raise ValueError('模板套填需同时提供 --template 与 --profile（先运行 plan）')
        return run_apply(argparse.Namespace(sources=[str(src)],template=a.template,profile=a.profile,out=str(dst),confirmed=a.confirmed,ocr=a.ocr,max_pages=a.max_pages,strict=a.strict))
    if not lo_command():raise RuntimeError('LibreOffice 是 V2 核心依赖，请安装后运行 doctor')
    for extra in (dst.with_name(dst.stem+'_转换验收报告.json'),dst.with_name(dst.stem+'_第一页预览.png')):
        if extra.exists():raise FileExistsError('预期验收文件已存在：'+str(extra))
    with tempfile.TemporaryDirectory(prefix='aibot_ir_') as td:
        tmp=Path(td);normalized,notice=normalized_source(src,tmp)
        ir=decode(normalized,ocr=a.ocr,max_pages=a.max_pages,ppt_image_ocr=a.ppt_image_ocr)
        ir.origin_sha256=sha256(src)
        ir.origin_format=src.suffix.lower().lstrip('.')
        if notice:ir.warnings.append(notice)
        if normalized.suffix.lower()==dst.suffix.lower():
            shutil.copy2(normalized,dst)
            mode='副本保留（同格式不重建）'
        elif dst.suffix.lower()=='.pdf':
            stage=lo_convert(normalized,'pdf',tmp/'render')
            shutil.copy2(stage,dst);mode='LibreOffice 原格式渲染'
        elif dst.suffix.lower() in ('.doc','.xls','.ppt'):
            family={'.doc':'.docx','.xls':'.xlsx','.ppt':'.pptx'}
            if normalized.suffix.lower()==family[dst.suffix.lower()]:
                result=lo_convert(normalized,dst.suffix.lstrip('.'),tmp/'legacy')
                mode='LibreOffice 同类Office格式直接转换（最大化保留布局）'
            else:
                intermediate=tmp/('rebuild'+family[dst.suffix.lower()]);encode(ir,intermediate,paper=a.paper,scale=a.scale)
                result=lo_convert(intermediate,dst.suffix.lstrip('.'),tmp/'legacy')
                mode='IR重建→LibreOffice旧格式'
            shutil.copy2(result,dst)
        else:
            encode(ir,dst,paper=a.paper,scale=a.scale);mode='IR 语义结构编解码'
        report=dst.with_name(dst.stem+'_转换验收报告.json')
        preview=dst.with_name(dst.stem+'_第一页预览.png')
        if report.exists() or preview.exists():raise FileExistsError('验收报告或预览文件已存在，请选择其他输出名')
        if dst.suffix.lower() in ('.doc','.xls','.ppt'):
            # Legacy verify requires normalization again.
            chk=normalized_source(dst,tmp/'outcheck')[0]
            outcome=verify(ir,chk,report,preview,layout_source=src if output_type=='pdf' else None,strict=a.strict)
        else:
            layout_source=src if dst.suffix.lower()==src.suffix.lower() or dst.suffix.lower()=='.pdf' else None
            outcome=verify(ir,dst,report,preview,layout_source=layout_source,strict=a.strict)
        if a.strict and outcome['status']!='passed':
            return {'ok':False,'status':'review_required','artifact':str(dst),'report':str(report),'preview':str(preview),
                    'reason':'严格模式：报告检测到损耗，成品必须人工复查，不视为交付成功'}
        return {'ok':True,'status':outcome['status'],'mode':mode,'artifact':str(dst),
                'report':str(report),'preview':str(preview),'text_coverage':outcome['text_coverage'],
                'structure_consistency':outcome['structure']['consistency'],'losses':outcome['losses']}

def run_plan(a):
    from .template import make_profile,save_profile,extract_fields
    out=require_output(a.out)
    with tempfile.TemporaryDirectory(prefix='aibot_plan_') as td:
        ir=prepare_ir(a.sources,Path(td),a.ocr,a.max_pages,getattr(a,'ppt_image_ocr',False))
        result=make_profile(ir,a.template)
        result['sources']=[{'sha256':sha256(s),'format':Path(s).suffix.lower()} for s in a.sources]
        save_profile(result,out)
        html_path=out.with_name(out.stem+'_字段预览.html')
        if html_path.exists():raise FileExistsError('字段预览文件已存在')
        from .template import render_profile_html
        render_profile_html(result,html_path)
        report={'ok':True,'profile':str(out),'preview_html':str(html_path),'fields_detected':len(extract_fields(ir)),
                'fillable_targets':len(result['mappings']),
                'ready':sum(x['status']=='ready' for x in result['mappings']),
                'review':sum(x['status']=='review' for x in result['mappings']),
                'conflict':sum(x['status']=='conflict' for x in result['mappings']),
                'missing':sum(x['status']=='missing' for x in result['mappings']),
                'next':'请查看并编辑 YAML 中的映射，review/conflict 必须 approved: true；再执行 apply --confirmed。'}
        return report

def run_apply(a):
    from .template import load_profile,apply_template
    if not a.confirmed:raise ValueError('执行模板填写前必须明确传入 --confirmed')
    out=require_output(a.out)
    profile=load_profile(a.profile)
    actual=[{'sha256':sha256(s),'format':Path(s).suffix.lower()} for s in a.sources]
    if actual!=profile.get('sources'):raise ValueError('来源文件已更改或顺序不同，请重新生成映射方案')
    with tempfile.TemporaryDirectory(prefix='aibot_apply_') as td:
        ir=prepare_ir(a.sources,Path(td),a.ocr,a.max_pages,getattr(a,'ppt_image_ocr',False))
        try:
            changes,dif=apply_template(profile,ir,a.template,out)
            report_file=out.with_name(out.stem+'_套填验收报告.json')
            preview=out.with_name(out.stem+'_第一页预览.png')
            if report_file.exists() or preview.exists():raise FileExistsError('报告文件已存在')
            from .verify import render_preview,pixel_diff
            render_error=None
            try:render_preview(out,preview)
            except Exception as e:render_error=str(e)
            try:layout_difference=pixel_diff(a.template,out)
            except Exception as e:layout_difference={'unavailable':str(e)}
            report={'layout_diff':layout_difference,'patches':changes,'status':'review_required' if render_error else 'passed', 'changes':changes,
                    'template_diff':dif,'source_evidence_preserved':True,
                    'notes':['只对原模板指定空白字段执行写入；源文件没有对应字段时留空','人工确认批准的低置信映射不代表OCR保证准确'],
                    'render_error':render_error}
            report_file.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
            return {'ok':not bool(render_error),'output':str(out),'report':str(report_file),
                    'preview':str(preview) if not render_error else None,'filled':len(changes),
                    'template_changes':dif}
        except Exception:
            if out.exists():out.unlink()
            raise

def run_profile_diff(a):
    from .template import compare_template,load_profile
    return compare_template(load_profile(a.profile),a.template)

def run_profile_upgrade(a):
    from .template import upgrade_profile,load_profile,save_profile
    new,changes=upgrade_profile(load_profile(a.profile),a.template)
    out=require_output(a.out)
    save_profile(new,out)
    return {'ok':True,'new_profile':str(out),'diff':changes,
            'next':'请核对新增及变更项的原文来源后，再明确确认套填。'}

def run_batch(a):
    """Batch rows of a spreadsheet into user-confirmed original template (no destructive edits)."""
    from openpyxl import load_workbook
    from .template import load_profile,apply_template
    if not a.confirmed:raise ValueError('批量填报需要 --confirmed')
    source=Path(a.source);template=Path(a.template);profile=load_profile(a.profile)
    if source.suffix.lower()!='.xlsx':raise ValueError('批量来源必须为 xlsx')
    if template.suffix.lower() not in ('.docx','.xlsx','.pptx'):raise ValueError('批量目标只支持 docx/xlsx/pptx')
    outdir=Path(a.outdir).resolve()
    if outdir.exists() and any(outdir.iterdir()):raise FileExistsError('批量输出目录必须为空，禁止覆盖')
    outdir.mkdir(parents=True,exist_ok=True)
    w=load_workbook(source,read_only=True,data_only=True)
    ws=w.active;it=ws.iter_rows(values_only=True);headers=[str(c).strip() if c is not None else '' for c in next(it)]
    results=[]
    expected_fields=sum(bool(m.get('source_field')) for m in profile['mappings'])
    for i,row in enumerate(it,2):
        if i-1>a.limit:break
        source_ir=DocumentIR()
        from .ir import Block,Cell,Table
        source_ir.blocks=[Block(type='table',table=Table(rows=[[Cell(text=h) for h in headers], [Cell(text='' if v is None else str(v),source=f'{ws.title}!R{i}C{j+1}') for j,v in enumerate(row)]], name=ws.title))]
        # Rebind source field by label; explicit row evidence validation is computed against selected row.
        from .template import extract_fields
        fields=extract_fields(source_ir)
        rowprof=json.loads(json.dumps(profile))
        for m in rowprof['mappings']:
            candidates=[r for recs in fields.values() for r in recs if r['field']==m.get('source_field')]
            if len(candidates)==1:
                m['source_evidence']=candidates[0]['source'];m['source_value']=candidates[0]['value']
                # Conflicts across spreadsheet rows are legitimate distinct records;
                # current row has one evidence-backed value for this exact field.
                if m.get('confidence',0)>=.99 and len(candidates)==1:m['status']='ready'
            else:
                m['status']='missing';m['source_field']=''
        dest=outdir/f'第{i-1:04d}份{template.suffix.lower()}'
        try:
            ch,_=apply_template(rowprof,source_ir,template,dest)
            results.append({'row':i,'ok':True,'file':dest.name,'filled':len(ch),
                            'status':'passed' if len(ch)>=expected_fields else 'review_required'})
        except Exception as exc:
            if dest.exists():dest.unlink()
            results.append({'row':i,'ok':False,'error':str(exc)})
    w.close()
    report=outdir/'批量执行结果.json';report.write_text(json.dumps(results,ensure_ascii=False,indent=2),encoding='utf-8')
    return {'ok':all(r['ok'] for r in results),'status':'passed' if all(r.get('status')=='passed' for r in results) else 'review_required',
            'rows':len(results),'success':sum(r['ok'] for r in results),
            'failures':sum(not r['ok'] for r in results),'report':str(report),'output_dir':str(outdir)}

def main(argv=None):
    ap=argparse.ArgumentParser(description='AIBOT 文档工厂统一命令行 V2.1.1')
    sub=ap.add_subparsers(dest='command',required=True)
    sub.add_parser('doctor',help='检查 LibreOffice、解析器及可用的中文 OCR 引擎')
    sub.add_parser('ocr-test',help='在本机用虚构中文图片执行一次真实 OCR 自测')
    c=sub.add_parser('convert',help='任意支持格式 → 目标格式，IR统一转换')
    c.add_argument('--source',required=True);c.add_argument('--from',dest='from_format');c.add_argument('--to');c.add_argument('--out',required=True)
    c.add_argument('--template');c.add_argument('--profile');c.add_argument('--confirmed',action='store_true')
    c.add_argument('--no-ocr',dest='ocr',action='store_false',default=True);c.add_argument('--max-pages',type=int,default=100);c.add_argument('--paper',choices=['auto','a3','a4','letter'],default='auto');c.add_argument('--scale',type=float,default=1.)
    c.add_argument('--strict',action='store_true');c.add_argument('--ppt-image-ocr',action='store_true',help='额外识别PPT内图片文字（可能耗时）')
    p=sub.add_parser('plan',help='先解析来源与模板生成可编辑 YAML 方案')
    p.add_argument('--sources',nargs='+',required=True);p.add_argument('--template',required=True);p.add_argument('--out',required=True)
    p.add_argument('--no-ocr',dest='ocr',action='store_false',default=True);p.add_argument('--max-pages',type=int,default=100);p.add_argument('--ppt-image-ocr',action='store_true')
    a=sub.add_parser('apply',help='用户确认后按 YAML 最小改动原始模板的副本')
    a.add_argument('--sources',nargs='+',required=True);a.add_argument('--template',required=True);a.add_argument('--profile',required=True)
    a.add_argument('--out',required=True);a.add_argument('--confirmed',action='store_true');a.add_argument('--no-ocr',dest='ocr',action='store_false',default=True);a.add_argument('--max-pages',type=int,default=100);a.add_argument('--strict',action='store_true');a.add_argument('--ppt-image-ocr',action='store_true')
    d=sub.add_parser('profile-diff',help='旧模板映射与新版模板的差异')
    d.add_argument('--profile',required=True);d.add_argument('--template',required=True)
    up=sub.add_parser('profile-upgrade',help='对新版模板仅重建变动字段的可编辑映射')
    up.add_argument('--profile',required=True);up.add_argument('--template',required=True);up.add_argument('--out',required=True)
    b=sub.add_parser('batch',help='Excel逐行套填原Word/Excel模板')
    b.add_argument('--source',required=True);b.add_argument('--template',required=True);b.add_argument('--profile',required=True);b.add_argument('--outdir',required=True);b.add_argument('--confirmed',action='store_true');b.add_argument('--limit',type=int,default=200)
    try:
        opts=ap.parse_args(argv)
        if opts.command=='doctor':output_json(doctor());return 0
        if opts.command=='ocr-test':
            result=ocr_test();output_json(result);return 0 if result['ok'] else 3
        f={'convert':run_convert,'plan':run_plan,'apply':run_apply,'profile-diff':run_profile_diff,'profile-upgrade':run_profile_upgrade,'batch':run_batch}[opts.command]
        result=f(opts);output_json(result)
        return 0 if result.get('ok',True) else 3
    except Exception as exc:
        output_json({'ok':False,'error':str(exc),'type':type(exc).__name__});return 2
