"""Evidence-driven postflight: data coverage, structure retention, render previews, loss manifest."""
from __future__ import annotations
from pathlib import Path
from collections import Counter
from difflib import SequenceMatcher
import json, tempfile, shutil
from .codecs import decode
from .office import convert as lo_convert

_LOSS_MATRIX={
 'xlsx':{'docx':['公式变为文本','图表与工作表交互性丢失','单元格格式可能变化'],
         'pdf':['编辑性丢失，保留最终渲染'], 'pptx':['公式、图表及单元格交互性丢失']},
 'docx':{'xlsx':['段落样式和页眉页脚失去原生表示','图片可能丢失'],
         'pdf':['文档编辑性与动态域丢失'], 'pptx':['动态域、页眉页脚和复杂样式可能丢失']},
 'pdf':{'docx':['PDF 版面到流式文档不可逆','图片、字体坐标及表单可能丢失'],
        'xlsx':['PDF 精确版式不可逆，正文可能转为明细表'],
        'pptx':['PDF 版式及字体位置可能变化']},
 'pptx':{'docx':['动画/切换/母版/位置不可逆','图片/图表视觉元素需要人工核对'],
         'xlsx':['动画/切换/母版/位置不可逆','图片/图表视觉元素需要人工核对'],
         'pdf':['动画、切换及演讲者备注不会显示在 PDF 幻灯片页面中']}
}

def char_coverage(source,target):
    # Multiset measures inclusion, not semantic accuracy or pagination fidelity.
    a=Counter(c for c in source if not c.isspace());b=Counter(c for c in target if not c.isspace())
    return round(sum(min(n,b[c]) for c,n in a.items())/max(1,sum(a.values())),4)

def structural_metrics(a,b):
    x=a.stats();y=b.stats();keys=('tables','rows','cells','merges','borders')
    pairs={k:{'source':x[k],'result':y[k]} for k in keys}
    ratios=[min(x[k],y[k])/max(1,x[k]) for k in keys if x[k]>0]
    return {'counts':pairs,'consistency':round(sum(ratios)/len(ratios),4) if ratios else None}

def _pdf_pages(pdf_path,preview,scale=1.3):
    import pypdfium2 as pdfium
    pdf=pdfium.PdfDocument(str(pdf_path));imgs=[]
    try:
        for i in range(min(len(pdf),2)):
            im=pdf[i].render(scale=scale).to_pil().convert('RGB')
            if i==0: im.save(preview)
            imgs.append(im)
    finally:pdf.close()
    return imgs

def render_preview(path,preview_path):
    path=Path(path);preview=Path(preview_path)
    preview.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='aibot_verify_') as td:
        pdf=path if path.suffix.lower()=='.pdf' else lo_convert(path,'pdf',td)
        imgs=_pdf_pages(pdf,preview)
    return {'preview':str(preview),'pages_previewed':len(imgs)}

def pixel_diff(src,out,max_pages=2):
    """Only for like-for-like rendered pages; approximate MAE with explicit limits."""
    from PIL import Image,ImageChops,ImageStat
    with tempfile.TemporaryDirectory(prefix='aibot_layout_') as td:
        tmp=Path(td)
        s=Path(src) if Path(src).suffix.lower()=='.pdf' else lo_convert(src,'pdf',tmp/'source')
        d=Path(out) if Path(out).suffix.lower()=='.pdf' else lo_convert(out,'pdf',tmp/'result')
        aa=_pdf_pages(s,tmp/'source.png');bb=_pdf_pages(d,tmp/'result.png')
        values=[]
        for a,b in zip(aa[:max_pages],bb[:max_pages]):
            # Explicitly account for page-size differences rather than cropping differences away
            w=max(a.width,b.width);h=max(a.height,b.height)
            ca=Image.new('RGB',(w,h),'white');cb=Image.new('RGB',(w,h),'white')
            ca.paste(a,(0,0));cb.paste(b,(0,0))
            diff=ImageChops.difference(ca,cb)
            values.append(round(sum(ImageStat.Stat(diff).mean)/3/255,4))
        return {'value':round(sum(values)/len(values),4) if values else None,
                'pages_compared':len(values),'source_pages':len(aa),'result_pages':len(bb),
                'method':'预览前两页像素平均绝对差；仅适合同版式对比，不代表语义准确率'}

def verify(source_ir,artifact,report_path,preview_path,*, layout_source=None, strict=False,render=True):
    artifact=Path(artifact);out_type=artifact.suffix.lower().lstrip('.')
    result_ir=decode(artifact,ocr=False)
    src_stats=source_ir.stats();out_stats=result_ir.stats()
    cov=char_coverage(source_ir.plain_text(),result_ir.plain_text())
    structure=structural_metrics(source_ir,result_ir)
    losses=list(dict.fromkeys(source_ir.fidelity+_LOSS_MATRIX.get(source_ir.origin_format,{}).get(out_type,[])))
    hard_losses=[]
    # PDF keeps much of the visual appearance as rendered pixels. Comparing
    # editable-object counts against a PDF parser would incorrectly flag losses.
    if out_type!='pdf':
        for k in ('images','charts','formulas','merges','borders'):
            if src_stats.get(k,0)>out_stats.get(k,0):hard_losses.append(f'{k}：来源{src_stats[k]}，输出{out_stats[k]}')
    status='passed'
    notes=[]
    if cov<.995:
        status='review_required';notes.append('文本覆盖率未达99.5%，请核对是否遗漏内容。')
    if structure['consistency'] is not None and structure['consistency']<1:
        status='review_required';notes.append('表格结构数与来源不一致；可能是格式限制或内容漏转。')
    if source_ir.origin_format != out_type and src_stats.get('borders',0)>0:
        notes.append('跨格式边框计数口径可能不同，需查看排版预览。')
    if hard_losses:
        status='review_required';notes.append('检测到来源结构特性未等量保留。')
    if source_ir.origin_format=='pptx' and out_type=='pdf' and source_ir.pages!=result_ir.pages:
        status='review_required';notes.append(f'幻灯片与PDF页数不一致：{source_ir.pages}页→{result_ir.pages}页。')
    if source_ir.origin_format=='pptx' and source_ir.features.get('notes',0)>0 and out_type=='pdf':
        notes.append('PPT 演讲者备注没有进入普通幻灯片PDF，文本覆盖率因此可能降低。')
    result={'status':status,'source_format':source_ir.origin_format,'output_format':out_type,
            'source_sha256':source_ir.origin_sha256,
            'artifact_size':artifact.stat().st_size,'text_coverage':cov,
            'structure':structure,'source_stats':src_stats,'output_stats':out_stats,
            'losses':losses,'detected_loss':hard_losses,'notes':notes,'warnings':list(source_ir.warnings),
            'text_coverage_explanation':'文本字符多重集覆盖率，只能检测字符缺失，不代表数字与原文位置正确，也不能证明语义一致。'}
    if render:
        try:result['render']=render_preview(artifact,preview_path)
        except Exception as e:
            result['render']={'error':str(e)};result['status']='review_required'
    if layout_source:
        try:
            result['layout_diff']=pixel_diff(layout_source,artifact)
            if result['layout_diff']['value'] is not None and result['layout_diff']['value']>.08:
                result['status']='review_required';result['notes'].append('版面差异超过8%，需要人工复查')
        except Exception as e:result['layout_diff']={'unavailable':str(e)}
    else:result['layout_diff']={'applicable':False,'reason':'跨格式语义重排不进行无意义的像素对比；仅在保版式目标上比较。'}
    if strict and result['status']!='passed':
        result['strict_failure']=True
    Path(report_path).write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
    return result
