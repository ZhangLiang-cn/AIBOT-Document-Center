"""Detect fillable targets and generate editable YAML profiles with provenance."""
from __future__ import annotations
from pathlib import Path
from difflib import SequenceMatcher
from collections import defaultdict
import re, json
import yaml
from .ir import sha256

ALIASES={
 '公司名称':{'单位名称','供应商名称','企业名称','公司全称'},
 '合同金额':{'总金额','金额','合同总价','成交金额','总价'},
 '项目名称':{'工程名称','采购项目名称','项目名'},
 '联系电话':{'联系方式','电话','手机号码','联系手机'},
 '联系人':{'负责人','联系人员'},
 '合同编号':{'协议编号','订单编号','合同号'},
 '统一社会信用代码':{'信用代码','社会信用代码','企业信用代码'},
 '签订日期':{'合同日期','签约日期','签署日期'},
 '姓名':{'员工姓名','人员姓名'},
 '所属部门':{'部门','部门名称'},
}

def normalize(name):
    return re.sub(r'[\s:：,.，。()（）\[\]【】_＿—\-]+','',str(name)).strip().lower()

CANON={normalize(s):normalize(k) for k,v in ALIASES.items() for s in {k}|v}

def canonical(s):return CANON.get(normalize(s),normalize(s))

def similarity(a,b):
    a,b=normalize(a),normalize(b)
    if not a or not b:return 0.0
    if a==b:return 1.
    if canonical(a)==canonical(b):return .92
    return .78*SequenceMatcher(None,a,b).ratio()

def extract_fields(ir):
    """Return all candidates (including conflicting values) with evidence, never silently overwrite."""
    fields=defaultdict(list)
    def add(k,v,source):
        k=k.strip();v=str(v).strip()
        if not k or not v or len(k)>50 or len(v)>1000:return
        entry={'field':k,'value':v,'source':source}
        if entry not in fields[canonical(k)]:fields[canonical(k)].append(entry)
    for block in ir.blocks:
        if block.table:
            rows=block.table.rows
            headers=[c.text.strip() for c in rows[0]] if rows else []
            recognized=sum(1 for h in headers if canonical(h) in CANON.values() or h in ('备注','部门','日期','地址','金额','编号'))
            header_mode=bool(len(rows)>1 and len(headers)>=2 and all(headers) and len(set(headers))==len(headers) and recognized>=min(2,len(headers)))
            if header_mode:
                # A tabular dataset: column names map to values; adjacent header cells are NOT values.
                for data_row in rows[1:]:
                    for field,val in zip(headers,data_row):add(field,val.text,val.source or block.source)
            else:
                # A form with repeated (label,value) pairs per row.
                for row in rows:
                    for ci in range(0,len(row)-1):
                        left,right=row[ci].text.strip(),row[ci+1].text.strip()
                        if left and right and not left.startswith('='):
                            add(left,right,row[ci+1].source or block.source)
        elif block.text:
            for li,line in enumerate(block.text.splitlines(),1):
                m=re.match(r'^\s*([^:：\n]{2,40})\s*[:：]\s*(.{1,300})\s*$',line)
                if m:add(m.group(1),m.group(2),f'{block.source}/行{li}')
    return dict(fields)

def _text_or_none(v):return str(v).strip() if v is not None else ''

def inspect_xlsx(path):
    from openpyxl import load_workbook
    w=load_workbook(path,read_only=False)
    positions=[]
    for ws in w:
        merged={cell.coordinate for range_ in ws.merged_cells.ranges for row in ws[range_.coord] for cell in row}
        # Only scan bounded populated template regions (not whole theoretical worksheet)
        limitrow=min(ws.max_row+1,500);limitcol=min(ws.max_column+1,70)
        for row in ws.iter_rows(min_row=1,max_row=limitrow,min_col=1,max_col=limitcol):
            for c in row:
                if c.value is not None or c.__class__.__name__=='MergedCell':continue
                if c.coordinate in merged:continue
                labels=[]
                if c.column>1:
                    l=ws.cell(c.row,c.column-1)
                    if l.value is not None:labels.append((str(l.value),'left'))
                if c.row>1 and c.has_style:
                    t=ws.cell(c.row-1,c.column)
                    if t.value is not None:labels.append((str(t.value),'top'))
                if not labels:continue
                lab,side=labels[0]
                # reject values that look like data, number literals, formulas
                if not 2<=len(lab.strip())<=32 or lab.startswith('=') or re.fullmatch(r'[\d\W]+',lab):continue
                if re.search(r'[：:]\s*\S+',lab):continue  # explanatory prose is not a blank-field label
                positions.append({'target':f'{ws.title}!{c.coordinate}','label':lab.strip(' ：:'),
                                  'type':'cell','source_anchor':f'{ws.title}!{ws.cell(c.row,c.column-1).coordinate if side=="left" else ws.cell(c.row-1,c.column).coordinate}',
                                  'side':side})
    w.close()
    return _unique_targets(positions)

def inspect_docx(path):
    from docx import Document
    d=Document(path); targets=[]
    placeholder=re.compile(r'\{\{([^{}\n]{1,60})\}\}')
    for pi,p in enumerate(d.paragraphs,1):
        for m in placeholder.finditer(p.text):
            targets.append({'type':'placeholder','label':m.group(1).strip(),'target':'{{'+m.group(1)+'}}','source_anchor':f'段落{pi}'})
        if placeholder.search(p.text):continue
        m=re.match(r'^\s*([^：:\n]{2,40})\s*[：:]\s*([_＿—\s\(（）\)\[\]]*)$',p.text)
        if m:targets.append({'type':'paragraph_blank','label':m.group(1).strip(),
                             'target':f'paragraph:{pi}','source_anchor':f'段落{pi}'})
    for ti,t in enumerate(d.tables,1):
        for ri,row in enumerate(t.rows,1):
            for ci in range(1,len(row.cells)):
                l=row.cells[ci-1].text.strip().rstrip('：:');v=row.cells[ci].text.strip()
                if 2<=len(l)<=40 and not v and row.cells[ci-1]._tc is not row.cells[ci]._tc:
                    targets.append({'type':'table_blank','label':l,'target':f'table:{ti}:{ri}:{ci+1}',
                                    'source_anchor':f'表格{ti}/行{ri}列{ci}'})
    # OOXML SDTs and bookmark candidates surfaced for manual mapping, not blindly modified.
    from docx.oxml.ns import qn
    for sdtn,sd in enumerate(d.element.body.iter(qn('w:sdt')),1):
        alias=sd.find('.//'+qn('w:alias'))
        if alias is not None:
            label=alias.get(qn('w:val'))
            if label:targets.append({'type':'sdt_review','label':label,'target':f'sdt:{sdtn}',
                                      'source_anchor':'内容控件（当前需人工指定）'})
    for bi,bmk in enumerate(d.element.body.iter(qn('w:bookmarkStart')),1):
        label=bmk.get(qn('w:name'))
        if label and not label.startswith('_'):
            targets.append({'type':'bookmark_review','label':label,'target':f'bookmark:{bi}',
                            'source_anchor':'Word书签（需核对写入区域）'})
    return _unique_targets(targets)

def inspect_pptx(path):
    """Discover fillable placeholders, blank presentation table cells, and labeled empty text boxes.

    A slide title alone is not enough evidence for an unlabeled text box. Manual
    approval remains mandatory for every fuzzy match.
    """
    from pptx import Presentation
    p=Presentation(path)
    pattern=re.compile(r'\{\{([^{}\n]{1,60})\}\}')
    items=[]
    for si,slide in enumerate(p.slides,1):
        shapes=list(slide.shapes)
        for j,sh in enumerate(shapes,1):
            anchor=f'幻灯片{si}/形状{j}'
            if sh.has_table:
                for ri,row in enumerate(sh.table.rows,1):
                    for ci,c in enumerate(row.cells,1):
                        if c.is_spanned:continue
                        for match in pattern.finditer(c.text):
                            field=match.group(1).strip()
                            items.append({'type':'ppt_table_placeholder','label':field,
                                'target':f'slide:{si}:shape:{j}:cell:{ri}:{ci}:placeholder:{field}',
                                'source_anchor':anchor+f'/表格R{ri}C{ci}'})
                        if ci>1 and not c.text.strip():
                            left=row.cells[ci-2]
                            label=left.text.strip(' ：:')
                            if not left.is_spanned and 2<=len(label)<=40 and not pattern.search(label):
                                items.append({'type':'ppt_table_blank','label':label,
                                    'target':f'slide:{si}:shape:{j}:cell:{ri}:{ci}',
                                    'source_anchor':anchor+f'/表格R{ri}C{ci-1}'})
            elif sh.has_text_frame:
                for match in pattern.finditer(sh.text):
                    label=match.group(1).strip()
                    items.append({'type':'ppt_placeholder','label':label,
                        'target':f'slide:{si}:shape:{j}:placeholder:{label}',
                        'source_anchor':anchor})
                # A nearby labeled shape to the left on the same visual line.
                if not sh.text.strip() and sh.width>0:
                    matches=[]
                    for k,other in enumerate(shapes,1):
                        if k==j or not other.has_text_frame:continue
                        label=other.text.strip(' ：:\n')
                        if not 2<=len(label)<=32 or '\n' in label or pattern.search(label):continue
                        horizontal=int(sh.left)-int(other.left+other.width)
                        vertical=abs(int(sh.top+sh.height/2)-int(other.top+other.height/2))
                        if 0<=horizontal<=1200000 and vertical<=450000:
                            matches.append((horizontal+vertical,k,label))
                    if matches:
                        _,k,label=min(matches)
                        items.append({'type':'ppt_text_blank','label':label,
                            'target':f'slide:{si}:shape:{j}:blank',
                            'source_anchor':f'幻灯片{si}/形状{k}'})
    return _unique_targets(items)

def inspect_pdf(path):
    try:
        from pypdf import PdfReader
    except ImportError:raise RuntimeError('PDF AcroForm 模板识别需安装 pypdf')
    items=[]
    for name, field in (PdfReader(path).get_fields() or {}).items():
        if field.get('/FT')=='/Tx':items.append({'type':'acroform','label':name,'target':name,'source_anchor':'AcroForm字段'})
    return items

def _unique_targets(items):
    result=[];seen=set()
    for it in items:
        if it['target'] in seen:continue
        seen.add(it['target']);result.append(it)
    return result

def inspect(path):
    p=Path(path)
    if p.suffix.lower()=='.xlsx':return inspect_xlsx(p)
    if p.suffix.lower()=='.docx':return inspect_docx(p)
    if p.suffix.lower()=='.pdf':return inspect_pdf(p)
    if p.suffix.lower()=='.pptx':return inspect_pptx(p)
    raise ValueError('目标模板支持 xlsx/docx/pptx/PDF AcroForm')

def _hash_fields(items):
    import hashlib
    return hashlib.sha256(json.dumps([(i['label'],i['target'],i['type']) for i in items],ensure_ascii=False,sort_keys=True).encode()).hexdigest()

def classify_template(path, targets=None):
    """Heuristic only; classification chooses review policy, not claimed model certainty."""
    targets=inspect(path) if targets is None else targets
    parts=[x['label'] for x in targets]
    p=Path(path)
    try:
        if p.suffix.lower()=='.docx':
            from docx import Document
            d=Document(p)
            parts.extend(z.text[:200] for z in d.paragraphs[:50])
        elif p.suffix.lower()=='.xlsx':
            from openpyxl import load_workbook
            w=load_workbook(p,read_only=True)
            for ws in w:
                for row in ws.iter_rows(max_row=min(ws.max_row,12),max_col=min(ws.max_column,15),values_only=True):
                    parts.extend(str(x) for x in row if x is not None)
            w.close()
    except Exception:pass
    txt=' '.join(parts)
    if any(x in txt for x in ('甲方','乙方','合同签订','盖章','签章')):return {'kind':'合同','reason':'检测到甲乙方、签章等合同关键词','confidence':'heuristic'}
    if any(x in txt for x in ('文件编号','发文字号','主送机关','抄送','红头')):return {'kind':'公文','reason':'检测到公文专属字段','confidence':'heuristic'}
    if p.suffix.lower()=='.xlsx' and (len(targets)>20 or any(x in txt for x in ('序号','登记时间','明细','台账'))):
        return {'kind':'台账','reason':'大量表格字段或明细/台账关键词','confidence':'heuristic'}
    return {'kind':'表单','reason':'检测到字段标签和空白填写位置','confidence':'heuristic'}


def upgrade_profile(old_profile, template_path):
    """Reconcile template version, retain untouched mappings, make new/changed fields review-only."""
    targets=inspect(template_path);old={x['target']:x for x in old_profile['mappings']}
    new=json.loads(json.dumps(old_profile))
    new['template_sha256']=sha256(template_path)
    new['template_schema']=_hash_fields(targets)
    new['template_classification']=classify_template(template_path,targets)
    new['mappings']=[]
    changes={'added':[],'removed':[],'changed':[],'retained':[]}
    for tar in targets:
        pos=tar['target']
        if pos in old:
            previous=old[pos].copy()
            if normalize(previous['label'])==normalize(tar['label']):
                previous.update(tar);changes['retained'].append(pos)
            else:
                previous.update(tar);previous.update({'status':'review','approved':False,'source_field':'','source_evidence':'','source_value':'','confidence':0,'candidates':[]})
                changes['changed'].append(pos)
            new['mappings'].append(previous)
        else:
            new['mappings'].append({**tar,'status':'review','confidence':0,'source_field':'',
                                    'source_evidence':'','source_value':'','approved':False,'candidates':[]})
            changes['added'].append(pos)
    changes['removed']=[k for k in old if k not in {t['target'] for t in targets}]
    new['upgrade_changes']=changes
    return new,changes

def make_profile(ir,template_path):
    targets=inspect(template_path);source=extract_fields(ir)
    result={'version':2,'template_type':Path(template_path).suffix.lower().lstrip('.'),
            'template_schema':_hash_fields(targets),'template_sha256':sha256(template_path),
            'instructions':'逐项核对。review 和 conflict 必须在 YAML 中明确指定 source_field/source_evidence，并标记 approved: true 才能写入；不要填写不存在的数据。',
            'template_classification':classify_template(template_path,targets),
            'mappings':[],'warnings':list(ir.warnings)}
    for tar in targets:
        candidates=[]
        for k,records in source.items():
            score=similarity(tar['label'],records[0]['field'])
            if score>=.48:
                for rec in records:
                    candidates.append({'field':rec['field'],'value':rec['value'],'source':rec['source'],'confidence':round(score,3)})
        candidates.sort(key=lambda x:-x['confidence'])
        top=candidates[0] if candidates else None
        clashes=len({c['value'] for c in candidates if c['confidence']>=.88})>1
        state='missing' if not top else 'conflict' if clashes else 'ready' if top['confidence']>=.99 else 'review'
        result['mappings'].append({**tar,'status':state,'confidence':top['confidence'] if top else 0,
                'source_field':top['field'] if top else '',
                'source_evidence':top['source'] if top else '',
                'source_value':top['value'] if top else '',
                'approved':False, 'candidates':candidates[:6]})
    return result

def save_profile(profile,path):
    Path(path).write_text(yaml.safe_dump(profile,allow_unicode=True,sort_keys=False,width=110),encoding='utf-8')

def load_profile(path):
    value=yaml.safe_load(Path(path).read_text(encoding='utf-8'))
    if not isinstance(value,dict) or value.get('version')!=2 or not isinstance(value.get('mappings'),list):
        raise ValueError('映射方案结构不合法')
    return value

def compare_template(profile,path):
    targets=inspect(path)
    actual={a['target']:a for a in targets}
    old={a['target']:a for a in profile['mappings']}
    removed=[a for a in old if a not in actual]
    added=[a for a in actual if a not in old]
    changed=[k for k in old if k in actual and normalize(old[k]['label'])!=normalize(actual[k]['label'])]
    return {'unchanged':not (removed or added or changed), 'added':added, 'removed':removed,'changed':changed,
            'sha256_changed':profile.get('template_sha256')!=sha256(path)}

def resolve_mapping(profile, ir):
    fields=extract_fields(ir);outputs=[]
    for m in profile['mappings']:
        if m.get('status')=='missing' and not m.get('source_field'):continue
        choice=m.get('source_field','');evidence=m.get('source_evidence','')
        matches=[r for k,recs in fields.items() for r in recs if canonical(r['field'])==canonical(choice) and r['source']==evidence]
        if not matches: raise ValueError(f'映射失效：{m["label"]} 找不到准确原文证据；请重新预览')
        values={r['value'] for r in matches}
        if len(values)!=1:raise ValueError(f'字段 {m["label"]} 存在未解决冲突')
        if m.get('status')!='ready' and not m.get('approved',False):
            raise ValueError(f'字段 {m["label"]} 标为{m["status"]}，尚未人工批准')
        outputs.append((m,matches[0]['value']))
    return outputs

def apply_template(profile,source_ir,template_path,output):
    """Re-open original template and apply smallest edits; never rebuild through IR."""
    output=Path(output);src=Path(template_path)
    if src.resolve()==output.resolve():raise ValueError('禁止覆盖原始模板')
    dif=compare_template(profile,src)
    # Template revision is permitted if target anchors are structurally unchanged.
    if not dif['unchanged']:raise ValueError('模板结构发生变化，请运行 profile-diff 并更新映射。'+json.dumps(dif,ensure_ascii=False)[:500])
    values=resolve_mapping(profile,source_ir)
    out_changes=[]
    if src.suffix.lower()=='.xlsx':
        from openpyxl import load_workbook
        w=load_workbook(src)
        for m,val in values:
            name,addr=m['target'].rsplit('!',1)
            if name not in w.sheetnames:raise ValueError('目标工作表已改变')
            c=w[name][addr]
            if c.value is not None:raise ValueError(f'目标 {m["target"]} 并非空白，不允许覆盖')
            c.value=("'"+val) if val.startswith('=') else val
            out_changes.append({'target':m['target'],'value':val,'source':m['source_evidence']})
        w.save(output);w.close()
    elif src.suffix.lower()=='.docx':
        from docx import Document
        d=Document(src)
        for m,val in values:
            target=m['target'];typ=m['type'];total=0
            if typ=='placeholder':
                # run-aware replacement preserving formatting unless placeholder crosses runs
                for p in list(d.paragraphs)+[p for t in d.tables for r in t.rows for c in r.cells for p in c.paragraphs]:
                    if target not in p.text:continue
                    for run in p.runs:
                        if target in run.text:run.text=run.text.replace(target,val);total+=1
                    if target in p.text:
                        # crossed-run: replace in first run, clear remaining text safely
                        pre=p.text.replace(target,val)
                        if p.runs:p.runs[0].text=pre
                        for r in p.runs[1:]:r.text=''
                        total+=1
            elif typ=='paragraph_blank':
                i=int(target.split(':')[1])-1;p=d.paragraphs[i]
                if re.search(r'[：:]\s*(?:[_＿—\s()]*)$',p.text):
                    p.add_run(val);total=1
            elif typ=='table_blank':
                _,ti,ri,ci=target.split(':');c=d.tables[int(ti)-1].cell(int(ri)-1,int(ci)-1)
                if c.text.strip():raise ValueError(f'{target} 不是空白单元格')
                c.text=val;total=1
            else: raise ValueError(f'不支持写入 {typ}，请人工处理')
            if not total:raise ValueError(f'目标 {target} 未成功写入，禁止标记完成')
            out_changes.append({'target':target,'value':val,'source':m['source_evidence'],'occurrences':total})
        d.save(output)
    elif src.suffix.lower()=='.pptx':
        from pptx import Presentation
        p=Presentation(src)
        for m,val in values:
            typ=m['type'];target=m['target'];pieces=target.split(':')
            if len(pieces)<4 or pieces[0]!='slide' or pieces[2]!='shape':
                raise ValueError(f'PPT 填写位置无效：{target}')
            si=int(pieces[1])-1;sh_i=int(pieces[3])-1
            if si<0 or si>=len(p.slides) or sh_i<0 or sh_i>=len(p.slides[si].shapes):
                raise ValueError(f'PPT 目标形状已变化：{target}')
            shape=p.slides[si].shapes[sh_i];n=0
            if typ in ('ppt_placeholder','ppt_text_blank'):
                if not shape.has_text_frame:raise ValueError('PPT 目标不再是文本框')
                if typ=='ppt_text_blank':
                    if shape.text.strip():raise ValueError('PPT 目标不是空白文本框，禁止覆盖')
                    shape.text=val;n=1
                else:
                    find='{{'+m['label']+'}}'
                    for paragraph in shape.text_frame.paragraphs:
                        for run in paragraph.runs:
                            if find in run.text:
                                n+=run.text.count(find)
                                run.text=run.text.replace(find,val)
                        if find in paragraph.text:
                            # A placeholder split across text runs is replaced in the
                            # first run with a local paragraph rewrite; other boxes stay untouched.
                            new=paragraph.text.replace(find,val)
                            if paragraph.runs:
                                paragraph.runs[0].text=new
                                for run in paragraph.runs[1:]:run.text=''
                            else: paragraph.text=new
                            n+=1
            elif typ in ('ppt_table_blank','ppt_table_placeholder'):
                if not shape.has_table:raise ValueError('PPT 目标不再是表格')
                if len(pieces)<7 or pieces[4]!='cell':raise ValueError(f'PPT 单元格定位不合法：{target}')
                ri=int(pieces[5])-1;ci=int(pieces[6])-1
                cell=shape.table.cell(ri,ci)
                if typ=='ppt_table_blank':
                    if cell.text.strip():raise ValueError('PPT 目标单元格非空，禁止覆盖')
                    cell.text=val;n=1
                else:
                    find='{{'+m['label']+'}}'
                    if find not in cell.text:raise ValueError('PPT 表格占位符已变化')
                    cell.text=cell.text.replace(find,val);n=1
            else:raise ValueError(f'当前不支持写入此 PPT 类型：{typ}')
            if not n:raise ValueError(f'PPT 占位符未成功替换：{target}')
            out_changes.append({'target':target,'value':val,'source':m['source_evidence'],'occurrences':n})
        p.save(output)
    elif src.suffix.lower()=='.pdf':
        raise ValueError('PDF AcroForm目前只支持检测，不支持自动填表；避免错误生成')
    else: raise ValueError('无法套填此模板')
    return out_changes,dif

def render_profile_html(profile, path):
    """Static, human-readable inspection view; YAML is authoritative and editable."""
    from html import escape
    colors={'ready':'#0b7561','review':'#b56b10','conflict':'#a72934','missing':'#717982'}
    names={'ready':'可匹配','review':'待确认','conflict':'数据冲突','missing':'缺失'}
    rows=[]
    for i,m in enumerate(profile.get('mappings',[]),1):
        st=m.get('status','missing');color=colors.get(st,'#717982')
        rows.append('<tr><td>'+str(i)+'</td><td>'+escape(m.get('label',''))+'</td><td>'+escape(m.get('target',''))+'</td>'
                    '<td>'+escape(m.get('source_value','')[:140])+'</td><td>'+escape(m.get('source_evidence',''))+'</td>'
                    f'<td><span style="color:{color};font-weight:650">'+names.get(st,'待复核')+'</span></td>'
                    '<td>'+str(round(float(m.get('confidence',0))*100))+'%</td></tr>')
    category=profile.get('template_classification',{}).get('kind','表单')
    html='''<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>AIBOT 文档工厂｜映射预览</title>
<style>body{font-family:"Microsoft YaHei",Arial,sans-serif;color:#182b39;background:#f5f7fa;margin:0;padding:36px}main{max-width:1100px;margin:auto;background:white;padding:34px;border-radius:14px;box-shadow:0 4px 16px #d9e3ea77}h1{font-size:25px}p{color:#627282}table{width:100%;border-collapse:collapse;font-size:13px}th{text-align:left;background:#eef3f8}th,td{padding:12px;border-bottom:1px solid #e8eef1;vertical-align:top}tbody tr:hover{background:#f6fafc}.hint{background:#fff8ea;border:1px solid #f0dfb9;border-radius:8px;padding:14px;margin:20px 0;font-size:13px}</style></head><body><main><h1>AIBOT 文档工厂｜字段映射预览</h1><p>模板类型：'''+escape(category)+'''　·　仅用于确认，不会自动改动原件。</p><div class="hint">请核对数据来源及目标位置。待确认或冲突字段必须修改 YAML 并明确批准后才能填入；无法匹配的内容保持空白。</div><table><thead><tr><th>序号</th><th>模板字段</th><th>填写位置</th><th>候选内容</th><th>来源证据</th><th>状态</th><th>匹配度</th></tr></thead><tbody>'''+''.join(rows)+'''</tbody></table><p>此页面为静态预览。请使用同名 YAML 调整映射；源文件和原始模板不会被此操作覆盖。</p></main></body></html>'''
    Path(path).write_text(html,encoding='utf-8')
