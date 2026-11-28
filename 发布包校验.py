"""Validate official WorkBuddy skill metadata, zip structure, dangerous paths, integrity."""
from pathlib import Path
from zipfile import ZipFile
import re,sys,yaml,hashlib

REQ={'name','display_name','display_name_en','description','description_zh','description_en','version','author'}

def check(path):
    zpath=Path(path)
    with ZipFile(zpath) as z:
        members=[i for i in z.infolist() if not i.is_dir()]
        assert members and z.testzip() is None
        names=[i.filename for i in members]
        roots={n.split('/')[0] for n in names}
        assert len(roots)==1 and all(len(n.split('/'))<=3 for n in names),('目录层级超限',names)
        assert all('..' not in n.split('/') and not n.startswith('/') and '\\' not in n for n in names)
        root=next(iter(roots))
        assert re.fullmatch('[a-z0-9]+(?:-[a-z0-9]+)*',root)
        assert f'{root}/SKILL.md' in names
        txt=z.read(f'{root}/SKILL.md').decode('utf-8-sig')
        assert txt.startswith('---\n')
        meta=txt.split('---',2)[1]
        fields=yaml.safe_load(meta)
        assert isinstance(fields,dict)
        missing=REQ-set(fields)
        assert not missing,missing
        assert re.fullmatch(r'[a-z0-9]+(?:-[a-z0-9]+)*',str(fields['name']))
        assert fields['name']==root
        assert fields['display_name'].strip() and fields['display_name_en'].strip()
        # WorkBuddy live upload validation: at most 3 localized examples, matching counts.
        zh=fields.get('examples_zh', [])
        en=fields.get('examples_en', [])
        assert isinstance(zh, list) and isinstance(en, list), '案例应为YAML列表'
        assert 1 <= len(zh) <= 3, f'examples_zh最多3条，当前{len(zh)}条'
        assert len(en) == len(zh), f'examples_en数量不匹配：{len(en)} vs {len(zh)}'
        assert all(isinstance(v,str) and v.strip() for v in zh+en), '案例不应为空或非文本'
        assert all(len(v) <= 300 for v in zh+en), '案例应简洁'
        for field in REQ:assert str(fields[field]).strip()
        for ref in re.findall(r'@references/([^\s，、]+\.md)',txt):
            assert f'{root}/references/{ref}' in names,ref
        assert all(not n.endswith(('.pyc','.pyo')) and '__pycache__' not in n for n in names)
        print('PASS',zpath.name,len(members),'members','name='+fields['name'],'version='+str(fields['version']))
        print('SHA256',hashlib.sha256(zpath.read_bytes()).hexdigest())

if __name__=='__main__':check(sys.argv[1])
