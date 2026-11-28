"""Headless LibreOffice dependency, conversion, and rendering."""
from __future__ import annotations
from pathlib import Path
import os, subprocess, shutil, tempfile

LEGACY={'.doc':'.docx','.xls':'.xlsx','.ppt':'.pptx'}

def command():
    for binary in ('soffice','libreoffice'):
        p=shutil.which(binary)
        if p:return p
    for p in (r'C:\Program Files\LibreOffice\program\soffice.exe',
              r'C:\Program Files (x86)\LibreOffice\program\soffice.exe'):
        if Path(p).exists():return p
    return None

def convert(input_file, target_ext, output_dir, timeout=60):
    """Always isolate profile and check actual results; never overwrite original."""
    exe=command()
    if not exe: raise RuntimeError('缺少 LibreOffice：无法处理旧格式或生成 PDF。请安装 LibreOffice 后运行 doctor。')
    src=Path(input_file).resolve();outdir=Path(output_dir).resolve()
    if not src.is_file():raise FileNotFoundError(str(src))
    outdir.mkdir(parents=True,exist_ok=True)
    target_ext=target_ext.lstrip('.').lower()
    filters={'docx':'docx','xlsx':'xlsx','pptx':'pptx','pdf':'pdf',
             'doc':'doc:MS Word 97','xls':'xls:MS Excel 97','ppt':'ppt:MS PowerPoint 97'}
    if target_ext not in filters: raise ValueError('LibreOffice 转换格式不受支持')
    with tempfile.TemporaryDirectory(prefix='aibot_lo_') as profile_dir:
        uri=Path(profile_dir).resolve().as_uri()
        args=[exe,f'-env:UserInstallation={uri}','--headless','--convert-to',filters[target_ext],
              '--outdir',str(outdir),str(src)]
        proc=subprocess.run(args,capture_output=True,text=True,timeout=timeout,env={**os.environ,'SAL_USE_VCLPLUGIN':'svp'})
        candidate=outdir/(src.stem+'.'+target_ext)
        if proc.returncode or not candidate.exists() or candidate.stat().st_size==0:
            raise RuntimeError(f'LibreOffice 转换失败：{(proc.stderr or proc.stdout).strip()[:500]}')
    return candidate

def normalized_source(path, workdir):
    path=Path(path).resolve()
    if path.suffix.lower() in LEGACY:
        result=convert(path,LEGACY[path.suffix.lower()],workdir)
        return result, f'旧格式 {path.suffix} 经 LibreOffice 归一化为 {result.suffix}，可能损失宏、对象或排版特性。'
    return path,None
