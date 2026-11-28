"""Local OCR backends: prefer RapidOCR, fall back to an existing Chinese Tesseract.

No installer, network download or privilege escalation runs during document handling.
"""
from __future__ import annotations
import importlib.util
import os
from pathlib import Path
import shutil
import subprocess
import tempfile

_RAPID_ENGINE = None


def _tesseract_exe():
    paths = [shutil.which('tesseract')]
    if os.name == 'nt':
        paths.extend([
            os.path.join(os.environ.get('ProgramFiles', r'C:\Program Files'), 'Tesseract-OCR', 'tesseract.exe'),
            os.path.join(os.environ.get('ProgramFiles(x86)', r'C:\Program Files (x86)'), 'Tesseract-OCR', 'tesseract.exe'),
        ])
    return next((str(p) for p in paths if p and Path(p).is_file()), None)


def _tesseract_languages(exe):
    if not exe:
        return [], '未发现 Tesseract 程序'
    try:
        run = subprocess.run([exe, '--list-langs'], capture_output=True, text=True,
                             errors='replace', timeout=8, check=False)
        if run.returncode:
            return [], (run.stderr or run.stdout).strip()[:350]
        langs = [line.strip() for line in run.stdout.splitlines() if line.strip()]
        langs = [x for x in langs if x.isidentifier() and x != 'List']
        return langs, None
    except (OSError, subprocess.TimeoutExpired) as exc:
        return [], str(exc)


def capabilities():
    rapid = importlib.util.find_spec('rapidocr') is not None
    onnx = importlib.util.find_spec('onnxruntime') is not None
    pdfium = importlib.util.find_spec('pypdfium2') is not None
    exe = _tesseract_exe()
    langs, err = _tesseract_languages(exe)
    can_tesseract_zh = bool(exe and ('chi_sim' in langs or 'chi_tra' in langs))
    can_rapid = rapid and onnx and pdfium
    return {
        'preferred_engine': 'RapidOCR' if can_rapid else ('Tesseract 中文' if can_tesseract_zh and pdfium else None),
        'available': bool(pdfium and (can_rapid or can_tesseract_zh)),
        'rapidocr': {'installed': rapid, 'onnxruntime': onnx, 'available': bool(can_rapid),
                     'status': '检测到组件，尚未做真实推理' if can_rapid else '缺少必要组件'},
        'tesseract': {'installed': bool(exe), 'path': exe,
                      'language_count': len(langs),
                      'languages': [x for x in ('chi_sim','chi_tra','eng') if x in langs],
                      'chinese_ready': can_tesseract_zh, 'error': err},
        'note': '本项为组件检测，不等于已通过真实扫描件识别。OCR 处理时会进行实际推理。',
    }


def _rapidocr_text(image):
    global _RAPID_ENGINE
    from rapidocr import RapidOCR
    import numpy as np
    if _RAPID_ENGINE is None:
        _RAPID_ENGINE = RapidOCR()
    result = _RAPID_ENGINE(np.array(image.convert('RGB')))
    texts = getattr(result, 'txts', None)
    if texts is None and isinstance(result, tuple):
        texts = [r[1] for r in (result[0] or [])]
    return '\n'.join(str(x) for x in (texts or []))


def _tesseract_text(image, exe, langs):
    # Tesseract CLI is the existing-machine fallback; never download a language pack.
    zh = 'chi_sim' if 'chi_sim' in langs else 'chi_tra'
    language = zh + ('+eng' if 'eng' in langs else '')
    with tempfile.TemporaryDirectory(prefix='aibot_ocr_') as temp:
        pic = Path(temp) / '待识别页.png'
        image.save(pic)
        try:
            result = subprocess.run([exe, str(pic), 'stdout', '-l', language, '--psm', '3'],
                                    capture_output=True, text=True, errors='replace', timeout=120)
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError('Tesseract OCR 超时（120 秒）') from exc
        if result.returncode != 0:
            raise RuntimeError('Tesseract OCR 失败：' + result.stderr.strip()[:400])
        return result.stdout.strip()


def recognize(image):
    state = capabilities()
    if state['rapidocr']['available']:
        try:
            text = _rapidocr_text(image)
            if text.strip():
                return text, 'RapidOCR'
            # An empty result may be a genuinely blank image; do not fabricate text.
            return '', 'RapidOCR'
        except Exception as exc:
            rapid_err = str(exc)
            if not state['tesseract']['chinese_ready']:
                raise RuntimeError('RapidOCR 启动或识别失败：' + rapid_err[:350]) from exc
    if state['tesseract']['chinese_ready']:
        text = _tesseract_text(image, state['tesseract']['path'], state['tesseract']['languages'])
        return text, 'Tesseract 中文'
    raise RuntimeError('扫描件 OCR 不可用：RapidOCR / ONNX Runtime 不齐全，且本机未发现带中文语言包的 Tesseract。'
                       '需配置 OCR 环境，或使用可复制文字的 PDF。')
