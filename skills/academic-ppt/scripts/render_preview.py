#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""render_preview.py — 把 pptx 渲染为带边框与页码角标的缩略拼图/整页高清图

用法:
  python render_preview.py deck.pptx                 # 缩略拼图(自动保持原片宽高比, 每版 12 页)
  python render_preview.py deck.pptx --full 1 5 12   # 指定页渲染为整页高清图(PNG, 1920 px 宽)
  python render_preview.py deck.pptx --full          # 全部页渲染为整页高清图
  python render_preview.py deck.pptx --fonts "Microsoft YaHei" Arial   # LibreOffice 路线: 允许出现的字体

总览拼图看整体和相邻页是否雷同; 标注压字、单字成行、数字与单位被拆开要看整页图。
LibreOffice 路线会保留 PDF, 并用 pdffonts 列出实际使用的字体: 出现允许列表以外的字体, 说明有文字回退了。

依赖:
  主路径: Windows + Microsoft PowerPoint + pywin32 + Pillow
  备选路径(非 Windows 或无 PowerPoint): LibreOffice (soffice) + PyMuPDF (fitz) + Pillow
输出: 默认写到系统临时目录 <tmp>/academic_ppt_preview/<deck名>_<hash>/（不污染 .pptx 所在目录），可用 --out 指定目录
"""
import argparse
import hashlib
import re
import os
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont


def _load_badge_font(size=18):
    for p in (
        r'C:\Windows\Fonts\arialbd.ttf',
        r'C:\Windows\Fonts\arial.ttf',
        '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf',
        '/Library/Fonts/Arial Bold.ttf',
    ):
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size)
            except Exception:
                pass
    return ImageFont.load_default()


def _build_sheets(page_paths, outdir, thumb_w, thumb_h):
    cols, rows_per_sheet = min(4, len(page_paths)), 3
    per = cols * rows_per_sheet
    pad, caption = 8, 26
    font = _load_badge_font(16)
    sheets = []
    for si in range(0, len(page_paths), per):
        chunk = page_paths[si:si + per]
        rows = (len(chunk) + cols - 1) // cols
        canvas_w = cols * thumb_w + (cols + 1) * pad
        canvas_h = rows * (thumb_h + caption) + (rows + 1) * pad
        sheet = Image.new('RGB', (canvas_w, canvas_h), '#F2F4F7')
        draw = ImageDraw.Draw(sheet)
        for j, (slide_idx, p) in enumerate(chunk):
            c = j % cols
            r = j // cols
            x = pad + c * (thumb_w + pad)
            y = pad + r * (thumb_h + caption + pad) + caption
            with Image.open(p) as im:
                im_rgb = im.convert('RGB')
                if im_rgb.size != (thumb_w, thumb_h):
                    im_rgb = im_rgb.resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
                sheet.paste(im_rgb, (x, y))
            # 1px border to separate white-background slides cleanly
            draw.rectangle([x, y, x + thumb_w - 1, y + thumb_h - 1], outline='#C8CDD3', width=1)
            # Keep page numbers outside the artwork, especially the chapter heading.
            label = f'#{slide_idx:02d}'
            bbox = draw.textbbox((0, 0), label, font=font)
            tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
            bx, by = x, y - caption
            draw.rectangle([bx, by, bx + tw + 10, by + th + 8], fill='#1C3D5A')
            draw.text((bx + 5, by + 3), label, fill='white', font=font)
        out_path = os.path.join(outdir, f'sheet{si // per}.png')
        sheet.save(out_path, optimize=True)
        sheets.append(out_path)
        print(out_path)
    return sheets


def _render_via_powerpoint(path, outdir, full_pages):
    import win32com.client as win32
    ppt = win32.Dispatch('PowerPoint.Application')
    was_empty = (ppt.Presentations.Count == 0)
    pres = ppt.Presentations.Open(path, WithWindow=False, ReadOnly=True)
    try:
        n = pres.Slides.Count
        sw = float(pres.PageSetup.SlideWidth)
        sh = float(pres.PageSetup.SlideHeight)
        ratio = (sh / sw) if sw > 0 else (9.0 / 16.0)

        if full_pages is not None:
            full_w = 1920
            full_h = max(1, round(full_w * ratio))
            for i in full_pages or range(1, n + 1):
                if not 1 <= i <= n:
                    print(f'跳过页 {i}(共 {n} 页)')
                    continue
                p = os.path.join(outdir, f'page{i:03d}.png')
                pres.Slides(i).Export(p, 'PNG', full_w, full_h)
                print(p)
        else:
            thumb_w = 640
            thumb_h = max(1, round(thumb_w * ratio))
            tmp = os.path.join(outdir, '_tmp')
            os.makedirs(tmp, exist_ok=True)
            outs = []
            try:
                for i in range(1, n + 1):
                    p = os.path.join(tmp, f's{i:03d}.png')
                    pres.Slides(i).Export(p, 'PNG', thumb_w, thumb_h)
                    outs.append((i, p))
                _build_sheets(outs, outdir, thumb_w, thumb_h)
            finally:
                for _, p in outs:
                    if os.path.exists(p):
                        os.remove(p)
                if os.path.isdir(tmp):
                    os.rmdir(tmp)
    finally:
        pres.Close()
        if was_empty:
            try:
                ppt.Quit()
            except Exception:
                pass


def _sandbox_hint():
    """LibreOffice needs a Unix socket at start-up; agent sandboxes that forbid them make it exit silently."""
    import socket
    try:
        socket.socket(socket.AF_UNIX).close()
    except PermissionError:
        return ('当前环境禁止 Unix socket(常见于 agent 的沙箱), LibreOffice 无法启动。'
                '请在 agent 之外的普通终端运行本脚本, 或在 Windows 上用 PowerPoint 路线。')
    except (AttributeError, OSError):
        pass
    return '请确认没有其他 LibreOffice 窗口占用同一用户配置, 并检查文件能否在 LibreOffice 中打开。'


def _check_fonts(pdf_path, allowed_fonts):
    """List the fonts LibreOffice actually used; anything outside the allowed list is a fallback."""
    if not shutil.which('pdffonts'):
        print('未找到 pdffonts (poppler-utils), 跳过字体检查')
        return
    out = subprocess.run(['pdffonts', pdf_path], capture_output=True, text=True).stdout.splitlines()[2:]
    names = sorted({ln.split()[0].split('+')[-1] for ln in out if ln.strip()})
    key = lambda s: s.replace(' ', '').lower()
    allowed = [key(f) for f in allowed_fonts]
    bad = [n for n in names if not any(a in key(n) for a in allowed)]
    print('PDF 中的字体:', ', '.join(names))
    if bad:
        print('⚠ 允许列表以外的字体(可能是回退字体, 换行和字形会与 PowerPoint 不同):', ', '.join(bad))


_WEB_OR_MAIL = re.compile(r'^(?:https?|mailto):', re.I)
_RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'


def _sanitize_ooxml_links(src, dst):
    """Strip external non-http(s)/mailto targets in .rels before passing .pptx to LibreOffice."""
    src, dst = Path(src), Path(dst)
    if not src.is_file() or not zipfile.is_zipfile(src):
        return str(src)
    rewritten = {}
    with zipfile.ZipFile(src, 'r') as zin:
        for name in zin.namelist():
            if not name.endswith('.rels'):
                continue
            raw = zin.read(name)
            try:
                root = ET.fromstring(raw)
            except ET.ParseError:
                rewritten[name] = f'<Relationships xmlns="{_RELS_NS}"/>'.encode('utf-8')
                continue
            changed = False
            for elem in root.iter():
                if elem.get('TargetMode', 'Internal') == 'Internal':
                    continue
                if _WEB_OR_MAIL.match(elem.get('Target', '')):
                    continue
                elem.set('TargetMode', 'External')
                elem.set('Target', 'about:blank')
                changed = True
            if changed:
                for elem in root.iter():
                    elem.tag = elem.tag.rsplit('}', 1)[-1]
                root.set('xmlns', _RELS_NS)
                rewritten[name] = ET.tostring(root, encoding='utf-8')
        if not rewritten:
            return str(src)
        with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.is_dir():
                    continue
                zout.writestr(item, rewritten.get(item.filename, zin.read(item.filename)))
    return str(dst)


def _render_via_libreoffice(path, outdir, full_pages, allowed_fonts):
    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if not soffice:
        raise RuntimeError('未找到 pywin32/PowerPoint, 且未安装 LibreOffice (soffice)')
    try:
        import pymupdf as fitz
    except ImportError:  # PyMuPDF before 1.24
        import fitz
    tmp = os.path.join(outdir, '_tmp')
    os.makedirs(tmp, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='lo_render_') as lo_tmp:
        lo_profile = Path(lo_tmp, 'profile').resolve().as_uri()
        lo_out = os.path.join(lo_tmp, 'out')
        os.makedirs(lo_out, exist_ok=True)
        safe_path = _sanitize_ooxml_links(path, os.path.join(lo_tmp, os.path.basename(path)))
        env = {**os.environ, 'SAL_USE_VCLPLUGIN': 'svp'}
        try:
            r = subprocess.run(
                [soffice, f'-env:UserInstallation={lo_profile}', '--headless', '--norestore', '--nologo',
                 '--convert-to', 'pdf', '--outdir', lo_out, safe_path],
                stdout=subprocess.DEVNULL, timeout=600, env=env)
            if r.returncode != 0:
                raise SystemExit(f'LibreOffice 转换失败(退出码 {r.returncode})。' + _sandbox_hint())
            pdf_name = os.path.splitext(os.path.basename(path))[0] + '.pdf'
            src_pdf = os.path.join(lo_out, pdf_name)
            if not os.path.exists(src_pdf):
                raise SystemExit('LibreOffice 未生成 PDF。' + _sandbox_hint())
            pdf_path = os.path.join(outdir, pdf_name)
            shutil.move(src_pdf, pdf_path)
            print(pdf_path)
            _check_fonts(pdf_path, allowed_fonts)
            doc = fitz.open(pdf_path)
            n = len(doc)
            rect = doc[0].rect
            ratio = (rect.height / rect.width) if rect.width > 0 else (9.0 / 16.0)
            if full_pages is not None:
                full_w = 1920
                scale = full_w / rect.width
                for i in full_pages or range(1, n + 1):
                    if not 1 <= i <= n:
                        print(f'跳过页 {i}(共 {n} 页)')
                        continue
                    pix = doc[i - 1].get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                    p = os.path.join(outdir, f'page{i:03d}.png')
                    pix.save(p)
                    print(p)
            else:
                thumb_w = 640
                thumb_h = max(1, round(thumb_w * ratio))
                scale = thumb_w / rect.width
                outs = []
                for i in range(1, n + 1):
                    pix = doc[i - 1].get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                    p = os.path.join(tmp, f's{i:03d}.png')
                    pix.save(p)
                    outs.append((i, p))
                _build_sheets(outs, outdir, thumb_w, thumb_h)
            doc.close()
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


def _default_outdir(path):
    """Default to system temp so the deck's directory stays .pptx-only unless --out is passed."""
    base = os.path.splitext(os.path.basename(path))[0]
    tag = hashlib.sha256(os.path.abspath(path).encode('utf-8')).hexdigest()[:8]
    return os.path.join(tempfile.gettempdir(), 'academic_ppt_preview', f'{base}_{tag}')


def _prepare_preview(path, outdir):
    """Keep sheets and full-size pages together only for identical input bytes."""
    digest = hashlib.sha256()
    with open(path, "rb") as deck:
        for block in iter(lambda: deck.read(1024 * 1024), b""):
            digest.update(block)
    stamp = Path(outdir, ".preview-sha256")
    current = digest.hexdigest()
    if stamp.is_file() and stamp.read_text().strip() != current:
        for item in Path(outdir).iterdir():
            if item.is_file() and re.fullmatch(r"(?:sheet[0-9]+|page[0-9]{3,})[.]png", item.name):
                item.unlink()
    stamp.write_text(current)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('pptx')
    ap.add_argument('--full', nargs='*', type=int, default=None, help='渲染指定页为高清图; 不给页码则全部')
    ap.add_argument('--out', default=None)
    ap.add_argument('--fonts', nargs='*', default=['Microsoft YaHei', 'MicrosoftYaHei', 'Arial', 'Times New Roman', 'Source Han Sans',
                                                     'SourceHanSans', 'Noto Sans CJK', 'NotoSansCJK', 'STIX'],
                    help='LibreOffice 路线允许出现的字体(按名称包含匹配)')
    a = ap.parse_args()
    path = os.path.abspath(a.pptx)
    if not os.path.exists(path):
        print(f'文件不存在: {path}')
        return 2
    outdir = a.out or _default_outdir(path)
    os.makedirs(outdir, exist_ok=True)
    _prepare_preview(path, outdir)
    print(f'OUT: {outdir}')

    try:
        _render_via_powerpoint(path, outdir, a.full)
    except ImportError:
        _render_via_libreoffice(path, outdir, a.full, a.fonts)
    print('DONE')
    return 0


if __name__ == '__main__':
    sys.exit(main())
