"""出稿验收体检：文字是否跑出卡片、形状内是否混字号。按已评审稿标定。

三项：
A. 卡片溢出（主检）：文字形状落在某张纯色卡片内时，按其字号换行后所需的
   右/下边界不得越过卡片边界。
B. 框高不足：文字需要的高度超过文本框自身高度 12% 以上。
C. 混字号：同一形状内字号相差 ≥1.5pt（大号装饰数字除外）。

  python scripts/check_fit_font.py --pptx "<评审稿.pptx>"

标定：参考稿（已评审）应零或少报；新稿只报真实出框处。
"""
from argparse import ArgumentParser
from pathlib import Path
import sys

from PIL import ImageFont
from pptx import Presentation
from pptx.enum.text import MSO_AUTO_SIZE

CJK = [r'C:\Windows\Fonts\msyh.ttc', r'C:\Windows\Fonts\simhei.ttf']
PX_PER_PT = 96 / 72
EMU_IN = 914400
H_TOL = 0.12
CARD_TOL = 0.02


def all_shapes(shapes):
    for shape in shapes:
        yield shape
        if hasattr(shape, 'shapes'):
            yield from all_shapes(shape.shapes)


def font_for(size, cache):
    k = round(size, 1)
    if k not in cache:
        f = None
        for p in CJK:
            try:
                f = ImageFont.truetype(p, int(size * PX_PER_PT))
                break
            except Exception:
                continue
        cache[k] = f
    return cache[k]


def width_pt(text, size, cache):
    f = font_for(size, cache)
    return (f.getlength(text) if f else len(text) * size * 0.55) / PX_PER_PT


def wrapped_lines(text, size, avail_w, cache, wrap=True):
    visual_lines = []
    for hard_line in text.split('\n'):
        if not hard_line:
            visual_lines.append('')
            continue
        if not wrap or avail_w <= 0:
            visual_lines.append(hard_line)
            continue
        cur = ''
        for ch in hard_line:
            if cur and width_pt(cur + ch, size, cache) > avail_w:
                visual_lines.append(cur)
                cur = ch
            else:
                cur += ch
        visual_lines.append(cur)
    return visual_lines or ['']


def lines_needed(text, size, avail_w, cache, wrap=True):
    return len(wrapped_lines(text, size, avail_w, cache, wrap))


def measure(shape, cache):
    tf = shape.text_frame
    wrap = tf.word_wrap is not False
    avail_w = (shape.width - tf.margin_left - tf.margin_right) / EMU_IN * 72
    need_h = 0.0
    widest = 0.0
    sizes = set()
    for p in tf.paragraphs:
        size = next((r.font.size.pt for r in p.runs if r.font.size), 12.0)
        sizes.add(round(size, 1))
        visual_lines = wrapped_lines(p.text, size, avail_w, cache, wrap)
        need_h += max(len(visual_lines), 1) * size * 1.0
        widest = max(widest, max((width_pt(line, size, cache) for line in visual_lines), default=0))
    return wrap, avail_w, need_h, widest, sizes


def main():
    ap = ArgumentParser(description=__doc__)
    ap.add_argument('--pptx', required=True)
    ap.add_argument('--strict', action='store_true')
    args = ap.parse_args()

    prs = Presentation(str(Path(args.pptx).expanduser().resolve()))
    cache = {}
    hits = 0

    for i, slide in enumerate(prs.slides, 1):
        cards = []
        for sh in all_shapes(slide.shapes):
            is_card = (sh.shape_type == 1 and sh.has_text_frame
                       and not sh.text_frame.text.strip()
                       and sh.width > 1.8 * EMU_IN and sh.height > 0.9 * EMU_IN)
            if is_card:
                cards.append(sh)

        for sh in all_shapes(slide.shapes):
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            if sh.text_frame.auto_size == MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE:
                continue
            wrap, aw, nh, ww, sizes = measure(sh, cache)
            ah = (sh.height - sh.text_frame.margin_top - sh.text_frame.margin_bottom) / EMU_IN * 72

            if len(sizes) > 1 and max(sizes) - min(sizes) >= 1.5 and max(sizes) <= 20:
                print(f'  P{i:02d} {sh.name}｜混字号 {sorted(sizes)}')
                hits += 1

            if ah > 0 and (nh - ah) / ah > H_TOL and wrap:
                print(f'  P{i:02d} {sh.name}｜框高不足：需 {nh:.0f}pt / 可用 {ah:.0f}pt')
                hits += 1

            host = None
            for c in cards:
                if (c.left <= sh.left <= c.left + c.width and c.top <= sh.top <= c.top + c.height
                        and c.width * c.height > 1.6 * sh.width * sh.height
                        and c.width >= 0.9 * sh.width and c.height >= 0.9 * sh.height):
                    if host is None or c.width * c.height < host.width * host.height:
                        host = c
            if host is not None:
                room_w = (host.left + host.width - sh.left) / EMU_IN * 72 - 4
                room_h = (host.top + host.height - sh.top) / EMU_IN * 72 - 4
                if ww - room_w > CARD_TOL * room_w:
                    print(f'  P{i:02d} {sh.name}｜出卡片右侧：文字 {ww:.0f}pt / 卡片可用 {room_w:.0f}pt')
                    hits += 1
                if nh - room_h > H_TOL * room_h:
                    print(f'  P{i:02d} {sh.name}｜出卡片底部：文字 {nh:.0f}pt / 卡片可用 {room_h:.0f}pt')
                    hits += 1

    print(f'体检完成：问题 {hits} 处')
    if hits and args.strict:
        sys.exit(2)


if __name__ == '__main__':
    main()
