"""统一评审稿的字体与文字颜色，并修复“深色底黑字”“中文落 Arial”。

背景（必读）：用 python-pptx 清空并重写模板文字时，新 run 默认没有任何
`solidFill`，PowerPoint 会回退到纯黑；模板某些 shape 的 `a:ea` 本来就是
Arial，中文会走系统回退字体。两者在深色页面上分别表现为“黑字看不见”和
“中文不是微软雅黑”。生成脚本若只在“模板首 run 有颜色”时才上色，就会稳定
复现这两类问题，因此出稿后必须跑一遍本脚本。

做三件事（幂等，可反复执行）：
1. 全篇 run：`a:latin` = Arial，`a:ea`/`a:cs` = 微软雅黑，并按
   `latin → ea → cs → sym/hlink` 的合规顺序排列。
2. 文字色回填：run 无 `solidFill` 或为纯黑，而模板同页同 shape 有非黑颜色时，
   照抄模板颜色（含 srgbClr / schemeClr / prstClr）。
3. 角色标签校正：文字等于模板角色标签的 shape，文字色按模板同名标签同步；
   浅色科技风模板保持无底色，避免重新生成实色块。

用法：
  python scripts/fix_pptx_fonts.py --pptx "<评审稿.pptx>"            # 就地修复
  python scripts/fix_pptx_fonts.py --pptx "<评审稿.pptx>" --check     # 只体检
  python scripts/fix_pptx_fonts.py --pptx a.pptx --out b.pptx         # 另存
"""
from argparse import ArgumentParser
from pathlib import Path
import copy

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

SKILL_ROOT = Path(__file__).resolve().parent.parent
TEMPLATE_NAME = '人形机器人方案_PPT模板_浅色简洁科技风_V1.1.0.pptx'
LEGACY_TEMPLATE_NAME = '人形机器人方案_PPT模板_V1.0.0.pptx'
_CANDIDATES = [
    SKILL_ROOT / 'assets' / TEMPLATE_NAME,
    SKILL_ROOT.parent / 'templates' / TEMPLATE_NAME,
    SKILL_ROOT / 'assets' / LEGACY_TEMPLATE_NAME,
    SKILL_ROOT.parent / 'templates' / LEGACY_TEMPLATE_NAME,
]
DEFAULT_TEMPLATE = next((p for p in _CANDIDATES if p.exists()), _CANDIDATES[0])

FONT_LATIN = 'Arial'
FONT_EA = '微软雅黑'
ROLES = ('人工保留', '机器人执行', '系统或设备')
AFTER_CS = ('a:sym', 'a:hlinkClick', 'a:hlinkMouseOver', 'a:rtl', 'a:extLst')
COLOR_TAGS = ('a:srgbClr', 'a:schemeClr', 'a:prstClr')


def rpr_of(run):
    return run._r.find(qn('a:rPr'))


def all_shapes(shapes):
    """递归遍历组合形状，确保 Group 内文本和表格也会被处理。"""
    for shape in shapes:
        yield shape
        if hasattr(shape, 'shapes'):
            yield from all_shapes(shape.shapes)


def text_frames_of(shape):
    if shape.has_text_frame:
        yield shape.text_frame
    if getattr(shape, 'has_table', False) and shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                yield cell.text_frame


def fill_element(run):
    rpr = rpr_of(run)
    return rpr.find(qn('a:solidFill')) if rpr is not None else None


def color_key(run):
    """返回 (标签, 色值) 用于比较；schemeClr 取 val，prstClr 取 val。"""
    fill = fill_element(run)
    if fill is None:
        return None
    for tag in COLOR_TAGS:
        el = fill.find(qn(tag))
        if el is not None:
            return (tag, el.get('val') or el.get('lastClr'))
    return None


def is_black_or_missing(key):
    return key is None or (key[0] == 'a:srgbClr' and (key[1] or '').upper() == '000000')


def template_colors(template):
    """(slide_index, shape_id) → 模板首个有颜色的 run 的 solidFill 元素副本。"""
    colors = {}
    for index, slide in enumerate(template.slides):
        for shape in all_shapes(slide.shapes):
            fill = None
            for frame in text_frames_of(shape):
                for paragraph in frame.paragraphs:
                    for run in paragraph.runs:
                        if color_key(run):
                            fill = copy.deepcopy(fill_element(run))
                            break
                    if fill is not None:
                        break
                if fill is not None:
                    break
            if fill is not None:
                colors[(index, shape.shape_id)] = fill
    return colors


def template_role_styles(template):
    """角色标签原文 → (底色 rgb 或 None, run 颜色元素副本)。"""
    styles = {}
    for slide in template.slides:
        for shape in all_shapes(slide.shapes):
            if not shape.has_text_frame:
                continue
            text = shape.text_frame.text.strip()
            if text not in ROLES or text in styles:
                continue
            fill = None
            try:
                if shape.fill.type == 1:
                    fill = str(shape.fill.fore_color.rgb)
            except Exception:
                pass
            run_fill = None
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    if color_key(run):
                        run_fill = copy.deepcopy(fill_element(run))
                        break
                if run_fill is not None:
                    break
            styles[text] = (fill, run_fill)
    return styles


def set_fill(run, fill_el):
    rpr = rpr_of(run)
    if rpr is None:
        return
    old = rpr.find(qn('a:solidFill'))
    if old is not None:
        rpr.remove(old)
    anchor = None
    for tag in ('a:latin', 'a:ea', 'a:cs') + AFTER_CS:
        anchor = rpr.find(qn(tag))
        if anchor is not None:
            break
    new = copy.deepcopy(fill_el)
    if anchor is not None:
        anchor.addprevious(new)
    else:
        rpr.append(new)


def normalize_font(run):
    rpr = rpr_of(run)
    if rpr is None:
        return
    elements = []
    for tag, face in (('a:latin', FONT_LATIN), ('a:ea', FONT_EA), ('a:cs', FONT_EA)):
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag), {})
        else:
            rpr.remove(el)
        el.set('typeface', face)
        elements.append(el)
    anchor = None
    for tag in AFTER_CS:
        anchor = rpr.find(qn(tag))
        if anchor is not None:
            break
    for el in elements:
        if anchor is not None:
            anchor.addprevious(el)
        else:
            rpr.append(el)


def audit(deck, role_styles):
    ea, latin = {}, {}
    colorless, mismatch = 0, []
    role_problems = []
    for number, slide in enumerate(deck.slides, 1):
        for shape in all_shapes(slide.shapes):
            for frame in text_frames_of(shape):
                for paragraph in frame.paragraphs:
                    for run in paragraph.runs:
                        rpr = rpr_of(run)
                        if rpr is None:
                            colorless += 1
                            continue
                        ea_el, la_el = rpr.find(qn('a:ea')), rpr.find(qn('a:latin'))
                        ea_face = ea_el.get('typeface') if ea_el is not None else None
                        la_face = la_el.get('typeface') if la_el is not None else None
                        ea[ea_face] = ea.get(ea_face, 0) + 1
                        latin[la_face] = latin.get(la_face, 0) + 1
                        if ea_face != FONT_EA or la_face != FONT_LATIN:
                            mismatch.append((number, shape.shape_id, la_face, ea_face, run.text[:12]))
                        if is_black_or_missing(color_key(run)):
                            colorless += 1
            text = shape.text_frame.text.strip() if shape.has_text_frame else ''
            if text in ROLES and role_styles:
                want_fill, _ = role_styles[text]
                try:
                    have_fill = str(shape.fill.fore_color.rgb) if shape.fill.type == 1 else None
                except Exception:
                    have_fill = None
                if want_fill != have_fill:
                    role_problems.append((number, shape.shape_id, text, have_fill, want_fill))
    return {'ea': ea, 'latin': latin, 'colorless': colorless,
            'mismatch': mismatch, 'role': role_problems}


def fix(deck, template):
    colors = template_colors(template)
    role_styles = template_role_styles(template)
    recolored, role_fixed = 0, 0
    for index, slide in enumerate(deck.slides):
        for shape in all_shapes(slide.shapes):
            text = shape.text_frame.text.strip() if shape.has_text_frame else ''
            if text in role_styles:
                want_fill, want_run = role_styles[text]
                try:
                    if want_fill:
                        shape.fill.solid()
                        shape.fill.fore_color.rgb = RGBColor.from_string(want_fill)
                    else:
                        shape.fill.background()
                except Exception:
                    pass
                if want_run is not None:
                    for paragraph in shape.text_frame.paragraphs:
                        for run in paragraph.runs:
                            set_fill(run, want_run)
                            role_fixed += 1
            for frame in text_frames_of(shape):
                for paragraph in frame.paragraphs:
                    for run in paragraph.runs:
                        normalize_font(run)
                        key = color_key(run)
                        tpl_fill = colors.get((index, shape.shape_id))
                        if is_black_or_missing(key) and tpl_fill is not None:
                            tpl_key = None
                            for tag in COLOR_TAGS:
                                el = tpl_fill.find(qn(tag))
                                if el is not None:
                                    tpl_key = (tag, el.get('val') or el.get('lastClr'))
                            if not (tpl_key and tpl_key[0] == 'a:srgbClr' and (tpl_key[1] or '').upper() == '000000'):
                                set_fill(run, tpl_fill)
                                recolored += 1
    return recolored, role_fixed


def main():
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('--pptx', required=True)
    parser.add_argument('--template', default=str(DEFAULT_TEMPLATE))
    parser.add_argument('--out', help='另存路径，缺省就地写回')
    parser.add_argument('--check', action='store_true', help='只体检不写文件')
    args = parser.parse_args()

    for path in (args.pptx, args.template):
        if not Path(path).exists():
            parser.exit(2, f'文件不存在：{path}\n')

    deck = Presentation(args.pptx)
    template = Presentation(args.template)

    if not args.check:
        recolored, role_fixed = fix(deck, template)
        deck.save(args.out or args.pptx)
        print(f'已规范化字体：{args.out or args.pptx}')
        print(f'回填文字色 {recolored} 处，角色标签校正 {role_fixed} 处')

        # 重新读取落盘文件，报告最终状态
        deck = Presentation(args.out or args.pptx)

    template_role = template_role_styles(template)
    report = audit(deck, template_role)
    print('字体分布：西文 ' + ' / '.join(f'{k}:{v}' for k, v in report['latin'].items()) +
          '；中文 ' + ' / '.join(f'{k}:{v}' for k, v in report['ea'].items()))
    problems = []
    if report['mismatch']:
        for item in report['mismatch'][:10]:
            problems.append(f'P{item[0]:02d} shape {item[1]}：latin={item[2]} ea={item[3]}「{item[4]}」')
    if report['role']:
        for item in report['role'][:10]:
            problems.append(f'P{item[0]:02d} shape {item[1]}：角色标签「{item[2]}」底色 {item[3]}，模板为 {item[4]}')
    if problems:
        print('字体/配色问题：')
        print('\n'.join(problems))
        parser.exit(1, f'共 {len(report["mismatch"])} 处字体不一致、{len(report["role"])} 处角色标签配色不一致。\n')
    print('字体校验通过：全篇中文微软雅黑、西文 Arial，角色标签文字配色与模板一致。')


if __name__ == '__main__':
    main()
