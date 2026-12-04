"""校验人形机器人方案模板的固定页位与复用格式。

模板默认取技能自带 assets/，未打包的仓库内运行时回落 templates/；
页位缺失时给出可读错误而不是抛出异常，校验项数量与结论一并打印。
"""
from argparse import ArgumentParser
from pathlib import Path
import re
import sys

from pptx import Presentation
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE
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

PRODUCT_TITLE = '机器人本体选型与规格'
ROLES = ('人工保留', '机器人执行', '系统或设备')
FONT_LATIN = 'Arial'
FONT_EA = '微软雅黑'
ROLE_LABELS = {'机器人执行': '1677C8', '系统或设备': '475F7A', '人工保留': '9A5B00'}


def all_shapes(shapes):
    """递归遍历组合形状。"""
    for shape in shapes:
        yield shape
        if hasattr(shape, 'shapes'):
            yield from all_shapes(shape.shapes)


def template_text_colors(deck):
    colors = {}
    for index, slide in enumerate(deck.slides):
        for shape in all_shapes(slide.shapes):
            if not shape.has_text_frame:
                continue
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    rpr = run._r.find(qn('a:rPr'))
                    fill = rpr.find(qn('a:solidFill')) if rpr is not None else None
                    color = fill.find(qn('a:srgbClr')) if fill is not None else None
                    if color is not None:
                        colors[(index, shape.shape_id)] = color.get('val')
                        break
                if (index, shape.shape_id) in colors:
                    break
    return colors


def font_issues(deck, source=None):
    issues = []
    tpl_colors = template_text_colors(source) if source is not None else {}
    for number, slide in enumerate(deck.slides, 1):
        for shape in all_shapes(slide.shapes):
            frames = [shape.text_frame] if shape.has_text_frame else []
            if getattr(shape, 'has_table', False) and shape.has_table:
                frames += [cell.text_frame for row in shape.table.rows for cell in row.cells]
            for frame in frames:
                for paragraph in frame.paragraphs:
                    for run in paragraph.runs:
                        rpr = run._r.find(qn('a:rPr'))
                        if rpr is None:
                            issues.append((number, shape.shape_id, '文字片段缺少格式', run.text[:12]))
                            continue
                        latin = rpr.find(qn('a:latin'))
                        ea = rpr.find(qn('a:ea'))
                        cs = rpr.find(qn('a:cs'))
                        faces = tuple(el.get('typeface') if el is not None else None
                                      for el in (latin, ea, cs))
                        if faces != (FONT_LATIN, FONT_EA, FONT_EA):
                            issues.append((number, shape.shape_id, f'字体 {faces}', run.text[:12]))
                        want = tpl_colors.get((number - 1, shape.shape_id))
                        if want and want.upper() != '000000':
                            fill = rpr.find(qn('a:solidFill'))
                            color = fill.find(qn('a:srgbClr')) if fill is not None else None
                            if color is None:
                                issues.append((number, shape.shape_id,
                                               f'文字色丢失（模板为 {want}）', run.text[:12]))
            text = shape.text_frame.text.strip() if shape.has_text_frame else ''
            if text in ROLE_LABELS:
                run = next((run for paragraph in shape.text_frame.paragraphs
                            for run in paragraph.runs), None)
                fill = run._r.find(qn('a:rPr')).find(qn('a:solidFill')) if run is not None else None
                color = fill.find(qn('a:srgbClr')) if fill is not None else None
                if color is None or color.get('val') != ROLE_LABELS[text]:
                    issues.append((number, shape.shape_id,
                                   f'角色标签「{text}」文字色应为 {ROLE_LABELS[text]}',
                                   shape.text_frame.text[:12]))
    return issues


def text_shapes(slide):
    return [shape for shape in all_shapes(slide.shapes)
            if shape.has_text_frame and shape.text.strip()]


def named_slide(deck, title):
    for slide in deck.slides:
        if title in {shape.text for shape in text_shapes(slide)}:
            return slide
    return None


def rectangle(shape):
    return tuple(round(getattr(shape, field) / 12700, 1) for field in ('left', 'top', 'width', 'height'))


def run_size(shape):
    run = next(run for paragraph in shape.text_frame.paragraphs for run in paragraph.runs)
    return run.font.size


def signature(shape):
    return shape.text, rectangle(shape), run_size(shape)


def fill_color(shape):
    if shape.fill.type == MSO_FILL.SOLID and shape.fill.fore_color.type == MSO_COLOR_TYPE.RGB:
        return str(shape.fill.fore_color.rgb)
    return None


def bom_structure(deck):
    tables = [shape.table for slide in deck.slides
              if '本项目配置与报价参考' in {shape.text for shape in text_shapes(slide)}
              for shape in all_shapes(slide.shapes)
              if getattr(shape, 'has_table', False) and shape.has_table]
    return [
        ([cell.text for cell in table.rows[0].cells], [
            (row.cells[0].text, row.cells[1].text, row.cells[5 if table_index == 0 else 3].text)
            for row in list(table.rows)[1:]
        ])
        for table_index, table in enumerate(tables)
    ]


def table_size_profiles(deck):
    profiles = []
    for number, slide in enumerate(deck.slides, 1):
        for shape in all_shapes(slide.shapes):
            if not (getattr(shape, 'has_table', False) and shape.has_table):
                continue

            def sizes(row):
                found = set()
                for cell in row.cells:
                    for paragraph in cell.text_frame.paragraphs:
                        for run in paragraph.runs:
                            rpr = run._r.find(qn('a:rPr'))
                            size = rpr.get('sz') if rpr is not None else None
                            if size:
                                found.add(round(int(size) / 100, 1))
                return found

            rows = list(shape.table.rows)
            if rows:
                profiles.append((number, shape.shape_id, shape.name[:12],
                                 sizes(rows[0]),
                                 set().union(*(sizes(row) for row in rows[1:])) if len(rows) > 1 else set()))
    return profiles


def table_size_issues(deck, source=None):
    issues = []
    profiles = table_size_profiles(deck)
    source_profiles = table_size_profiles(source) if source is not None else []
    for index, (number, shape_id, name, header, body) in enumerate(profiles):
        if index < len(source_profiles):
            ref_header, ref_body = source_profiles[index][3], source_profiles[index][4]
            if header != ref_header:
                issues.append((number, shape_id, f'表头字号档位偏离模板 {sorted(header)} / {sorted(ref_header)}', name))
            if body != ref_body:
                issues.append((number, shape_id, f'正文格字号档位偏离模板 {sorted(body)} / {sorted(ref_body)}', name))
        else:
            if len(header) > 1:
                issues.append((number, shape_id, f'表头字号不统一 {sorted(header)}', name))
            if len(body) > 1:
                issues.append((number, shape_id, f'正文格字号不统一 {sorted(body)}', name))
    return issues


def check(template, output, cover, product_subtitle, template_timeline, template_scenes, standard_bom):
    source, deck = Presentation(str(template)), Presentation(str(output))
    errors, checks = [], []

    cover_texts = {shape.text for shape in text_shapes(deck.slides[0])}
    checks.append('封面')
    if cover not in cover_texts:
        errors.append(f'封面未逐字采用「{cover}」。当前封面文本：{" / ".join(sorted(cover_texts))[:120]}')

    checks.append('字体与文字色')
    issues = font_issues(deck, source)
    for item in issues[:8]:
        errors.append(f'P{item[0]:02d} shape {item[1]}：{item[2]}「{item[3]}」')

    checks.append('表格字号')
    for item in table_size_issues(deck, source)[:6]:
        errors.append(f'P{item[0]:02d} shape {item[1]}：{item[2]}')

    manual, robot = named_slide(deck, '工人动作拆解'), named_slide(deck, '机器人等效作业方案')
    robot_source = named_slide(source, '机器人等效作业方案')
    if manual is None or robot is None or robot_source is None:
        errors.append('缺少「工人动作拆解」或「机器人等效作业方案」页。')
    else:
        checks.append('动作编号')
        manual_actions = [shape.text.strip() for shape in text_shapes(manual)
                         if re.match(r'^\d{2}(?:\s+|$)', shape.text.strip())]
        robot_actions = [shape.text.strip() for shape in text_shapes(robot)
                        if re.match(r'^\d{2}(?:\s+|$)', shape.text.strip())]
        manual_numbers = [text.split()[0] for text in manual_actions]
        robot_numbers = [text.split()[0] for text in robot_actions]
        if not manual_numbers or manual_numbers != robot_numbers:
            errors.append('工人动作和机器人等效动作的名称、编号或顺序不一致。')

        checks.append('角色标签')
        styles = [(shape.text, fill_color(shape), rectangle(shape)[2:], run_size(shape))
                  for shape in text_shapes(robot_source) if shape.text in ROLES]
        role_labels = [shape for shape in text_shapes(robot) if shape.text in ROLES]
        if not role_labels:
            errors.append('机器人等效作业页缺少模板角色标签。')
        if len(role_labels) != len(styles):
            errors.append(f'角色标签数量与模板不一致（输出 {len(role_labels)} / 模板 {len(styles)}）。')
        for shape, style in zip(role_labels, styles):
            expected = (style[0], style[1], style[2], style[3])
            actual = (shape.text, fill_color(shape), rectangle(shape)[2:], run_size(shape))
            if actual != expected:
                errors.append(f'角色标签「{shape.text}」的文字或格式与模板不一致。')

    if template_timeline:
        checks.append('阶段时间轴')
        title = '小步试点，分阶段闭环交付'
        source_timeline, timeline = named_slide(source, title), named_slide(deck, title)
        if source_timeline is None or timeline is None:
            errors.append('缺少「小步试点，分阶段闭环交付」时间轴页。')
        else:
            periods = [signature(shape) for shape in text_shapes(source_timeline)
                       if re.fullmatch(r'\d+–\d+ 周', shape.text)]
            timeline_text = text_shapes(timeline)
            if len(periods) != 5 or not set(periods) <= {signature(shape) for shape in timeline_text}:
                errors.append('缺排期时须沿用模板五个阶段周次及其样式。')
            if not any('计划参考' in shape.text for shape in timeline_text):
                errors.append('模板周次须标为计划参考。')

    checks.append('本体组页位')
    groups = [[slide for slide in item.slides if PRODUCT_TITLE in {shape.text for shape in text_shapes(slide)}]
              for item in (source, deck)]
    if any(len(group) < 3 for group in groups):
        errors.append('缺少本体规格、应用示例或适配评估页。')
        return errors, checks

    checks.append('规格页副标题')
    source_specs, source_scenes = groups[0][:2]
    specs, scenes = groups[1][:2]
    old_subtitle = next((shape for shape in text_shapes(source_specs) if 'Cruzr S2' in shape.text), None)
    if old_subtitle is None:
        errors.append('模板规格页未找到型号副标题，确认模板是否为 PPMT 1.0。')
    else:
        expected = (product_subtitle or old_subtitle.text, rectangle(old_subtitle), run_size(old_subtitle))
        if expected not in {signature(shape) for shape in text_shapes(specs)}:
            errors.append('本体规格页副标题应保留正式型号和产品类型的模板格式。')

    checks.append('场景页标题与图注')
    if not {signature(shape) for shape in text_shapes(source_scenes)} <= {signature(shape) for shape in text_shapes(scenes)}:
        errors.append('场景页缺少模板主副标题或对应图注，或其位置、字号有变化。')

    if template_scenes:
        checks.append('场景图原图')
        source_images = [shape for shape in all_shapes(source_scenes.shapes)
                         if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
        scene_images = [shape for shape in all_shapes(scenes.shapes)
                        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
        if [(rectangle(shape), shape.image.sha1) for shape in source_images] != [
            (rectangle(shape), shape.image.sha1) for shape in scene_images
        ]:
            errors.append('模板工业应用场景图发生替换、缺失或移位。')

    if standard_bom:
        checks.append('BOM 结构与编号')
        reference_bom, output_bom = bom_structure(source), bom_structure(deck)
        if len(reference_bom) != 2 or output_bom != reference_bom:
            errors.append('配置与报价表头、标准项目名称、顺序或单位与模板不一致。')
        else:
            software_rows = output_bom[1][1]
            software_start = next((i for i, row in enumerate(software_rows) if row[0] == '三、软件'), None)
            if software_start is None or [row[1] for row in software_rows[software_start + 1:software_start + 3]] != ['软件和场景开发', '']:
                errors.append('软件组仅保留「软件和场景开发」。')
            numbers = [number for _, rows in output_bom for number, _, _ in rows if number.isdigit()]
            if numbers != [f'{i:02}' for i in range(1, len(numbers) + 1)]:
                errors.append('配置及报价的标准项目编号须跨页连续。')
    return errors, checks


def main():
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('--template', default=str(DEFAULT_TEMPLATE), help='模板 PPTX，默认取技能自带资产')
    parser.add_argument('--output', required=True, help='待校验的评审稿 PPTX')
    parser.add_argument('--cover', required=True, help='封面应逐字出现的客户名与项目行')
    parser.add_argument('--product-subtitle', help='已确认更换本体时填完整正式型号和产品类型')
    parser.add_argument('--template-timeline', action='store_true')
    parser.add_argument('--template-scenes', action='store_true')
    parser.add_argument('--standard-bom', action='store_true')
    args = parser.parse_args()

    for path in (args.template, args.output):
        if not Path(path).exists():
            parser.exit(2, f'文件不存在：{path}\n')
    try:
        errors, checks = check(args.template, args.output, args.cover, args.product_subtitle,
                               args.template_timeline, args.template_scenes, args.standard_bom)
    except Exception as exc:
        parser.exit(2, f'校验无法完成：{type(exc).__name__}: {exc}\n'
                       '确认 --template 与 --output 是同一套模板生成的 PPTX，且文件可正常打开。\n')

    print('已检查：' + '、'.join(checks))
    if errors:
        parser.exit(1, '\n'.join(errors) + '\n')
    print('人形机器人方案模板固定页位校验通过。')


if __name__ == '__main__':
    main()
