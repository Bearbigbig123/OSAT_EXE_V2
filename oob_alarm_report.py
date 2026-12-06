"""Editable OOB alarm decks built from the completed analysis, without reclassification."""
import json
import textwrap
from pathlib import Path


OOB_LABELS = {
    'HL_P95_shift': 'P95 Shift', 'HL_P50_shift': 'P50 Shift', 'HL_P05_shift': 'P05 Shift',
    'HL_sticking_shift': 'Sticking Shift', 'HL_trending': 'Trending',
    'HL_high_OOC': 'High OOC: >5% and at least 2 points',
    'HL_OOS': 'OOS: outside specification', 'HL_3O7D': '3 OOC points in analysis period',
    'HL_by_tool_shift': 'By Tool P05/P50/P95 Shift',
    'HL_category_LT_shift': 'Category LT Shift', 'HL_record_high_low': 'Record High / Low',
}
WE_LABELS = {
    'WE1': 'Point above UCL', 'WE5': 'Point below LCL',
    'WE2': '2 of 3 points above upper 2 sigma', 'WE6': '2 of 3 points below lower 2 sigma',
    'WE3': '4 of 5 points above upper 1 sigma', 'WE7': '4 of 5 points below lower 1 sigma',
    'WE4': '8 points above Target', 'WE8': '8 points below Target',
    'WE9': '15 points within +/-1 sigma (excluding constant values)',
    'WE10': '8 points outside +/-1 sigma',
    'CU1': '7 strictly increasing points', 'CU2': '7 strictly decreasing points',
}


def tokens(value):
    text = str(value or '').strip()
    return [] if text.lower() in ('', 'n/a', 'nan', 'none', 'no_highlight') else [v.strip() for v in text.split(',') if v.strip()]


def alarm_items(result):
    keys = tokens(result.get('OOB_Rule'))
    keys += [key for key in OOB_LABELS if result.get(key) == 'HIGHLIGHT' and key not in keys]
    items = [(key, OOB_LABELS.get(key, key)) for key in keys]
    items += [(key, f'{key}: {WE_LABELS.get(key, key)}') for key in tokens(result.get('WE_Rule'))]
    if float(result.get('oos_cnt', 0) or 0) > 0 and 'HL_OOS' not in keys:
        items.append(('HL_OOS', OOB_LABELS['HL_OOS']))
    if float(result.get('ooc_cnt', 0) or 0) > 0:
        items.append(('OOC', 'OOC: outside control limits'))
    return items


def alarm_evidence(result):
    """Use recorded findings; a distribution alarm is not assigned to an invented point."""
    lines = [label for _, label in alarm_items(result)]
    if any(key == 'HL_record_high_low' for key, _ in alarm_items(result)):
        lines.append('Record: ' + str(result.get('record_high_low_display', 'N/A')))
    if any(key == 'HL_by_tool_shift' for key, _ in alarm_items(result)):
        try:
            tools = json.loads(result.get('by_tool_median_shift_all_tools_json') or '[]')
        except (ValueError, TypeError):
            tools = []
        for tool in tools:
            if tool.get('highlight'):
                details = ', '.join(
                    f'{p.upper()}: K={tool.get(p + "_k", "N/A")}, diff={tool.get(p + "_diff", "N/A")}'
                    for p in ('p95', 'p50', 'p05') if tool.get(p + '_shift') == 'HIGHLIGHT'
                )
                lines.append(f"Tool {tool.get('tool')}: {details or tool.get('triggered_rules', 'Shift')}")
        if not tools:
            lines.append('Tool findings: ' + str(result.get('by_tool_median_shift_display', 'N/A')))
    return lines


def point_evidence(result, rule_checker=None):
    import pandas as pd
    raw = result.get('raw_df')
    if raw is None or raw.empty or not {'point_time', 'point_val'}.issubset(raw.columns):
        return []
    frame = raw.copy()
    frame['point_time'] = pd.to_datetime(frame['point_time'], errors='coerce')
    frame['point_val'] = pd.to_numeric(frame['point_val'], errors='coerce')
    frame = frame.dropna(subset=['point_time', 'point_val']).sort_values('point_time', kind='stable').reset_index(drop=True)
    start, end = pd.to_datetime(result.get('weekly_start_date')), pd.to_datetime(result.get('weekly_end_date'))
    if pd.isna(start) or pd.isna(end):
        return []
    active_we = set(tokens(result.get('WE_Rule')))
    lines = []
    characteristic = str(result.get('Characteristics', 'Nominal')).lower()
    for index, row in frame.iterrows():
        if not start <= row['point_time'] <= end:
            continue
        reasons = []
        for key, high, spec in [('UCL', True, False), ('LCL', False, False), ('USL', True, True), ('LSL', False, True)]:
            if spec and ((high and characteristic == 'bigger') or (not high and characteristic == 'smaller')):
                continue
            limit = pd.to_numeric(result.get(key), errors='coerce')
            if pd.notna(limit) and (row['point_val'] > limit if high else row['point_val'] < limit):
                reasons.append(f"{'OOS' if spec else 'OOC'}: {'>' if high else '<'} {key}={limit:g}")
        if active_we and rule_checker and result.get('chart_info') is not None:
            hits = rule_checker(frame.iloc[max(0, index - 14):index + 1].copy(), result['chart_info'])
            reasons += [key for key, hit in hits.items() if hit and key in active_we]
        if reasons:
            tool = row.get('Matching', row.get('ByTool', ''))
            lines.append(f"{row['point_time']:%m/%d %H:%M} | {tool} | value={row['point_val']:g} | " + '; '.join(reasons))
    return lines


def export_oob_alarm_ppt(results, output_path, ensure_images=None, progress=None, rule_checker=None):
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR
    from PIL import Image

    selected = [(r, alarm_items(r)) for r in results if alarm_items(r)]
    if not selected:
        return None
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.333), Inches(7.5)
    navy, muted, red, white, pale = '21354E', '657C96', 'BD4548', 'FFFFFF', 'F4F7FB'

    def rect(slide, x, y, w, h, color):
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(color)
        shape.line.fill.background()
        return shape

    def text(slide, value, x, y, w, h, size=11, color=navy, bold=False):
        shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        frame = shape.text_frame
        frame.word_wrap = True
        frame.margin_left = frame.margin_right = Inches(0.04)
        frame.margin_top = frame.margin_bottom = 0
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        frame.text = str(value)
        for paragraph in frame.paragraphs:
            paragraph.font.name = 'Microsoft JhengHei'
            paragraph.font.size = Pt(size)
            paragraph.font.bold = bold
            paragraph.font.color.rgb = RGBColor.from_string(color)
        return shape

    def slide_base(title, subtitle, detail=False):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor.from_string(pale)
        if not detail:
            rect(slide, 0, 0, 2.15, 7.5, '14293C')
            text(slide, 'OOB / SPC', 0.23, 0.35, 1.7, 0.4, 19, white, True)
            text(slide, 'PERFORMANCE REVIEW', 0.23, 0.85, 1.75, 0.25, 8, '95ACC3')
            text(slide, 'ALARM REPORT\n\nSummary\n\nChart Findings', 0.23, 1.7, 1.75, 2.2, 12, white)
        left, width = (0.35, 12.6) if detail else (2.55, 10.35)
        rect(slide, left, 0.55, width, 0.06, red)
        text(slide, title, left, 0.85, width, 0.6, 23, navy, True)
        text(slide, subtitle, left, 1.48, width, 0.55, 10, muted)
        text(slide, f'OOB / SPC REVIEW  |  {len(deck.slides)}', 10.1, 7.13, 2.8, 0.2, 8, muted)
        return slide

    overview = slide_base('OOB Alarm Summary',
                          f'{len(selected)} charts with findings / {len(results)} analyzed charts. A chart can appear in multiple categories.')
    categories = [
        ('OOS / Specification', lambda keys: 'HL_OOS' in keys),
        ('OOC / Control Limits', lambda keys: bool(keys & {'OOC', 'HL_high_OOC', 'HL_3O7D'})),
        ('WE / Trend Rules', lambda keys: any(k.startswith(('WE', 'CU')) for k in keys)),
        ('P95 / P50 / P05 Shift', lambda keys: bool(keys & {'HL_P95_shift', 'HL_P50_shift', 'HL_P05_shift'})),
        ('Sticking / Trending / Category / Record', lambda keys: bool(keys & {'HL_sticking_shift', 'HL_trending', 'HL_category_LT_shift', 'HL_record_high_low'})),
        ('By Tool Shift', lambda keys: 'HL_by_tool_shift' in keys),
    ]
    for i, (label, belongs) in enumerate(categories):
        x, y = 2.55 + (i % 3) * 3.5, 2.5 + (i // 3) * 1.9
        rect(overview, x, y, 3.3, 1.6, white)
        rect(overview, x, y, 0.06, 1.6, red)
        text(overview, label, x + 0.18, y + 0.14, 2.95, 0.5, 11, muted, True)
        count = sum(belongs({key for key, _ in items}) for _, items in selected)
        text(overview, count, x + 0.18, y + 0.65, 1.3, 0.6, 30, red, True)
        text(overview, 'CHARTS', x + 1.5, y + 0.9, 1.4, 0.25, 10, muted)

    def picture(slide, path, x, y, w, h):
        if not path or not Path(str(path)).is_file():
            text(slide, 'SPC image unavailable', x, y, w, h, 14, muted)
            return
        with Image.open(path) as img:
            iw, ih = img.size
        scale = min(w / iw, h / ih)
        width, height = iw * scale, ih * scale
        slide.shapes.add_picture(str(path), Inches(x + (w - width) / 2), Inches(y + (h - height) / 2),
                                 width=Inches(width), height=Inches(height))

    for index, (result, items) in enumerate(selected):
        if progress and progress(index, len(selected)) is False:
            return None
        if ensure_images:
            ensure_images(result)
        evidence = [part for line in alarm_evidence(result) + point_evidence(result, rule_checker)
                    for part in textwrap.wrap(str(line), width=65, break_long_words=True)]
        chunks = [evidence[i:i + 6] for i in range(0, len(evidence), 6)]
        for part, lines in enumerate(chunks, 1):
            if progress and progress(index, len(selected)) is False:
                return None
            name = f"{result.get('group_name', 'N/A')} / {result.get('chart_name', 'N/A')}"
            slide = slide_base(name, f"Weekly: {result.get('weekly_start_date', 'N/A')} - {result.get('weekly_end_date', 'N/A')} | Findings {part}/{len(chunks)}\nBaseline: {result.get('baseline_start_date', 'N/A')} - {result.get('baseline_end_date', 'N/A')}", detail=True)
            charts = [
                ('chart_path', 'FULL SPC', 0.35, 2.12),
                ('weekly_chart_path', 'WEEKLY SPC', 4.99, 2.12),
                ('by_tool_color_path', 'BY TOOL / COLOR', 0.35, 4.52),
                ('by_tool_group_path', 'BY TOOL / GROUPING', 4.99, 4.52),
            ]
            for key, title, x, y in charts:
                rect(slide, x, y, 4.44, 2.27, white)
                text(slide, title, x + 0.1, y + 0.04, 4.24, 0.22, 9, muted, True)
                picture(slide, result.get(key), x + 0.04, y + 0.3, 4.36, 1.93)
            rect(slide, 9.63, 2.12, 3.32, 4.67, white)
            text(slide, f"TRIGGERED ALARMS ({len(items)})", 9.77, 2.22, 3.04, 0.3, 11, red, True)
            for row, line in enumerate(lines):
                text(slide, line, 9.77, 2.65 + row * 0.5, 3.04, 0.48, 9, navy, True)
            limits = ' | '.join(f'{key}={result.get(key, "N/A")}' for key in ('LCL', 'UCL', 'LSL', 'USL'))
            text(slide, f"N={result.get('data_cnt', 'N/A')} | OOC={result.get('ooc_cnt', 0)} | OOS={result.get('oos_cnt', 0)}\n{limits}",
                 9.77, 5.83, 3.04, 0.8, 9, muted)
    if progress and progress(len(selected), len(selected)) is False:
        return None
    deck.save(str(output_path))
    return str(output_path)
