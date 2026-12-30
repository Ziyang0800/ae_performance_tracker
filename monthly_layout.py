"""Presentation styling for the monthly report. All amounts come from the report engine."""
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import re

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from lxml import etree
from pptx.oxml.ns import nsdecls, qn

from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import (XL_CHART_TYPE, XL_DATA_LABEL_POSITION, XL_LEGEND_POSITION,
                             XL_MARKER_STYLE, XL_TICK_LABEL_POSITION, XL_TICK_MARK)
from pptx.enum.dml import MSO_FILL, MSO_LINE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# Keysight June 2026 black theme. Keep the original Pentrac mark as a native picture.
ROOT = Path(__file__).resolve().parent
WHITE, ACCENT, CYAN, MUTED, RULE, SHADE, BLACK, PASS, FAIL, RED, GOLD, VIOLET, HEADER = (
    RGBColor.from_string(code) for code in (
        'FFFFFF', 'E90029', '63B1BC', 'D6D7D8', '505154', '272727', '191919',
        '103B30', '52202A', 'FF6177', 'F2A900', '9B26B6', '363636'))
# The quarterly report still uses the original black template colours above.
BACKGROUND, PANEL, SECONDARY, BORDER, INK, LABEL, BRAND, AQUA, MINT, CORAL, AMBER, BLUE, PURPLE = (
    RGBColor.from_string(code) for code in (
        '0D1117', '19232D', '222F3B', '40505D', 'F5F7FA', 'B7C4CE', 'F2354F',
        '56C6D5', 'A9F1D7', 'F5A6B0', 'F3BD57', '6C9CE3', 'C58AD9'))
WORK, OFF, LEAVE, MEDICAL, HOLIDAY, TOTAL, MISSED = (
    RGBColor.from_string(code) for code in (
        '1F6B57', '2C3944', '513C49', '654A30', '654A30', '173F41', '442B39'))
DAY_HEADER, WEEKEND_HEADER, PH_HEADER, BAND, ZERO, SEPARATOR = (
    RGBColor.from_string(code) for code in (
        '285A73', '46576B', '8A652D', '243340', 'FF5A65', '607D8B'))
TITLE = 'Cal Lab NKW Performance Review'
SERIES = (AQUA, BLUE, AMBER, PURPLE, BRAND, MINT)
FONT = 'Aptos'


def presentation():
    return Presentation(str(ROOT / 'templates' / 'monthly_black.pptx'))


def add_pentrac(slide, x, y, width):
    # PowerPoint crops the original Grey Wave artwork to its unmodified 96 x 57 logo.
    image = slide.shapes.add_picture(str(ROOT / 'Grey Wave.png'), Inches(x), Inches(y),
                                     Inches(width), Inches(width * 57 / 96))
    image.name = 'Pentrac Itron'
    image.crop_left, image.crop_right = 49 / 1414, 1 - 145 / 1414
    image.crop_top, image.crop_bottom = 39 / 796, 1 - 96 / 796


def lab_pi_target(conn):
    row = conn.execute("SELECT target_value FROM kpi_configs WHERE kpi_key='pi'").fetchone()
    return float(row[0]) if row and row[0] is not None else 3.1


def label(slide, x, y, w, h, value, size=14, color=WHITE, bold=False, align=PP_ALIGN.LEFT):
    frame = slide.shapes.add_textbox(*map(Inches, (x, y, w, h))).text_frame
    frame.margin_top = frame.margin_bottom = frame.margin_left = frame.margin_right = 0
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.word_wrap = True
    p = frame.paragraphs[0]
    p.text, p.alignment = str(value), align
    p.font.name, p.font.size, p.font.bold, p.font.color.rgb = FONT, Pt(size), bold, color


def page(prs, period, section, title, subtitle=None):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    add_pentrac(slide, .43, .34, 1.16)
    label(slide, 1.8, .25, 6.65, .26, section.upper(), 12, RED, True)
    label(slide, 8.6, .25, 4.3, .26, period, 12, MUTED, True, PP_ALIGN.RIGHT)
    label(slide, 1.8, .55, 11.14, .53, title, 24 if len(title) < 54 else 19, WHITE, True)
    label(slide, 11.8, 7.04, .65, .22, len(prs.slides), 9, MUTED, False, PP_ALIGN.RIGHT)
    if subtitle:
        label(slide, .42, 1.12, 12.5, .37, subtitle, 14, MUTED)
    return slide


def cover(prs, station, month, year, quarter):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    add_pentrac(slide, 11.36, .27, 1.14)
    label(slide, .91, 3.63, 9.05, 1.55, TITLE,
          44 if not station else 34 if len(station) < 20 else 28, WHITE, True)
    label(slide, .93, 5.22, 6.0, .55, f'{month} {year}    /    {quarter}', 21, RED, True)
    label(slide, .93, 5.8, 2.0, .4, 'Pentrac Itron', 16, WHITE)


def chart_at(slide, kind, box, data, *, legend=False):
    chart = slide.shapes.add_chart(kind, *map(Inches, box), data).chart
    chart.has_title = False
    chart.has_legend = legend
    chart.font.name, chart.font.size, chart.font.color.rgb = 'Arial', Pt(11), MUTED
    if legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = True
        chart.legend.font.size = Pt(10)
    for axis in (chart.category_axis, chart.value_axis):
        axis.major_tick_mark = axis.minor_tick_mark = XL_TICK_MARK.NONE
        axis.format.line.fill.background()
        axis.has_major_gridlines = False
    return chart


def columns(slide, box, categories, series, colors=SERIES, *, legend=False, labels=False):
    data = CategoryChartData()
    data.categories = categories
    for name, values in series:
        data.add_series(name, values)
    kind = XL_CHART_TYPE.COLUMN_STACKED if len(series) > 1 else XL_CHART_TYPE.COLUMN_CLUSTERED
    chart = chart_at(slide, kind, box, data, legend=legend)
    chart.value_axis.minimum_scale = 0
    chart.value_axis.has_major_gridlines = True
    chart.value_axis.major_gridlines.format.line.color.rgb = RULE
    if max(sum(day) for day in zip(*(values for _, values in series))) < 8:
        chart.value_axis.major_unit = 1
    chart.plots[0].gap_width = 65
    for i, s in enumerate(chart.series):
        s.format.fill.solid()
        s.format.fill.fore_color.rgb = colors[i % len(colors)]
    if labels:
        chart.plots[0].has_data_labels = True
        dl = chart.plots[0].data_labels
        dl.position = XL_DATA_LABEL_POSITION.OUTSIDE_END
        dl.font.size, dl.font.bold, dl.font.color.rgb = Pt(13), True, WHITE
    return chart


def station_charts(slide, top, days, people, matrix, previous, current, prev_label, cur_label):
    height = 6.88 - top
    label(slide, .4, top, 8, .32, 'Daily output', 16, WHITE, True)
    chart = columns(slide, (.27, top + .38, 8.28, height - .38),
                    [f'{day:02d}' for day in range(1, days + 1)],
                    [(name, matrix[name]['output']) for name in people], legend=len(people) > 1)
    chart.category_axis.tick_labels.font.size = Pt(10)
    if len(people) == 1:
        label(slide, 8.86, top, 4.1, .32, 'Output by month', 16, WHITE, True)
        chart = columns(slide, (8.75, top + .38, 4.25, height - .38),
                        [prev_label, cur_label], [('Output', [previous, current])], labels=True)
        point = chart.series[0].points[0]
        point.format.fill.solid()
        point.format.fill.fore_color.rgb = BLUE
        chart.value_axis.maximum_scale = max(1, previous, current) * 1.35
    else:
        label(slide, 8.86, top, 4.1, .32, 'Output by AE', 16, WHITE, True)
        data = CategoryChartData()
        names = sorted(people, key=people.get)
        data.categories = names
        data.add_series('Units', [people[n] for n in names])
        bar = chart_at(slide, XL_CHART_TYPE.BAR_CLUSTERED, (8.64, top + .38, 4.45, height - .38), data)
        bar.value_axis.minimum_scale = 0
        bar.value_axis.maximum_scale = max(1, *people.values()) * 1.28
        bar.value_axis.visible = False
        bar.plots[0].has_data_labels = True
        bar.plots[0].data_labels.position = XL_DATA_LABEL_POSITION.OUTSIDE_END
        for point, name in zip(bar.series[0].points, names):
            point.format.fill.solid()
            point.format.fill.fore_color.rgb = SERIES[list(people).index(name) % len(SERIES)]


def station_comparison(prs, period, records, target):
    """Use separate native charts with a shared row order and independent units."""
    max_units = max(1, *(row['units'] for row in records))
    scale = max(1, target, *(row['pi'] for row in records)) * 1.25
    for start in range(0, len(records), 9):
        rows = records[start:start + 9]
        suffix = f'  ·  {start // 9 + 1}' if len(records) > 9 else ''
        slide = page(prs, period, 'Station performance' + suffix, 'Output and productivity by station')
        label(slide, .46, 1.38, 7.0, .4, 'Units calibrated', 17, WHITE, True)
        label(slide, 7.75, 1.38, 5.15, .4, f'P.I.     /     Lab target {target:g}', 17, CYAN, True)
        h = min(4.96, .7 * len(rows) + .36)
        data = CategoryChartData()
        data.categories = [r['name'] for r in reversed(rows)]
        data.add_series('Output', [r['units'] for r in reversed(rows)])
        bar = chart_at(slide, XL_CHART_TYPE.BAR_CLUSTERED, (.32, 1.88, 7.12, h), data)
        bar.value_axis.visible = False
        bar.value_axis.minimum_scale, bar.value_axis.maximum_scale = 0, max_units * 1.22
        bar.category_axis.tick_labels.font.size = Pt(13)
        bar.series[0].format.fill.solid()
        bar.series[0].format.fill.fore_color.rgb = BLUE
        bar.plots[0].has_data_labels = True
        labels = bar.plots[0].data_labels
        labels.position = XL_DATA_LABEL_POSITION.OUTSIDE_END
        labels.font.bold, labels.font.size, labels.font.color.rgb = True, Pt(13), WHITE

        data = XyChartData()
        actual = data.add_series('Station P.I.')
        for i, row in enumerate(reversed(rows)):
            actual.add_data_point(row['pi'], i + .5)
        reference = data.add_series('Lab P.I. target')
        reference.add_data_point(target, 0)
        reference.add_data_point(target, len(rows))
        plot = chart_at(slide, XL_CHART_TYPE.XY_SCATTER_LINES, (7.66, 1.88, 5.28, h), data)
        for axis, end in [(plot.category_axis, scale), (plot.value_axis, len(rows))]:
            axis.minimum_scale, axis.maximum_scale = 0, end
            axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
        series = plot.series[0]
        series.format.line.fill.background()
        series.marker.style, series.marker.size = XL_MARKER_STYLE.CIRCLE, 10
        series.marker.format.fill.solid()
        series.marker.format.fill.fore_color.rgb = CYAN
        series.marker.format.line.color.rgb = CYAN
        for i, row in enumerate(reversed(rows)):
            point = series.points[i].data_label
            point.position = (XL_DATA_LABEL_POSITION.LEFT if 0 < target - row['pi'] < .12 * scale and row['pi'] > .12 * scale
                              else XL_DATA_LABEL_POSITION.RIGHT)
            p = point.text_frame.paragraphs[0]
            p.text = f"{row['pi']:.1f}"
            p.runs[0].font.size, p.runs[0].font.bold, p.runs[0].font.color.rgb = Pt(13), True, WHITE
        plot.series[1].marker.style = XL_MARKER_STYLE.NONE
        line = plot.series[1].format.line
        line.color.rgb, line.width, line.dash_style = GOLD, Pt(1.5), MSO_LINE.DASH


def quality(prs, period, months, rates, coc, reports, other):
    mistakes = [sum(v) for v in zip(coc, reports, other)]
    acceptance = 'N/A' if rates[-1] is None else f'{rates[-1]:.1f}%'
    summary = f"Acceptance {acceptance}    /    Mistakes went from {mistakes[-2]} to {mistakes[-1]}"
    slide = page(prs, period, 'Quality index', summary,
                 f'{months[-2]} to {months[-1]}     ·     COC issues {coc[-2]} to {coc[-1]}     ·     Measurement reports {reports[-2]} to {reports[-1]}     ·     Other {other[-2]} to {other[-1]}')
    label(slide, .43, 1.68, 12.2, .36, 'Acceptance rate     /     Target 98%', 16, CYAN, True)
    data = CategoryChartData()
    data.categories = months
    data.add_series('Acceptance rate', rates)
    data.add_series('Target', [98.0] * len(months))
    chart = chart_at(slide, XL_CHART_TYPE.LINE_MARKERS, (.4, 2.06, 12.5, 1.98), data)
    low = min([97] + [int(v) - 1 for v in rates if v is not None])
    chart.value_axis.minimum_scale = low
    chart.value_axis.major_unit = max(1, (100 - low) // 4)
    chart.value_axis.maximum_scale = 100
    chart.value_axis.tick_labels.number_format = '0"%"'
    chart.series[0].format.line.color.rgb = ACCENT
    chart.series[0].format.line.width = Pt(3)
    chart.series[0].marker.style = XL_MARKER_STYLE.CIRCLE
    chart.series[0].marker.size = 6
    chart.series[0].marker.format.fill.solid()
    chart.series[0].marker.format.fill.fore_color.rgb = ACCENT
    chart.series[0].marker.format.line.color.rgb = ACCENT
    chart.series[1].marker.style = XL_MARKER_STYLE.NONE
    line = chart.series[1].format.line
    line.color.rgb, line.dash_style, line.width = GOLD, MSO_LINE.DASH, Pt(1.4)
    label(slide, .43, 4.16, 4.25, .32, 'Mistakes by type', 16, WHITE, True)
    columns(slide, (.4, 4.46, 12.5, 2.41), months,
            [('COC issue', coc), ('Measurement report', reports), ('Other', other)],
            colors=(AQUA, AMBER, PURPLE), legend=True)


def style_theme(prs):
    part = prs.slide_master.part.part_related_by(RT.THEME)
    theme = parse_xml(part.blob)
    for latin in theme.iter(qn('a:latin')):
        latin.set('typeface', FONT)
    scheme = next(theme.iter(qn('a:clrScheme')))
    for role, color in zip(('dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3',
                            'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'),
                           (BACKGROUND, INK, PANEL, LABEL, *SERIES, AQUA, PURPLE)):
        node = scheme.find(qn('a:' + role))
        node[0] = parse_xml(f'<a:srgbClr {nsdecls("a")} val="{color}"/>')
    part.blob = etree.tostring(theme, encoding='UTF-8', xml_declaration=True, standalone=True)


def _fill(fill, color):
    fill.solid()
    fill.fore_color.rgb = color


def _type(frame, color):
    for paragraph in frame.paragraphs:
        for item in (paragraph, *paragraph.runs):
            item.font.name = FONT
            item.font.color.rgb = color


def _panel(slide, name, x, y, w, h, accent=None):
    """Insert editable backgrounds behind content, retaining the original reading order."""
    def add(kind, left, top, width, height, color):
        shape = slide.shapes.add_shape(kind, left, top, width, height)
        shape.name = name
        _fill(shape.fill, color)
        shape.shadow.inherit = False
        slide.shapes._spTree.insert(2, shape._element)
        return shape

    if accent:
        strip = add(MSO_SHAPE.RECTANGLE, x + Inches(.035), y + Inches(.11),
                    Inches(.04), h - Inches(.22), accent)
        strip.line.fill.background()
    panel = add(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, PANEL)
    panel.adjustments[0] = .035
    panel.line.color.rgb, panel.line.width = BORDER, Pt(.65)


def _card(slide, group, left, color):
    x, y = Inches(left), Inches(1.31)
    _panel(slide, 'KPI panel', x, y, Inches(4.02), Inches(1.76), color)
    for box, ink in zip(group, (LABEL, INK, color)):
        box.left, box.width = x + Inches(.21), Inches(3.73)
        _fill(box.fill, PANEL)
        _type(box.text_frame, ink)


def attendance_fill(code, working):
    status = code.strip().upper().split('-')[0]
    return {'AL': LEAVE, 'MC': MEDICAL, 'PH': HOLIDAY}.get(status, WORK if working(code) else OFF)


def _delta_color(value):
    change = value.strip().strip('()')
    if len(change) > 1 and change[0] in '+-':
        return MINT if change[0] == '+' else CORAL
    return INK


def _run(paragraph, text, color, bold):
    run = paragraph.add_run()
    run.text = text
    run.font.name, run.font.bold, run.font.color.rgb = FONT, bold, color


def _staff_changes(frame):
    for p in frame.paragraphs:
        keyword, _, names = p.text.partition(' ')
        if keyword in ('Joined', 'Departed'):
            p.clear()
            props = p._p.get_or_add_pPr()
            props.insert_element_before(parse_xml(
                f'<a:tabLst {nsdecls("a")}><a:tab pos="{Inches(.93)}" algn="l"/></a:tabLst>'),
                'a:defRPr', 'a:extLst')
            _run(p, keyword, MINT if keyword == 'Joined' else CORAL, True)
            _run(p, '\t' + names.lstrip(), INK, False)


def _station_summary(box):
    _fill(box.fill, SECONDARY)
    box.text_frame.margin_left = Inches(.09)
    p = box.text_frame.paragraphs[0]
    parts = re.split(r'(Station output|Station P\.I\.|\([^)]*\)|Compared with .+|\d+(?:\.\d+)?)', p.text)
    p.clear()
    for part in filter(None, parts):
        emphasis = part.startswith(('Station ', '(')) or part[0].isdigit()
        _run(p, part, _delta_color(part) if emphasis else LABEL, emphasis)


def _style_table(table, section, working, holidays):
    # Suppress PowerPoint's inherited bright grid and leave explicit cell borders in control.
    style = table._tbl.tblPr.find(qn('a:tableStyleId'))
    if style is not None:
        style.text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
    daily = section.startswith('STATION DETAIL')
    summary = section == 'EXECUTIVE SUMMARY'
    if daily:
        weekends = {c for c in range(2, len(table.columns)) if table.cell(0, c).text in ('SAT', 'SUN')}
        # Keep the unrounded value for the output row, including fractional shifts.
        hours = {(r, c): table.cell(r, c).text.strip()
                 for r in range(2, len(table.rows), 2) for c in range(2, len(table.columns))}
        holidays = holidays | {c - 1 for (_, c), raw in hours.items() if raw.upper() == 'PH'}
    for r, row in enumerate(table.rows):
        for c, cell in enumerate(row.cells):
            bg, fg = (PANEL if r % 2 else SECONDARY), INK
            bold = None
            if r < 2 and daily:
                bg = PH_HEADER if c - 1 in holidays else WEEKEND_HEADER if c in weekends else DAY_HEADER
                fg, bold = WHITE, True
            elif (section == 'OPERATIONS' and r < 2) or (section.startswith('APPENDIX') and not r):
                bg, fg, bold = DAY_HEADER, WHITE, True
            elif not r:
                bg = SECONDARY
            elif daily:
                bg = PANEL if (r - 2) // 2 % 2 == 0 else BAND
                if c >= 2:
                    raw = hours[r - r % 2, c]
                    number = Decimal(raw) if re.fullmatch(r'[+-]?(?:\d+\.?\d*|\.\d+)', raw) else None
                    if c - 1 in holidays:
                        bg = HOLIDAY
                    elif c in weekends:
                        bg = OFF
                    if number is None and raw.upper() not in ('', '-', 'PH'):
                        bg = attendance_fill(raw, working)
                    if r % 2:
                        bold = number is not None and number > 0 and cell.text.strip() == '0'
                        if bold:
                            fg = ZERO
                    elif number is not None:
                        cell.text_frame.paragraphs[0].text = str(number.quantize(Decimal('1'), rounding=ROUND_HALF_UP))
            elif summary:
                if table.cell(r, 0).text == 'Total':
                    bg = TOTAL
                if c in (2, 4):
                    fg = _delta_color(cell.text)
            elif section in ('OPERATIONS', 'STAFFING') and cell.fill.type == MSO_FILL.SOLID:
                original = cell.fill.fore_color.rgb
                if original in (PASS, TOTAL):
                    bg, fg = TOTAL, MINT
                elif original in (FAIL, MISSED):
                    bg, fg = MISSED, CORAL
            _fill(cell.fill, bg)
            _type(cell.text_frame, fg)
            if bold is not None:
                for paragraph in cell.text_frame.paragraphs:
                    paragraph.font.bold = bold
            if section == 'STAFFING' and r and c == 4:
                _staff_changes(cell.text_frame)
            props = cell._tc.get_or_add_tcPr()
            for edge in ('B', 'T', 'R', 'L'):
                old = props.find(qn('a:ln' + edge))
                if old is not None:
                    props.remove(old)
                divider = daily and ((edge == 'T' and r >= 4 and r % 2 == 0) or
                                     (edge == 'B' and 3 <= r < len(table.rows) - 1 and r % 2 == 1))
                width, color = (Pt(1.5), SEPARATOR) if divider else (6350, BORDER)
                props.insert(0, parse_xml(
                    f'<a:ln{edge} {nsdecls("a")} w="{width}"><a:solidFill>'
                    f'<a:srgbClr val="{color}"/></a:solidFill></a:ln{edge}>'))


def style_chart(chart):
    chart.font.name, chart.font.color.rgb = FONT, LABEL
    if chart.has_legend:
        chart.legend.font.name, chart.legend.font.color.rgb = FONT, LABEL
        chart.legend.include_in_layout = False
    for axis in (chart.category_axis, chart.value_axis):
        axis.tick_labels.font.name, axis.tick_labels.font.color.rgb = FONT, LABEL
        if axis.has_major_gridlines:
            axis.major_gridlines.format.line.color.rgb = BORDER
            axis.major_gridlines.format.line.width = Pt(.55)
    for node in chart._element.xpath('.//c:dLbls//a:srgbClr'):
        node.set('val', str(INK))
    for node in chart._element.xpath('.//a:latin'):
        node.set('typeface', FONT)
    # Map native point overrides too, so an existing report can be restyled in place.
    mapping = {ACCENT: AQUA, CYAN: BLUE, GOLD: AMBER, VIOLET: PURPLE,
               RGBColor.from_string('009245'): BRAND, RULE: BLUE, MUTED: MINT}
    if chart.chart_type == XL_CHART_TYPE.BAR_CLUSTERED and not chart._element.xpath('.//c:dPt'):
        mapping[ACCENT] = BLUE
    if chart.chart_type == XL_CHART_TYPE.XY_SCATTER:
        mapping[CYAN] = AQUA
    if chart.chart_type == XL_CHART_TYPE.COLUMN_STACKED and chart.series[0].name == 'COC issue':
        mapping[CYAN] = PURPLE
    for node in chart._element.xpath('.//c:ser//a:srgbClr'):
        original = RGBColor.from_string(node.get('val'))
        if original in mapping:
            node.set('val', str(mapping[original]))


def style_slide(slide, working, holidays=frozenset()):
    """Apply monthly styling to both the generator and a previously exported report."""
    _fill(slide.background.fill, BACKGROUND)
    labels = [s for s in slide.shapes if s.has_text_frame and s.text]
    section = labels[0].text
    cover_slide = slide.slide_layout.name == 'Monthly cover'
    if cover_slide:
        labels[0].text_frame.paragraphs[0].text = TITLE
        # Tint only the large wave artwork in the master, keeping the original logos.
        for pic in slide.slide_layout.shapes:
            if pic.width > Inches(12):
                for blip in pic._element.xpath('.//a:blip'):
                    if blip.find(qn('a:duotone')) is None:
                        blip.insert(0, parse_xml(f'<a:duotone {nsdecls("a")}><a:srgbClr val="{BACKGROUND}"/>'
                                                 f'<a:srgbClr val="6293AF"/></a:duotone>'))
    for i, box in enumerate(labels):
        ink = (INK, BRAND, LABEL)[i] if cover_slide else (BRAND, LABEL, INK, LABEL, LABEL)[min(i, 4)]
        _type(box.text_frame, ink)
        _fill(box.fill, PANEL if cover_slide else BACKGROUND)
        if section.startswith("STATION DETAIL") and box.text.startswith("Station output"):
            _station_summary(box)
    if section == 'EXECUTIVE SUMMARY':
        cards = {'Units calibrated': (.4, AQUA), 'Average station P.I.': (4.64, AMBER),
                 'Acceptance rate': (8.88, MINT)}
        for i, box in enumerate(labels):
            if box.text in cards:
                _card(slide, labels[i:i+3], *cards[box.text])
    for shape in list(slide.shapes):
        if shape.has_table:
            _style_table(shape.table, section, working, holidays)
        if shape.has_chart:
            title = min((s for s in labels if s.top < shape.top and abs(s.left-shape.left) < Inches(.4)),
                        key=lambda s: shape.top - s.top)
            x, y, w = shape.left, title.top - Inches(.045), shape.width
            bottom = shape.top + shape.height
            _panel(slide, 'Chart panel', x, y, w, bottom - y, None)
            shape.left, shape.width = x + Inches(.07), w - Inches(.14)
            shape.height -= Inches(.07)
            title.left, title.width = x + Inches(.15), w - Inches(.3)
            _fill(title.fill, PANEL)
            _type(title.text_frame, INK)
