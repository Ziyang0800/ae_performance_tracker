"""Presentation styling for the monthly report. All amounts come from the report engine."""
from pathlib import Path

from pptx import Presentation

from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import (XL_CHART_TYPE, XL_DATA_LABEL_POSITION, XL_LEGEND_POSITION,
                             XL_MARKER_STYLE, XL_TICK_LABEL_POSITION, XL_TICK_MARK)
from pptx.enum.dml import MSO_LINE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# Keysight June 2026 black theme. Keep the original Pentrac mark as a native picture.
ROOT = Path(__file__).resolve().parent
WHITE, ACCENT, CYAN, MUTED, RULE, SHADE, BLACK, PASS, FAIL, RED, GOLD, VIOLET, HEADER = (
    RGBColor.from_string(code) for code in (
        'FFFFFF', 'E90029', '63B1BC', 'D6D7D8', '505154', '272727', '191919',
        '103B30', '52202A', 'FF6177', 'F2A900', '9B26B6', '363636'))
SERIES = (ACCENT, CYAN, GOLD, VIOLET, RGBColor.from_string('009245'), MUTED)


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
    p.font.name, p.font.size, p.font.bold, p.font.color.rgb = 'Arial', Pt(size), bold, color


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
    label(slide, .91, 3.63, 9.05, 1.55, f'{station or "Cal Lab"} performance review',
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
        point.format.fill.fore_color.rgb = RULE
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
        bar.series[0].format.fill.fore_color.rgb = ACCENT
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
            colors=(ACCENT, GOLD, CYAN), legend=True)
