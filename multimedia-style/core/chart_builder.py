"""
Chart building utilities
"""
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor

DELL_BLUE = RGBColor(0x00, 0x76, 0xCE)
DELL_GREEN = RGBColor(0x00, 0x8A, 0x00)

def add_bar_chart(slide, x, y, w, h, data, title=''):
    """
    添加柱状图（Dell 配色）

    Args:
        slide: 幻灯片对象
        x, y, w, h: 位置和尺寸（厘米）
        data: 数据字典 {'categories': [...], 'series': {'name': [...]}}
        title: 图表标题

    Returns:
        Chart 对象
    """
    chart_data = CategoryChartData()
    chart_data.categories = data['categories']

    for series_name, values in data['series'].items():
        chart_data.add_series(series_name, values)

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Cm(x), Cm(y), Cm(w), Cm(h),
        chart_data
    ).chart

    # Dell Blue 主系列
    chart.series[0].format.fill.solid()
    chart.series[0].format.fill.fore_color.rgb = DELL_BLUE

    # Dell Green 次要系列
    if len(chart.series) > 1:
        chart.series[1].format.fill.solid()
        chart.series[1].format.fill.fore_color.rgb = DELL_GREEN

    # 标题样式
    if title:
        chart.has_title = True
        chart.chart_title.text_frame.text = title
        chart.chart_title.text_frame.paragraphs[0].font.size = Pt(18)
        chart.chart_title.text_frame.paragraphs[0].font.bold = True
        chart.chart_title.text_frame.paragraphs[0].font.color.rgb = DELL_BLUE

    return chart

def add_line_chart(slide, x, y, w, h, data, title=''):
    """
    添加折线图

    Args:
        slide: 幻灯片对象
        x, y, w, h: 位置和尺寸（厘米）
        data: 数据字典 {'categories': [...], 'series': {'name': [...]}}
        title: 图表标题

    Returns:
        Chart 对象
    """
    chart_data = CategoryChartData()
    chart_data.categories = data['categories']

    for series_name, values in data['series'].items():
        chart_data.add_series(series_name, values)

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.LINE,
        Cm(x), Cm(y), Cm(w), Cm(h),
        chart_data
    ).chart

    # Dell Blue 线条
    chart.series[0].format.line.color.rgb = DELL_BLUE
    chart.series[0].format.line.width = Pt(3)

    # 数据标签
    chart.plots[0].has_data_labels = True
    data_labels = chart.plots[0].data_labels
    data_labels.font.size = Pt(12)

    # 标题
    if title:
        chart.has_title = True
        chart.chart_title.text_frame.text = title
        chart.chart_title.text_frame.paragraphs[0].font.size = Pt(18)
        chart.chart_title.text_frame.paragraphs[0].font.bold = True
        chart.chart_title.text_frame.paragraphs[0].font.color.rgb = DELL_BLUE

    return chart
