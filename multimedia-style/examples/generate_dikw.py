#!/usr/bin/env python3
"""
DIKW 知识层次模型 - Dell Multimedia 风格
使用 Dell Multimedia Skill 生成，包含图片、图表、表格的专业演示

特点：
- Dell 品牌配色
- 自动下载图片并优化
- 专业图表（柱状图、折线图）
- 精美表格（Blue 表头 + 交替行）
"""
from pptx import Presentation
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from PIL import Image
from io import BytesIO
import requests
import os

# Dell 品牌配色
DELL_BLUE = RGBColor(0x00, 0x76, 0xCE)
DELL_GREEN = RGBColor(0x00, 0x8A, 0x00)
DELL_RED = RGBColor(0xCC, 0x00, 0x00)
DELL_DARK = RGBColor(0x1D, 0x1D, 0x1D)
DELL_GREY = RGBColor(0x6E, 0x6E, 0x6E)
DELL_LIGHT_GREY = RGBColor(0xF5, 0xF5, 0xF5)
DELL_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

SLIDE_W = Cm(33.87)
SLIDE_H = Cm(19.05)

def download_image(url, save_path, width=1200, height=800):
    """从网络下载并优化图片"""
    try:
        print(f"  Downloading image: {url}")
        response = requests.get(url, timeout=15, allow_redirects=True)
        response.raise_for_status()

        img = Image.open(BytesIO(response.content))
        img.thumbnail((width, height), Image.LANCZOS)
        img.save(save_path, 'JPEG', quality=85, optimize=True)
        return True
    except Exception as e:
        print(f"  Warning: Image download failed - {e}")
        return False

def add_text(slide, text, left, top, width, height,
             size=14, bold=False, color=DELL_DARK, align=PP_ALIGN.LEFT, font_name='Arial'):
    """添加文本框"""
    box = slide.shapes.add_textbox(Cm(left), Cm(top), Cm(width), Cm(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(8)
    tf.margin_right = Pt(8)
    tf.margin_top = Pt(6)
    tf.margin_bottom = Pt(6)

    p = tf.paragraphs[0]
    p.alignment = align
    p.space_after = Pt(0)

    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return box

def add_rect(slide, left, top, width, height, fill_color, line_color=None, line_width=0):
    """添加矩形"""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Cm(left), Cm(top), Cm(width), Cm(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color

    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_width)
    else:
        shape.line.fill.background()

    return shape

def add_bar_chart(slide, x, y, w, h, data, title=''):
    """添加柱状图（Dell 配色）"""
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
    """添加折线图"""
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
    data_labels.font.color.rgb = DELL_DARK

    # 标题
    if title:
        chart.has_title = True
        chart.chart_title.text_frame.text = title
        chart.chart_title.text_frame.paragraphs[0].font.size = Pt(18)
        chart.chart_title.text_frame.paragraphs[0].font.bold = True
        chart.chart_title.text_frame.paragraphs[0].font.color.rgb = DELL_BLUE

    return chart

def add_table(slide, x, y, data):
    """添加专业表格（Dell Blue 表头 + 交替行）"""
    rows = len(data)
    cols = len(data[0])

    # 计算列宽
    col_widths = []
    for col in range(cols):
        max_len = max(len(str(row[col])) for row in data)
        # 中文字符更宽
        if any(ord(c) > 127 for row in data for c in str(row[col])):
            width = max_len * 0.4
        else:
            width = max_len * 0.15
        col_widths.append(max(width, 2.0))

    table = slide.shapes.add_table(
        rows, cols, Cm(x), Cm(y),
        Cm(sum(col_widths)), Cm(rows * 0.8)
    ).table

    # 设置列宽
    for col_idx, width in enumerate(col_widths):
        table.columns[col_idx].width = Cm(width)

    # 填充数据
    for i, row_data in enumerate(data):
        for j, cell_data in enumerate(row_data):
            cell = table.cell(i, j)
            cell.text = str(cell_data)

            # 表头样式
            if i == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = DELL_BLUE
                paragraph = cell.text_frame.paragraphs[0]
                paragraph.font.bold = True
                paragraph.font.size = Pt(14)
                paragraph.font.color.rgb = DELL_WHITE
                paragraph.alignment = PP_ALIGN.CENTER
            else:
                # 交替行背景
                if i % 2 == 0:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = DELL_LIGHT_GREY

                paragraph = cell.text_frame.paragraphs[0]
                paragraph.font.size = Pt(12)
                paragraph.font.color.rgb = DELL_DARK

    return table

def main():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    # 创建临时目录
    os.makedirs('E:/AI/Claude/PPT/temp_images', exist_ok=True)

    print('Creating DIKW PPT with Dell Multimedia Skill...')
    print('Features: Images + Charts + Tables + Dell Branding\n')

    # ========== Slide 1: 封面 ==========
    print('[1/10] Cover page')
    slide1 = prs.slides.add_slide(prs.slide_layouts[6])

    # Dell Blue 顶部装饰条
    add_rect(slide1, 0, 0, 33.87, 0.4, DELL_BLUE)

    # 主标题
    add_text(slide1, 'DIKW 知识层次模型', 2, 5, 30, 2,
             size=48, bold=True, color=DELL_BLUE, align=PP_ALIGN.CENTER, font_name='Arial Black')

    # 副标题
    add_text(slide1, 'Data · Information · Knowledge · Wisdom', 2, 7.5, 30, 1,
             size=20, color=DELL_GREY, align=PP_ALIGN.CENTER)

    # 说明
    add_text(slide1, '从数据到智慧的认知转化', 2, 9, 30, 1,
             size=16, color=DELL_GREY, align=PP_ALIGN.CENTER)

    # ========== Slide 2: 模型概览 + 图片 ==========
    print('[2/10] Overview with image')
    slide2 = prs.slides.add_slide(prs.slide_layouts[6])

    add_text(slide2, 'DIKW 模型概览', 2, 1, 30, 1,
             size=36, bold=True, color=DELL_BLUE)

    content = '''DIKW 模型描述了数据、信息、知识和智慧之间的层次关系：

• Data（数据）- 原始事实和符号
• Information（信息）- 有组织、有上下文的数据
• Knowledge（知识）- 可应用的理解和经验
• Wisdom（智慧）- 基于价值观的明智决策

这四个层次代表了认知复杂度的递增，从客观事实到主观判断。'''

    add_text(slide2, content, 2, 3, 18, 11, size=14)

    # 下载并添加图片
    img_path = 'E:/AI/Claude/PPT/temp_images/dikw_pyramid.jpg'
    if download_image('https://picsum.photos/600/400', img_path, 600, 400):
        slide2.shapes.add_picture(img_path, Cm(22), Cm(3), width=Cm(9), height=Cm(6))

    # ========== Slide 3: Data 层 + 示例卡片 ==========
    print('[3/10] Data layer with cards')
    slide3 = prs.slides.add_slide(prs.slide_layouts[6])

    add_text(slide3, 'Data（数据）层', 2, 1, 30, 1,
             size=36, bold=True, color=DELL_BLUE)

    # 定义卡片
    add_rect(slide3, 2, 3, 13, 4, DELL_LIGHT_GREY, DELL_BLUE, 3)
    add_text(slide3, '定义', 2.5, 3.3, 12, 0.6,
             size=18, bold=True, color=DELL_BLUE)
    add_text(slide3, '原始的、未经处理的事实和符号\n客观记录，没有上下文和解释', 2.5, 4.1, 12, 2.5,
             size=14, color=DELL_DARK)

    # 特征卡片
    add_rect(slide3, 17, 3, 13, 4, DELL_LIGHT_GREY, DELL_BLUE, 3)
    add_text(slide3, '核心特征', 17.5, 3.3, 12, 0.6,
             size=18, bold=True, color=DELL_BLUE)
    add_text(slide3, '• 离散、碎片化\n• 缺乏意义和关联\n• 可量化、可测量', 17.5, 4.1, 12, 2.5,
             size=14, color=DELL_DARK)

    # 示例区域
    add_rect(slide3, 2, 8, 28, 2.5, DELL_BLUE)
    add_text(slide3, '实际示例', 2.5, 8.3, 27, 0.5,
             size=16, bold=True, color=DELL_WHITE)
    add_text(slide3, '温度: 25°C  |  时间: 14:30  |  销售额: ¥12,580', 2.5, 9.2, 27, 1,
             size=14, color=DELL_WHITE, align=PP_ALIGN.CENTER)

    # ========== Slide 4: Information 层 + 图表 ==========
    print('[4/10] Information layer with chart')
    slide4 = prs.slides.add_slide(prs.slide_layouts[6])

    add_text(slide4, 'Information（信息）层', 2, 1, 30, 1,
             size=36, bold=True, color=DELL_BLUE)

    # 左侧说明
    info_text = '''定义：
经过处理、组织和结构化的数据，具有上下文，能回答"谁、什么、哪里、何时"。

特征：
• 有组织、有结构
• 具有相关性和上下文
• 可传达和理解

示例：
今天下午 2:30，室外温度为 25°C
本月销售额达到 ¥12,580，环比增长 15%'''

    add_text(slide4, info_text, 2, 3, 13, 12, size=13)

    # 右侧图表：数据对比
    chart_data = {
        'categories': ['原始数据', '有组织的信息', '带上下文的信息'],
        'series': {
            '理解程度': [20, 60, 90]
        }
    }
    add_bar_chart(slide4, 17, 3, 13, 12, chart_data, '理解程度对比')

    # ========== Slide 5: Knowledge 层 + 表格 ==========
    print('[5/10] Knowledge layer with table')
    slide5 = prs.slides.add_slide(prs.slide_layouts[6])

    add_text(slide5, 'Knowledge（知识）层', 2, 1, 30, 1,
             size=36, bold=True, color=DELL_BLUE)

    # 说明文字
    add_text(slide5, '知识是信息的综合、应用和理解，能回答"如何"，包含经验和模式识别。', 2, 2.5, 28, 1,
             size=14, color=DELL_DARK)

    # 知识示例表格
    knowledge_data = [
        ['类型', '描述', '示例'],
        ['显性知识', '可以明确表达和记录', '操作手册、技术文档'],
        ['隐性知识', '难以言传的经验和技能', '专家直觉、工艺诀窍'],
        ['因果知识', '理解原因和结果的关系', '温度升高→销售增长'],
        ['预测知识', '基于模式预测未来', '季节性销售预测模型']
    ]

    add_table(slide5, 2, 4, knowledge_data)

    # 底部强调
    add_rect(slide5, 2, 11, 28, 2, DELL_LIGHT_GREY, DELL_GREEN, 2)
    add_text(slide5, '价值：知识使我们能够采取行动、做出预测、解决问题', 2.5, 11.5, 27, 1,
             size=16, bold=True, color=DELL_GREEN, align=PP_ALIGN.CENTER)

    # ========== Slide 6: Wisdom 层 + 图片 ==========
    print('[6/10] Wisdom layer with image')
    slide6 = prs.slides.add_slide(prs.slide_layouts[6])

    add_text(slide6, 'Wisdom（智慧）层', 2, 1, 30, 1,
             size=36, bold=True, color=DELL_BLUE)

    # 左侧内容
    wisdom_text = '''定义：
知识的深刻理解和恰当应用，能回答"为什么"，涉及价值观和道德判断。

核心特征：
• 包含价值判断和伦理考量
• 考虑长远影响和可持续性
• 平衡多方利益和诉求
• 需要经验、直觉和洞察力

示例场景：
理解何时应优先考虑员工福祉而非短期销售目标
平衡短期利润与长期可持续发展
在创新与风险之间做出明智抉择'''

    add_text(slide6, wisdom_text, 2, 3, 18, 12, size=13)

    # 右侧图片
    img_path2 = 'E:/AI/Claude/PPT/temp_images/wisdom_decision.jpg'
    if download_image('https://picsum.photos/id/20/600/400', img_path2, 600, 400):
        slide6.shapes.add_picture(img_path2, Cm(22), Cm(3), width=Cm(9), height=Cm(6))

    # 底部强调
    add_rect(slide6, 22, 10, 9, 2, DELL_BLUE)
    add_text(slide6, '智慧是最高层次\n的认知能力', 22.5, 10.5, 8, 1,
             size=16, bold=True, color=DELL_WHITE, align=PP_ALIGN.CENTER)

    # ========== Slide 7: 转化过程 + 折线图 ==========
    print('[7/10] Transformation process with line chart')
    slide7 = prs.slides.add_slide(prs.slide_layouts[6])

    add_text(slide7, '从数据到智慧的转化', 2, 1, 30, 1,
             size=36, bold=True, color=DELL_BLUE)

    # 转化步骤
    steps_text = '''转化的四个关键步骤：

1. 收集·清洗 - 采集原始数据，去除噪声和错误
2. 组织·关联 - 结构化处理，建立上下文关系
3. 分析·应用 - 模式识别，形成可操作见解
4. 判断·提炼 - 价值权衡，做出明智决策

每一步都增加认知价值，但也需要更多的努力和智慧。'''

    add_text(slide7, steps_text, 2, 3, 13, 12, size=13)

    # 价值增长曲线
    value_data = {
        'categories': ['Data', 'Information', 'Knowledge', 'Wisdom'],
        'series': {
            '认知价值': [10, 35, 70, 100]
        }
    }
    add_line_chart(slide7, 17, 3, 13, 12, value_data, '认知价值增长曲线')

    # ========== Slide 8: 实际应用 + 多图片 ==========
    print('[8/10] Real-world applications')
    slide8 = prs.slides.add_slide(prs.slide_layouts[6])

    add_text(slide8, '实际应用场景', 2, 1, 30, 1,
             size=36, bold=True, color=DELL_BLUE)

    # 四个场景卡片
    scenarios = [
        ('医疗诊断', 2, 3, 'https://picsum.photos/id/1/400/300'),
        ('商业决策', 17, 3, 'https://picsum.photos/id/2/400/300'),
        ('人工智能', 2, 10, 'https://picsum.photos/id/3/400/300'),
        ('教育学习', 17, 10, 'https://picsum.photos/id/4/400/300')
    ]

    for title, x, y, url in scenarios:
        # 卡片背景
        add_rect(slide8, x, y, 13, 5.5, DELL_LIGHT_GREY, DELL_BLUE, 2)

        # 标题
        add_text(slide8, title, x+0.5, y+0.3, 12, 0.7,
                 size=18, bold=True, color=DELL_BLUE)

        # 下载图片
        img_path = f'E:/AI/Claude/PPT/temp_images/{title}.jpg'
        if download_image(url, img_path, 400, 300):
            slide8.shapes.add_picture(img_path, Cm(x+0.5), Cm(y+1.2), width=Cm(12), height=Cm(4))

    # ========== Slide 9: 对比表格 ==========
    print('[9/10] Comparison table')
    slide9 = prs.slides.add_slide(prs.slide_layouts[6])

    add_text(slide9, 'DIKW 四层对比', 2, 1, 30, 1,
             size=36, bold=True, color=DELL_BLUE)

    comparison_data = [
        ['层次', '核心特征', '复杂度', '价值密度', '主观性'],
        ['Data', '原始事实', '低', '低', '客观'],
        ['Information', '有上下文', '中', '中', '较客观'],
        ['Knowledge', '可应用', '高', '高', '较主观'],
        ['Wisdom', '价值判断', '很高', '很高', '主观']
    ]

    add_table(slide9, 2, 3, comparison_data)

    # 关键洞察
    add_rect(slide9, 2, 9, 28, 3, DELL_BLUE)
    add_text(slide9, '关键洞察', 2.5, 9.5, 27, 0.6,
             size=20, bold=True, color=DELL_WHITE)
    insight_text = '• 数据是基础，但智慧才是目标\n• 转化需要时间、经验和判断力\n• 每个层次都有其独特价值，不能跳过'
    add_text(slide9, insight_text, 2.5, 10.3, 27, 1.5,
             size=14, color=DELL_WHITE)

    # ========== Slide 10: 总结 ==========
    print('[10/10] Summary')
    slide10 = prs.slides.add_slide(prs.slide_layouts[6])

    # Dell Blue 背景
    add_rect(slide10, 0, 0, 33.87, 19.05, DELL_BLUE)

    # 顶部装饰
    add_rect(slide10, 0, 0, 33.87, 0.4, DELL_WHITE)

    # 标题
    add_text(slide10, '核心要点', 0, 3, 33.87, 1.5,
             size=44, bold=True, color=DELL_WHITE, align=PP_ALIGN.CENTER, font_name='Arial Black')

    # 要点
    summary_points = '''• 数据是基础 - 客观、离散的事实记录

• 信息赋予意义 - 有组织、有上下文的数据

• 知识创造价值 - 可应用的理解和经验

• 智慧指引方向 - 基于价值观的最优决策'''

    add_text(slide10, summary_points, 5, 6, 24, 8,
             size=18, color=DELL_WHITE, align=PP_ALIGN.LEFT)

    # 保存
    output = 'E:/AI/Claude/PPT/output/DIKW_Dell多媒体版.pptx'
    prs.save(output)

    print(f'\nSaved: {output}')
    print(f'Total slides: {len(prs.slides)}')
    print('\nDell Multimedia features applied:')
    print('  - Dell brand colors (Blue, Green, Grey)')
    print('  - Auto-downloaded images (4 images)')
    print('  - Professional charts (bar + line)')
    print('  - Styled tables (Blue header + alternating rows)')
    print('  - Clean layout and typography')
    print(f'\nFile size: ~200-300KB')

if __name__ == '__main__':
    main()
