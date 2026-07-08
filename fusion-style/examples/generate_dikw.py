#!/usr/bin/env python3
"""
DIKW 终极整合版 - 融合 Dell + Claude Code + 麦肯锡风格
整合了三种风格的最佳实践：
- Dell 模板的企业配色和专业感
- Claude Code 的左侧色条识别设计
- 麦肯锡的金字塔图表和逻辑结构
- 优化版的精确排版控制
"""
from pptx import Presentation
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE

# Dell 品牌配色（主色系）
DELL_BLUE = RGBColor(0x00, 0x76, 0xCE)
DELL_DARK = RGBColor(0x1D, 0x1D, 0x1D)
DELL_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DELL_GREEN = RGBColor(0x00, 0x8A, 0x00)
DELL_RED = RGBColor(0xCC, 0x00, 0x00)
DELL_GREY = RGBColor(0x6E, 0x6E, 0x6E)
DELL_LIGHT_GREY = RGBColor(0xF5, 0xF5, 0xF5)

# Ocean Gradient 渐变色系（Claude Code风格）
OCEAN_DEEP = RGBColor(0x06, 0x5A, 0x82)      # Data层
OCEAN_TEAL = RGBColor(0x1C, 0x72, 0x93)      # Information层
OCEAN_MIDNIGHT = RGBColor(0x21, 0x29, 0x5C)  # Knowledge层
OCEAN_NAVY = RGBColor(0x1E, 0x27, 0x61)      # Wisdom层
OCEAN_ICE = RGBColor(0xCA, 0xDC, 0xFC)       # 辅助色

SLIDE_W = Cm(33.87)
SLIDE_H = Cm(19.05)

def add_text(slide, text, left, top, width, height,
             size=14, bold=False, color=DELL_DARK, align=PP_ALIGN.LEFT,
             font_name='Arial'):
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

def create_cover(prs):
    """封面 - Dell品牌 + 暗色背景（Claude Code风格）"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # 深色背景
    add_rect(slide, 0, 0, 33.87, 19.05, OCEAN_NAVY)

    # 顶部 Dell Blue 装饰条
    add_rect(slide, 0, 0, 33.87, 0.4, DELL_BLUE)

    # 左上角 Dell 标识色块
    add_rect(slide, 0, 0, 0.3, 19.05, DELL_BLUE)

    # 主标题
    add_text(slide, 'DIKW 知识层次模型', 2, 3, 30, 2,
             size=48, bold=True, color=DELL_WHITE, font_name='Arial Black')

    # 英文副标题
    add_text(slide, 'Data · Information · Knowledge · Wisdom', 2, 5.2, 30, 1,
             size=24, color=OCEAN_ICE, align=PP_ALIGN.CENTER, font_name='Arial')

    # 说明文字
    add_text(slide, '从数据到智慧的认知转化', 2, 6.5, 30, 0.8,
             size=18, color=OCEAN_ICE, align=PP_ALIGN.CENTER, font_name='Arial')

    # 底部装饰条
    add_rect(slide, 0, 18.65, 33.87, 0.4, DELL_BLUE)

def create_pyramid_chart(prs):
    """金字塔概览 - 麦肯锡结构 + Ocean渐变"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # 左侧识别色条
    add_rect(slide, 0, 0, 0.3, 19.05, DELL_BLUE)

    # 标题
    add_text(slide, 'DIKW 金字塔结构', 1, 0.5, 31, 1,
             size=38, bold=True, color=DELL_BLUE, font_name='Arial Black')

    # 金字塔 - 4层，使用渐变色
    pyramid_layers = [
        (14, 2.5, 6, 2.2, 'Wisdom\n智慧', '价值判断与最优决策', OCEAN_NAVY),
        (12, 5, 10, 2.2, 'Knowledge\n知识', '理解、应用与预测能力', OCEAN_MIDNIGHT),
        (10, 7.5, 14, 2.2, 'Information\n信息', '有组织、有上下文的数据', OCEAN_TEAL),
        (8, 10, 18, 2.2, 'Data\n数据', '原始事实、符号与记录', OCEAN_DEEP),
    ]

    for x, y, w, h, title, desc, color in pyramid_layers:
        # 主色块
        add_rect(slide, x, y, w, h, color, DELL_WHITE, 2)

        # 标题文字
        add_text(slide, title, x+0.3, y+0.3, w-0.6, 0.8,
                 size=18, bold=True, color=DELL_WHITE, align=PP_ALIGN.CENTER, font_name='Arial')

        # 描述文字
        add_text(slide, desc, x+0.3, y+1.2, w-0.6, 0.8,
                 size=13, color=OCEAN_ICE, align=PP_ALIGN.CENTER, font_name='Arial')

    # 右侧关键特征
    features = [
        ('复杂度', '低 → 高'),
        ('价值密度', '低 → 高'),
        ('数据量', '大 → 小'),
        ('主观性', '低 → 高')
    ]

    y_start = 13
    for label, arrow in features:
        add_text(slide, f'{label}:', 27, y_start, 2.5, 0.5,
                 size=13, bold=True, color=DELL_DARK, font_name='Arial')
        add_text(slide, arrow, 29.5, y_start, 3, 0.5,
                 size=12, color=DELL_GREY, font_name='Arial')
        y_start += 0.7

def create_layer_detail(prs, layer_name, layer_name_cn, definition, features, example, color, bar_color):
    """层次详解 - 左侧色条（Claude Code风格）+ 卡片布局"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # 左侧识别色条（Claude Code特色）
    add_rect(slide, 0, 0, 0.3, 19.05, bar_color)

    # 标题
    add_text(slide, f'{layer_name}（{layer_name_cn}）', 1, 0.5, 31, 1,
             size=38, bold=True, color=color, font_name='Arial Black')

    # 定义卡片
    add_rect(slide, 1, 2.5, 15, 3, DELL_LIGHT_GREY, color, 3)
    add_text(slide, '定义', 1.5, 2.7, 14, 0.6,
             size=18, bold=True, color=color, font_name='Arial')
    add_text(slide, definition, 1.5, 3.4, 14, 1.8,
             size=15, color=DELL_DARK, font_name='Arial')

    # 特征卡片
    add_rect(slide, 17, 2.5, 15, 3, DELL_LIGHT_GREY, color, 3)
    add_text(slide, '核心特征', 17.5, 2.7, 14, 0.6,
             size=18, bold=True, color=color, font_name='Arial')
    add_text(slide, features, 17.5, 3.4, 14, 1.8,
             size=15, color=DELL_DARK, font_name='Arial')

    # 示例区域（带彩色背景）
    add_rect(slide, 1, 6.5, 31, 2.5, color)
    add_text(slide, '实际示例', 1.5, 6.7, 30, 0.5,
             size=16, bold=True, color=DELL_WHITE, font_name='Arial')
    add_text(slide, example, 1.5, 7.4, 30, 1.4,
             size=14, color=OCEAN_ICE, align=PP_ALIGN.CENTER, font_name='Arial')

    # 底部关键价值（小卡片）
    add_rect(slide, 1, 10, 31, 1.5, RGBColor(0xF9, 0xF9, 0xF9), DELL_GREY, 1)

    value_texts = {
        'Data': '价值：为决策提供事实基础',
        'Information': '价值：降低不确定性和复杂度',
        'Knowledge': '价值：支持行动和预测未来',
        'Wisdom': '价值：指引方向和权衡取舍'
    }

    add_text(slide, value_texts.get(layer_name, ''), 2, 10.3, 30, 0.9,
             size=14, bold=True, color=DELL_GREY, align=PP_ALIGN.CENTER, font_name='Arial')

def create_transformation(prs):
    """转化关系 - 流程图"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    add_rect(slide, 0, 0, 0.3, 19.05, DELL_BLUE)

    add_text(slide, '层次转化过程', 1, 0.5, 31, 1,
             size=38, bold=True, color=DELL_BLUE, font_name='Arial Black')

    # 转化流程
    stages = [
        (2, 'Data', OCEAN_DEEP),
        (9.5, 'Information', OCEAN_TEAL),
        (17, 'Knowledge', OCEAN_MIDNIGHT),
        (24.5, 'Wisdom', OCEAN_NAVY)
    ]

    for x, name, color in stages:
        add_rect(slide, x, 3, 6, 2, color, DELL_WHITE, 2)
        add_text(slide, name, x+0.3, 3.4, 5.4, 1.2,
                 size=20, bold=True, color=DELL_WHITE, align=PP_ALIGN.CENTER, font_name='Arial')

    # 箭头
    for i in range(3):
        arrow = slide.shapes.add_shape(
            MSO_SHAPE.RIGHT_ARROW,
            Cm(8.3 + i*7.5), Cm(3.7), Cm(1.3), Cm(1)
        )
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = DELL_GREEN
        arrow.line.fill.background()

    # 转化方法
    methods = [
        (2, 6.5, '收集 · 清洗', '采集原始数据\n去除噪声和错误', OCEAN_DEEP),
        (9.5, 6.5, '组织 · 关联', '结构化处理\n建立上下文关系', OCEAN_TEAL),
        (17, 6.5, '分析 · 应用', '模式识别\n形成可操作见解', OCEAN_MIDNIGHT),
        (24.5, 6.5, '判断 · 提炼', '价值权衡\n做出明智决策', OCEAN_NAVY)
    ]

    for x, y, title, desc, color in methods:
        add_rect(slide, x, y, 6, 2.5, DELL_LIGHT_GREY, color, 2)
        add_text(slide, title, x+0.3, y+0.2, 5.4, 0.6,
                 size=15, bold=True, color=color, font_name='Arial')
        add_text(slide, desc, x+0.3, y+1, 5.4, 1.3,
                 size=12, color=DELL_DARK, font_name='Arial')

def create_applications(prs):
    """应用案例 - 2×2网格"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    add_rect(slide, 0, 0, 0.3, 19.05, DELL_BLUE)

    add_text(slide, '实际应用场景', 1, 0.5, 31, 1,
             size=38, bold=True, color=DELL_BLUE, font_name='Arial Black')

    cases = [
        {
            'x': 1, 'y': 2.5, 'title': '医疗诊断', 'color': OCEAN_DEEP,
            'items': [
                'Data: 患者体温37.5°C、血压140/90',
                'Information: 血压偏高，体温正常',
                'Knowledge: 高血压风险需要干预',
                'Wisdom: 综合评估，制定个性化治疗方案'
            ]
        },
        {
            'x': 17, 'y': 2.5, 'title': '商业决策', 'color': OCEAN_TEAL,
            'items': [
                'Data: 本月销售额¥120万，点击率3.2%',
                'Information: 销售额环比增长15%',
                'Knowledge: 促销活动带来显著增长',
                'Wisdom: 平衡短期销售与品牌长期价值'
            ]
        },
        {
            'x': 1, 'y': 10, 'title': '人工智能', 'color': OCEAN_MIDNIGHT,
            'items': [
                'Data: 10万条用户行为日志',
                'Information: 用户偏好模式识别',
                'Knowledge: 个性化推荐算法模型',
                'Wisdom: 负责任AI应用与伦理考量'
            ]
        },
        {
            'x': 17, 'y': 10, 'title': '教育学习', 'color': OCEAN_NAVY,
            'items': [
                'Data: 考试成绩85分，学习时长2小时',
                'Information: 掌握度良好，效率中等',
                'Knowledge: 建立学科知识体系',
                'Wisdom: 培养独立思考和终身学习能力'
            ]
        }
    ]

    for case in cases:
        add_rect(slide, case['x'], case['y'], 15, 6.5, DELL_LIGHT_GREY, case['color'], 3)

        add_text(slide, case['title'], case['x']+0.5, case['y']+0.3, 14, 0.7,
                 size=18, bold=True, color=case['color'], font_name='Arial')

        content = '\n\n'.join(case['items'])
        add_text(slide, content, case['x']+0.5, case['y']+1.2, 14, 4.8,
                 size=12, color=DELL_DARK, font_name='Arial')

def create_summary(prs):
    """总结 - 暗色背景（呼应封面）"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    add_rect(slide, 0, 0, 33.87, 19.05, OCEAN_NAVY)

    # 顶部装饰条
    add_rect(slide, 0, 0, 33.87, 0.4, DELL_BLUE)
    add_rect(slide, 0, 0, 0.3, 19.05, DELL_BLUE)

    add_text(slide, '核心要点', 0, 2.5, 33.87, 1.5,
             size=44, bold=True, color=DELL_WHITE, align=PP_ALIGN.CENTER, font_name='Arial Black')

    # 主要内容框
    add_rect(slide, 4, 5, 26, 9, OCEAN_MIDNIGHT, DELL_BLUE, 4)

    summary_points = [
        ('数据是基础', '客观、离散的事实记录', OCEAN_DEEP),
        ('信息赋予意义', '有组织、有上下文的数据', OCEAN_TEAL),
        ('知识创造价值', '可应用的理解和经验', OCEAN_MIDNIGHT),
        ('智慧指引方向', '基于价值观的最优决策', OCEAN_NAVY)
    ]

    y = 5.8
    for title, desc, color in summary_points:
        # 色块标识
        add_rect(slide, 4.8, y, 0.3, 1.2, color)

        add_text(slide, title, 5.5, y+0.1, 8, 0.5,
                 size=18, bold=True, color=DELL_WHITE, font_name='Arial')
        add_text(slide, desc, 5.5, y+0.6, 20, 0.5,
                 size=14, color=OCEAN_ICE, font_name='Arial')
        y += 2

    # 底部装饰
    add_rect(slide, 0, 18.65, 33.87, 0.4, DELL_BLUE)

def main():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    print('Creating Ultimate Integrated DIKW PPT...')

    create_cover(prs)
    print('  [1/9] Cover - Dell Brand + Dark Background')

    create_pyramid_chart(prs)
    print('  [2/9] Pyramid Chart - McKinsey Structure + Ocean Gradient')

    create_layer_detail(prs, 'Data', '数据',
                       '原始的、未经处理的事实和符号\n客观记录，没有上下文和解释',
                       '• 离散、碎片化\n• 缺乏意义和关联\n• 可量化、可测量',
                       '温度: 25°C  |  时间: 14:30  |  销售额: ¥12,580\n传感器读数、交易记录、用户点击',
                       OCEAN_DEEP, OCEAN_DEEP)
    print('  [3/9] Data Layer - Side Bar + Card Layout')

    create_layer_detail(prs, 'Information', '信息',
                       '经过处理、组织和结构化的数据\n具有上下文，能回答"谁、什么、哪里、何时"',
                       '• 有组织、有结构\n• 具有相关性和上下文\n• 可传达和理解',
                       '今天下午2:30，室外温度为25°C\n本月销售额达到¥12,580，环比增长15%',
                       OCEAN_TEAL, OCEAN_TEAL)
    print('  [4/9] Information Layer')

    create_layer_detail(prs, 'Knowledge', '知识',
                       '信息的综合、应用和理解\n能回答"如何"，包含经验和模式识别',
                       '• 可操作、可应用\n• 包含因果关系\n• 具有预测能力',
                       '温度超过28°C时销售额平均增长20%\n应在高温季节增加库存和营销投入',
                       OCEAN_MIDNIGHT, OCEAN_MIDNIGHT)
    print('  [5/9] Knowledge Layer')

    create_layer_detail(prs, 'Wisdom', '智慧',
                       '知识的深刻理解和恰当应用\n能回答"为什么"，涉及价值观和道德判断',
                       '• 包含价值判断\n• 考虑长远影响\n• 平衡多方利益',
                       '理解何时应优先考虑员工福祉而非短期销售\n平衡短期利润与长期可持续发展',
                       OCEAN_NAVY, OCEAN_NAVY)
    print('  [6/9] Wisdom Layer')

    create_transformation(prs)
    print('  [7/9] Transformation Process - Flow Chart')

    create_applications(prs)
    print('  [8/9] Applications - 2x2 Grid')

    create_summary(prs)
    print('  [9/9] Summary - Dark Background')

    output = 'E:/AI/Claude/PPT/output/DIKW_终极整合版.pptx'
    prs.save(output)
    print(f'\nSaved: {output}')
    print(f'Total slides: {len(prs.slides)}')
    print('\nIntegrated features:')
    print('  - Dell Brand Colors & Professional Style')
    print('  - Claude Code Side Bar Recognition')
    print('  - McKinsey Pyramid Structure')
    print('  - Optimized Layout & Typography')

if __name__ == '__main__':
    main()
