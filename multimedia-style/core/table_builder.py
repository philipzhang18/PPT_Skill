"""
Table building utilities
"""
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

DELL_BLUE = RGBColor(0x00, 0x76, 0xCE)
DELL_DARK = RGBColor(0x1D, 0x1D, 0x1D)
DELL_LIGHT_GREY = RGBColor(0xF5, 0xF5, 0xF5)
DELL_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

def add_table(slide, x, y, data):
    """
    添加专业表格（Dell Blue 表头 + 交替行）

    Args:
        slide: 幻灯片对象
        x, y: 位置（厘米）
        data: 二维列表 [['表头1', '表头2'], ['数据1', '数据2'], ...]

    Returns:
        Table 对象
    """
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
