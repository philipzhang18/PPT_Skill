"""
Multimedia Style - Dell 品牌多媒体 PPT 生成工具
"""

__version__ = '1.0.0'
__author__ = 'Philip Zhang'

from .core.multimedia_ppt import MultimediaPPT
from .core.image_handler import download_image, optimize_image
from .core.chart_builder import add_bar_chart, add_line_chart
from .core.table_builder import add_table

__all__ = [
    'MultimediaPPT',
    'download_image',
    'optimize_image',
    'add_bar_chart',
    'add_line_chart',
    'add_table',
]
