# Multimedia Style

Dell 品牌多媒体风格 PPT 生成工具。

## 特点

- ✅ **Dell 品牌配色** - 专业企业蓝
- ✅ **自动图片下载** - Lorem Picsum 免费服务
- ✅ **专业图表** - 柱状图、折线图
- ✅ **精美表格** - Blue 表头 + 交替行
- ✅ **完整 API** - 易于集成和定制

## 快速开始

```python
from multimedia_style.core import MultimediaPPT

# 创建 PPT
ppt = MultimediaPPT()

# 添加封面
ppt.add_cover('标题', '副标题')

# 添加内容 + 图片
ppt.add_content_with_image(
    title='章节标题',
    content='正文内容...',
    image_url='https://picsum.photos/600/400'
)

# 添加图表
ppt.add_bar_chart(
    title='数据对比',
    data={'categories': ['Q1', 'Q2'], 'series': {'收入': [100, 120]}}
)

# 保存
ppt.save('output/presentation.pptx')
```

## 示例

查看 `examples/` 目录获取完整示例：

- `generate_dikw.py` - DIKW 知识模型
- `generate_report.py` - 技术事件报告

## 文档

- [设计指南](docs/design_guide.md)
- [API 参考](docs/api_reference.md)

## 依赖

```bash
pip install python-pptx pillow requests
```

## 配色方案

```python
DELL_BLUE = #0076CE      # 主色
DELL_GREEN = #008A00     # 辅助色
DELL_DARK = #1D1D1D      # 深色文字
DELL_GREY = #6E6E6E      # 说明文字
DELL_LIGHT_GREY = #F5F5F5  # 背景
```
