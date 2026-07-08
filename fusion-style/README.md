# Fusion Style

融合风格 PPT 生成工具 - Dell + Claude Code + McKinsey 三者融合。

## 特点

- ✅ **左侧色条识别** - 独创的视觉识别系统
- ✅ **Ocean Gradient** - 深浅渐变配色
- ✅ **三种风格融合** - Dell 品牌 + Claude 设计 + McKinsey 结构
- ✅ **暗色封面** - 高端专业感

## 快速开始

```python
from fusion_style.core import FusionPPT

# 创建 PPT
ppt = FusionPPT()

# 添加封面（暗色背景）
ppt.add_cover_dark('DIKW 知识层次模型', '从数据到智慧')

# 添加金字塔（Ocean 渐变）
ppt.add_pyramid_ocean([
    'Wisdom', 'Knowledge', 'Information', 'Data'
])

# 添加层次详解（带左侧色条）
ppt.add_layer_detail(
    layer='Data',
    layer_cn='数据',
    definition='原始事实和符号',
    features='离散、碎片化、可量化',
    example='温度: 25°C',
    sidebar_color='ocean_deep'  # 左侧色条颜色
)

# 添加总结（暗色背景）
ppt.add_summary_dark([
    '数据是基础',
    '信息赋予意义',
    '知识创造价值',
    '智慧指引方向'
])

# 保存
ppt.save('output/dikw_fusion.pptx')
```

## 左侧色条系统

独创的视觉识别设计，每页左侧 0.3cm 彩色识别条：

```python
SIDEBAR_COLORS = {
    'ocean_deep': #065A82,     # Data 层
    'ocean_teal': #1C7293,     # Information 层
    'ocean_midnight': #21295C, # Knowledge 层
    'ocean_navy': #1E2761,     # Wisdom 层
    'dell_blue': #0076CE       # 其他页面
}
```

## 配色方案

```python
# Dell 品牌色
DELL_BLUE = #0076CE
DELL_GREEN = #008A00

# Ocean Gradient（核心）
OCEAN_DEEP = #065A82
OCEAN_TEAL = #1C7293
OCEAN_MIDNIGHT = #21295C
OCEAN_NAVY = #1E2761
OCEAN_ICE = #CADCFC
```

## 适用场景

- 企业培训
- 技术分享
- 高管汇报
- 学术讲座
