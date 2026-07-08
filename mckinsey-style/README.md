# McKinsey Style

麦肯锡咨询风格 PPT 生成工具。

## 特点

- ✅ **麦肯锡配色** - 经典红蓝配色方案
- ✅ **金字塔结构** - 经典咨询结构图
- ✅ **高密度布局** - 专业咨询风格
- ✅ **结构化思维** - 逻辑清晰的呈现

## 快速开始

```python
from mckinsey_style.core import McKinseyPPT

# 创建 PPT
ppt = McKinseyPPT()

# 添加封面
ppt.add_cover('战略分析报告', '2026 Q2')

# 添加金字塔图
ppt.add_pyramid([
    {'level': 'Wisdom', 'text': '战略决策', 'color': 'red'},
    {'level': 'Knowledge', 'text': '业务洞察', 'color': 'blue'},
    {'level': 'Information', 'text': '数据分析', 'color': 'grey'},
    {'level': 'Data', 'text': '原始数据', 'color': 'lightgrey'}
])

# 添加对比页
ppt.add_comparison(
    left_title='当前状态',
    left_points=['问题1', '问题2', '问题3'],
    right_title='目标状态',
    right_points=['方案1', '方案2', '方案3']
)

# 保存
ppt.save('output/strategy.pptx')
```

## 示例

查看 `examples/` 目录：

- `generate_dikw.py` - DIKW 知识模型（麦肯锡风格）

## 配色方案

```python
MCKINSEY_RED = #A52524      # 主红色
MCKINSEY_BLUE = #2D3955     # 主蓝色
MCKINSEY_LIGHT_RED = #D14D4A  # 浅红
MCKINSEY_WHITE = #FFFFFF    # 白色
```

## 适用场景

- 商务汇报
- 战略分析
- 咨询项目
- 管理演示
