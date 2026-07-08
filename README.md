# PPT Skill

专业的 PowerPoint 演示文稿生成工具集，包含三种不同风格的模板。

---

## 🎨 三种风格

### 1. 多媒体风格 (Multimedia Style)
**特点**: Dell 品牌配色 + 自动图片下载 + 图表 + 表格

- ✅ 自动从网络下载并优化图片
- ✅ 专业图表（柱状图、折线图）
- ✅ 精美表格（Blue 表头 + 交替行）
- ✅ Dell 企业级配色方案
- 📁 [详细文档](./multimedia-style/README.md)

**适用场景**: 企业技术报告、业务评审、培训材料

---

### 2. 麦肯锡风格 (McKinsey Style)
**特点**: 咨询风格 + 金字塔结构 + SmartArt 图表

- ✅ 经典麦肯锡配色（红蓝配色）
- ✅ 金字塔、漏斗、矩阵等结构图
- ✅ 高密度信息布局
- ✅ 专业咨询风格
- 📁 [详细文档](./mckinsey-style/README.md)

**适用场景**: 商务汇报、咨询项目、战略分析

---

### 3. 融合风格 (Fusion Style)
**特点**: Dell + Claude Code + McKinsey 三者融合

- ✅ 左侧色条识别系统（独创）
- ✅ Ocean Gradient 渐变配色
- ✅ 金字塔结构图
- ✅ 暗色封面/总结页
- 📁 [详细文档](./fusion-style/README.md)

**适用场景**: 企业培训、技术分享、高管汇报

---

## 🚀 快速开始

### 安装依赖

```bash
pip install python-pptx pillow requests
```

### 使用方法

```bash
# 1. 克隆仓库
git clone https://github.com/philipzhang18/PPT_Skill.git
cd PPT_Skill

# 2. 选择一个风格
cd multimedia-style
# 或 cd mckinsey-style
# 或 cd fusion-style

# 3. 运行示例脚本
python3 examples/generate_dikw.py

# 4. 查看生成的 PPT
ls output/*.pptx
```

---

## 📋 功能对比

| 特性 | 多媒体风格 | 麦肯锡风格 | 融合风格 |
|-----|----------|----------|---------|
| **自动下载图片** | ✅ | ❌ | ❌ |
| **图表生成** | ✅ 编程接口 | ✅ SmartArt | ❌ |
| **表格样式** | ✅ 专业 | ✅ 基础 | ❌ |
| **配色方案** | Dell 企业 | 麦肯锡红蓝 | Ocean 渐变 |
| **左侧色条** | ❌ | ❌ | ✅ 独创 |
| **文件大小** | 200-300KB | 500-600KB | 40-50KB |
| **信息密度** | 中 | 高 | 中 |
| **学习曲线** | 低 | 中 | 低 |
| **灵活性** | 高 | 中 | 高 |

---

## 📁 项目结构

```
PPT_Skill/
├── README.md                    # 本文件
├── LICENSE                      # MIT 许可证
├── .gitignore                   # Git 忽略文件
├── multimedia-style/            # 多媒体风格
│   ├── README.md
│   ├── core/
│   │   ├── __init__.py
│   │   ├── image_handler.py
│   │   ├── chart_builder.py
│   │   └── table_builder.py
│   ├── examples/
│   │   ├── generate_dikw.py
│   │   └── generate_report.py
│   └── docs/
│       ├── design_guide.md
│       └── api_reference.md
├── mckinsey-style/              # 麦肯锡风格
│   ├── README.md
│   ├── core/
│   │   ├── __init__.py
│   │   └── pyramid_builder.py
│   ├── examples/
│   │   └── generate_dikw.py
│   └── docs/
│       └── guide.md
└── fusion-style/                # 融合风格
    ├── README.md
    ├── core/
    │   ├── __init__.py
    │   └── sidebar_builder.py
    ├── examples/
    │   └── generate_dikw.py
    └── docs/
        └── guide.md
```

---

## 🎯 使用示例

### 示例 1: 生成 DIKW 知识模型 PPT

```python
# 多媒体风格
from multimedia_style import MultimediaPPT

ppt = MultimediaPPT()
ppt.add_cover('DIKW 知识层次模型', 'From Data to Wisdom')
ppt.add_content_with_image('Data 层', '原始数据...', image_url='...')
ppt.add_chart('增长趋势', data={'categories': [...], 'series': {...}})
ppt.save('dikw_multimedia.pptx')
```

### 示例 2: 生成技术报告

```python
# 融合风格
from fusion_style import FusionPPT

ppt = FusionPPT()
ppt.add_cover('技术事件报告')
ppt.add_layer('问题描述', content='...', sidebar_color='ocean_deep')
ppt.add_pyramid(['问题', '原因', '方案', '结果'])
ppt.save('report_fusion.pptx')
```

---

## 📚 文档

每个风格都有完整的文档：

- **README.md** - 快速开始指南
- **design_guide.md** - 设计规范和最佳实践
- **api_reference.md** - 完整 API 文档
- **examples/** - 实用示例代码

---

## 🤝 贡献

欢迎贡献代码、报告问题或提出建议！

1. Fork 本仓库
2. 创建特性分支 (`git checkout -b feature/AmazingFeature`)
3. 提交更改 (`git commit -m 'Add some AmazingFeature'`)
4. 推送到分支 (`git push origin feature/AmazingFeature`)
5. 提交 Pull Request

---

## 📄 许可证

本项目采用 MIT 许可证 - 详见 [LICENSE](LICENSE) 文件

---

## 🙏 致谢

- **Dell** - 品牌配色规范
- **McKinsey** - 咨询风格灵感
- **Claude Code** - 设计理念
- **python-pptx** - 核心库支持

---

## 📧 联系方式

- **GitHub**: [@philipzhang18](https://github.com/philipzhang18)
- **项目地址**: https://github.com/philipzhang18/PPT_Skill
- **问题反馈**: [Issues](https://github.com/philipzhang18/PPT_Skill/issues)

---

**PPT Skill** - 让专业演示文稿生成更简单、更高效。
