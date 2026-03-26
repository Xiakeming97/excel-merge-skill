# Excel Merge Skill

OpenClaw 技能：合并多个 Excel 文件。

## 功能

- 批量合并 Excel 文件（支持文件夹递归）
- 自定义列选择
- 多条件过滤（前缀/后缀/包含/等于）
- 公共数据智能补全
- 公共数据去重

## 安装

```bash
pip install openpyxl
```

## 快速开始

```bash
# 合并文件夹中所有 Excel
python cli.py /path/to/folder -o merged.xlsx

# 选择特定列
python cli.py /path/to/folder -c "1,2,5" -o merged.xlsx

# 过滤条件
python cli.py /path/to/folder -f "8:endswith:0203,0205" -o merged.xlsx
```

## 作为 OpenClaw 技能使用

将此项目链接到 OpenClaw skills 目录：

```bash
ln -s ~/Desktop/github/excel-merge-skill ~/.openclaw/workspace/skills/excel-merge
```

然后在对话中：
- "帮我合并这些 Excel 文件"
- "合并桌面的 excel 文件夹，只要采购单号和金额"

## 文件结构

```
excel-merge-skill/
├── SKILL.md              # OpenClaw 技能定义
├── cli.py                # 命令行入口
├── excel_merge_core.py   # 核心逻辑
├── README.md
└── requirements.txt
```

## License

MIT