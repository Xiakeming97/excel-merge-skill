# Excel Merge Skill

合并多个 Excel 文件，支持列选择和多条件过滤。

## 触发场景

- 用户要求合并多个 Excel 文件
- 用户提到 "Excel 合并"、"合并表格"、"合并采购单"
- 用户需要从文件夹中提取特定列并合并

## 使用方法

```bash
# 基本用法
python cli.py <输入路径> -o <输出文件>

# 选择特定列
python cli.py ./data -c "采购单号,下单时间,订单金额" -o merged.xlsx

# 按列过滤
python cli.py ./data -f "8:endswith:0203,0205" -o merged.xlsx

# 指定跳过行数
python cli.py ./data -s 3 -o merged.xlsx
```

## 参数说明

| 参数 | 说明 | 默认值 |
|------|------|--------|
| `input` | 输入文件或文件夹路径 | 必填 |
| `-o, --output` | 输出文件路径 | merged.xlsx |
| `-c, --columns` | 要保留的列（逗号分隔） | 全部 |
| `-s, --skip-rows` | 跳过的行数 | 2 |
| `-f, --filter` | 过滤条件 | 无 |

## 过滤条件格式

```
<列>:<方式>:<值1,值2,...>
```

**列**: 列号 (1-16) 或列名

**方式**:
- `endswith` - 以...结尾
- `startswith` - 以...开头
- `contains` - 包含
- `equals` - 等于

## 列名对照

| 序号 | 列名 |
|------|------|
| 1 | 采购单号 |
| 2 | 下单时间 |
| 3 | 订单货期 |
| 4 | 订单套数 |
| 5 | 订单金额 |
| 6 | 主合同剩余数量 |
| 7 | 主合同剩余金额 |
| 8 | 子采购单号 |
| 9 | 子合同货款批次 |
| 10 | 出货数量 |
| 11 | 出货金额 |
| 12 | 业务交接单号 |
| 13 | 子主合同订单数量 |
| 14 | 子主合同订单总金额 |
| 15 | 子主合同剩余数量 |
| 16 | 子主合同剩余金额 |

## 特殊功能

### 公共数据智能补全

当采购单号相同的多行数据中，某些行缺少公共数据（前7列）时，会自动从其他行补全。

### 公共数据去重

相同采购单号的公共数据只在第一行显示，后续行自动留空，避免数据重复。

## 依赖

```
openpyxl>=3.0.0
```

## 示例对话

**用户**: 帮我合并桌面上 excel-files 文件夹里的所有 Excel

**Agent**: 
```bash
python ~/Desktop/github/excel-merge-skill/cli.py ~/Desktop/excel-files -o ~/Desktop/merged.xlsx
```

**用户**: 只要采购单号、下单时间和订单金额这三列

**Agent**:
```bash
python ~/Desktop/github/excel-merge-skill/cli.py ~/Desktop/excel-files -c "1,2,5" -o ~/Desktop/merged.xlsx
```

**用户**: 只要子采购单号以 0203 或 0205 结尾的

**Agent**:
```bash
python ~/Desktop/github/excel-merge-skill/cli.py ~/Desktop/excel-files -f "8:endswith:0203,0205" -o ~/Desktop/merged.xlsx
```