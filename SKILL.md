---
name: skill-lj-eicad-gzx
description: "Convert highway bridge schedule spreadsheets (.xls/.xlsx) into EICAD structure information files (*.GZX) and GZX-format tables. Trigger when the user mentions EICAD, 构造物文件, GZX, 桥梁一览表, 桥梁表转构造物, or wants a bridge schedule mapped to EICAD's 10-field bridge rule format. Handles multi-route sections, merged headers/cells, multi-unit (分联) bridge rows, chainage formats, and span-string conversion."
agent_created: true
---

# EICAD 构造物文件生成

## Purpose

将公路桥梁一览表（Excel `.xls` / `.xlsx`）转换为 EICAD 可读取的构造物信息文件（`*.GZX`）以及等价的 GZX 格式表格。规则依据见 `references/GZX规则.md`，空白模板见 `assets/空白.GZX`。

## When to Use

- 用户提供桥梁一览表、桥梁工程数量表等，要求生成 EICAD 构造物文件 / GZX 文件 / GZX 格式表格。
- 需要核对或换算桥梁桩号、跨径描述、桥名、上部构造与中心位置参数以导入 EICAD。

## Workflow

1. 先读取 `references/GZX规则.md`，确认目标字段定义和当前源表的列含义。
2. 检查 Python 依赖；缺失时安装：`python -m pip install xlrd openpyxl`。
3. 运行转换脚本（默认输出到源文件同目录，生成 `<源文件名>_GZX格式.xlsx` 与 `GZX/<路线>.GZX`）：

```bash
python "<skill目录>/scripts/convert_bridge_table.py" "<源表绝对路径>" --output-dir "<输出目录>"
```

4. 默认参数：斜交角 `0`、起点/终点桥台长 `4`、默认梁高 `2.5`；源表若含对应列/数据则优先采用源表值（Excel 错误值如 `#REF!` 视为空）。需要改默认值时：

```bash
python "<skill目录>/scripts/convert_bridge_table.py" "<源表>" \
  --output-dir "<输出目录>" \
  --abutment-start 4 --abutment-end 4 \
  --skew 0 --height 2.5 \
  --split-mode auto --structure-mode join
```

   也可通过 `--config <config.json>` 批量覆盖以上默认值；`--no-gzx` 只输出表格。

5. 校验输出：
   - 表格 `GZX转换结果` 的行数应等于「桥梁数」（一座桥一行，分联行已合并），每座桥的 `起点桩号` + `跨径描述字符` 总长与源表 `桥梁总长度` 一致。
   - 检查 `校验提示` 列是否为空；检查 `路线汇总` 的各路线桥数与 `GZX/` 下文件清单一一对应（每条路线一个文件，无遗留旧文件）。
   - `.GZX` 文件为 GBK/GB18030 编码文本，注释头复制自模板，数据行每行 10 个空格分隔字段。
6. 向用户交付表格，并明确列出源表缺失而采用默认值的字段（斜交角、桥台长、梁高），提醒按设计图纸复核。

## Handling Source Table Variations

- **路线分文件（行业规则）**：桩号中 `K` 之前的代号即路线（`K` 默认 K 线，`Y3K`→Y3 线，`Y4K`→Y4 线，`Z1K`→Z1 线……），每条路线单独输出一份 `.GZX`，严禁把不同代号的构造物混在同一文件。代号从桩号文本或 Excel 数字格式（如 `"Y4K"0\+000.000`）、线别短代码列、分节标题依次判定。
- **中心位置参数（用户既定规则）**：跨径总长 `T=Σ(n×L)`，取 `H=T/2`（或中心桩号−起点桩号），找到累计跨长首次超过 `H` 的第 `j` 跨（0 起索引 `idx`、该跨前累计长 `C`），中心位置 `= idx + (H−C)/L_j`，保留 2 位小数。例如 `9*40`→`4.50`、`2*40+65+120+65+4*40`→`3.83`、`7*40+80+172+200+172+80`→`8.77`。若同事的表采用「总跨数/2」口径，加 `--center-pos-mode span_half`；`span_mid` 为所在跨跨中 `x.5`。
- 脚本自动识别多路线分节标题（如「主线桥桥梁工程一览表（K6线）」）、单层/两层表头（「结构型式 / 上部构造」「孔数-孔径」「对应EICAD偏角」「桥长」等）以及合并单元格锚点；无桩号前缀时按分节标题或工作表名称命名路线。
- 支持 `.xls` / `.xlsx` / `.xlsm`，可用 `--sheet` 指定工作表；`--route-name` 仅在无分节标题且无桩号前缀时兜底。
- 只需部分路线时用 `--routes 'K,Z1,Z2'`（逗号分隔，忽略「线」后缀并支持前缀匹配；如 `K` 可匹配 `K6线`），输出表格与 `.GZX` 均只含所选路线，且会清理输出目录中其余旧 `.GZX`。
- 列位置或列名特殊时，用 `--column-map '{"abut_start":"R","abut_end":"S"}'` 按列字母或 0 起序号强制指定；若需新增列名同义词，扩展 `HEADER_RULES` 的关键词组（按优先级排列）。
- 若桥梁按左右幅分列（代号 4 / 5），脚本根据桥名中的「左幅」「右幅」自动识别；不需要时用 `--split-mode none` 统一输出 0。
- 同名且同中心桩号的重复桥梁行会自动去重，保留分联明细更完整的一条。
- 跨径字符串中 `×` 转为 `*`，中文括号与空格去除；`n*L*h` 形式若已含梁高（第三段 < 5 m）则原样保留。源表「联数×每联跨数×跨径」三段乘积（如 `3×5×30`、`2×(5×30)`）展开为总跨数与跨径（`15*30`、`10*30`），再据此计算中心位置参数。
- 若某座桥所有分联的上部构造均为空，`.GZX` 行填占位符 `未填` 以免字段错位，并在 `校验提示` 列提示；需要时可用 `--inherit-structure` 从其他路线同名桥沿用（须人工复核）。

## Notes

- EICAD 的 `.GZX` 为文本格式；本 skill 输出的是 GBK/GB18030 编码，勿用 UTF-8 覆盖保存。
- 不同路线的桩号体系相互独立，始终按桩号 `K` 前代号（或分节标题）分别输出 `.GZX` 文件；重新转换时会自动清理输出目录 `GZX/` 中已不属于本次路线的旧文件。
- 斜交角默认 `0`、桥台长默认 `4` m、梁高默认 `2.5` m；源表有对应列/数据时优先使用源表值，正式出图前仍须按设计复核。若需 EICAD 度分秒写法，可用 `--skew "0d00'00\""`。
