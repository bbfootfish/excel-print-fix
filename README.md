# excel-print-fix

修复 Excel / WPS / 在线文档在打印或导出 PDF 时，单元格文字被裁掉、少字、显示不全的问题。

## 问题根因

单元格存了**固定行高**（`<row ht="107.8" customHeight="1">`）。当你改了内容、加了字或调整了列宽，固定行高就装不下文字，打印/导出时多出来的行会被直接裁掉——屏幕上看着有字，打出来没有。

Excel 自带的「自动调整行高」对中文经常算得偏小，解决不了这个问题。本工具用**真实字体文件**逐字测量换行，精确计算每行需要的高度。

## 安装

把本仓库的 `excel-print-fix` 目录放到你的 skills 目录：

- Claude Code：`~/.claude/skills/excel-print-fix/`
- DeepSeek Harness：`~/.agents/skills/excel-print-fix/`

目录结构：

```
excel-print-fix/
├── SKILL.md
├── README.md
└── scripts/
    ├── fix_row_heights.py    # 修复
    └── check_row_heights.py  # 校验
```

## 依赖

- Python 3.9+
- `lxml`、`Pillow`（`pip install lxml pillow`）
- Windows 系统自带的中文字体：`simsun.ttc`、`msyh.ttc`、`simhei.ttf`

## 使用

### 1. 预览会改哪些行（不写文件）

```powershell
python fix_row_heights.py 源文件.xlsx --dry-run
```

### 2. 修复

```powershell
# 默认输出到源文件旁，文件名加 _行高修复
python fix_row_heights.py 源文件.xlsx

# 指定输出路径
python fix_row_heights.py 源文件.xlsx -o 输出.xlsx
```

原文件不会被修改。

脚本会：
- 用真实字体逐字测量，把每行高度算足（只增不减）
- 跳过隐藏行（不打印的行无需处理）
- 清掉让「自动调整行高」失效的固定标记

### 3. 校验

```powershell
python check_row_heights.py 修复后.xlsx
```

输出 `放不下 0 个` 且退出码为 0 才算通过。原文件通常会报几十处问题，这是正常的。

只看某张表：

```powershell
python check_row_heights.py 修复后.xlsx --sheet 工作表名
```

### 4. 导出 PDF（可选）

```powershell
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false; $excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open('修复后.xlsx', 0, $false)
$wb.ExportAsFixedFormat(0, '输出.pdf')
$wb.Close($false); $excel.Quit()
```

## 排版参数

常量由 Excel 实测反推，见 `SKILL.md`「为什么用这些数字」：

| 参数 | 值 | 依据 |
|---|---|---|
| 行距 | 字号 × 1.295 | Excel 自动调整按 14.25 磅/行（11 号字） |
| 列宽 | 9.11 px/字符 | Excel `ColumnWidth=17.78` → `Width=125.25` 磅 |
| 内边距 | 4 磅 | 原文件行高 = 行数×13.5+3 的规律 |
| 安全余量 | 1.5 磅 | 抵消打印缩放取整误差 |

中文换行必须用真实字体宽度，并处理标点避头尾，否则行数会算少。

## 已验证

在一份 4 工作表、97 行的中文项目清单上：

```
共加高 142 行
共检查 1419 个单元格，放不下 0 个
```

## License

MIT
