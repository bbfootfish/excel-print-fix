---
name: excel-print-fix
description: 修复 Excel/WPS/在线文档打印或导出 PDF 时单元格文字被裁掉、少字、显示不全的问题（固定行高不足）。当用户说 Excel 打印少字、打印截断、WPS 打印显示不全、导出 PDF 丢字、行高不够或自动调整行高无效时使用。
---

# Excel 打印截字修复

修复「屏幕上看着有字，打印出来少一截」的问题。根因是**单元格存了固定行高，改过内容后行高不够**，多出来的文字在打印/导出时被裁掉。

## 判定流程

遇到这类问题，先按下面的顺序走，不要跳步：

1. **确认是截字而非字色/字体问题**：把可疑行高临时拖大，若文字变多，就是行高不足。
2. **确认文件类型**：只处理 `.xlsx` / `.xlsm`；`.xls` 先用 Excel 另存为 `.xlsx`。
3. **备份意识**：脚本默认输出到新文件，保留原文件，绝不原地覆盖。
4. **跑修复脚本**，再**跑校验脚本**，两者都通过才算完成。
5. 用户要 PDF 时，用 Excel COM 导出，再渲染首屏确认效果。

## 修复

用带 `lxml` 和 `Pillow` 的 Python（DSH 环境用 `load_workspace_dependencies` 给出的解释器）：

```powershell
$py = '<python 解释器路径>'
$sk = '<本 skill 目录>\scripts'

# 先看会改哪些行，不写文件
& $py "$sk\fix_row_heights.py" '源文件.xlsx' --dry-run

# 实际修复：默认输出到源文件旁，文件名加 _行高修复
& $py "$sk\fix_row_heights.py" '源文件.xlsx'

# 指定输出路径
& $py "$sk\fix_row_heights.py" '源文件.xlsx' -o '输出.xlsx'
```

脚本做三件事：
- 用真实字体逐字测量换行，把每行高度按内容算足（只增不减）
- 跳过隐藏行（`hidden="1"` 的行不打印，不用处理）
- 清掉 `customHeight` / `formatRows="0"` 这类让「自动调整行高」失效的标记

## 校验（必做）

```powershell
& $py "$sk\check_row_heights.py" '修复后.xlsx'
# 只看某张表
& $py "$sk\check_row_heights.py" '修复后.xlsx' --sheet 20260821
```

输出 `放不下 0 个` 且退出码为 0 才算通过。**原文件通常会报几十处问题，这是正常的**——那正是要修的对象。若修复后仍非 0，检查是否漏了某张表或特殊字符。

## 导出 PDF

```powershell
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false; $excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open('修复后.xlsx', 0, $false)
$wb.ExportAsFixedFormat(0, '输出.pdf')
$wb.Close($false); $excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
```

导出后用 `office_render` 渲染前几页目视确认。

## 为什么用这些数字

常量由 Excel 实测反推，改动前先验证：

| 常量 | 值 | 依据 |
|---|---|---|
| 行距 `LINE_RATIO` | 1.295 | Excel 自动调整按 14.25 磅/行（11 号字），`14.25/11 ≈ 1.295` |
| 列宽 `MDW` | 9.11 px/字符 | Excel `ColumnWidth=17.78` 对应 `Width=125.25` 磅，`(125.25×96/72−5)/17.78` |
| 上下内边距 `PAD_PT` | 4.0 磅 | 原文件行高 = 行数×13.5+3 的规律 |
| 安全余量 `SLACK_PT` | 1.5 磅 | 抵消打印缩放的取整误差 |

**中文换行必须用真实字体宽度**（`PIL.ImageFont` + 系统字体文件），英文模型按字符数估算对中文不准。标点避头尾（`NO_LINE_START`）也必须处理，否则行数算少。

## 排错记录（这些弯路不要再走）

- **工作表保护不是原因**：WPS 写出的 `<sheetProtection formatRows="0">` 若缺 `sheet="1"` 属性，Excel 视为未保护，实测 `Unprotect()` 后状态仍是 `False`。别把精力花在解锁上。
- **Excel 自带「自动调整行高」对中文不可靠**：实测把第 6 行从 190.3 调成 189、第 11 行从 155.8 调成 148.5，反而更矮。不要用它的结果当基准。
- **隐藏行要跳过**：有的表 52 行是隐藏的（行高 0、内容非空），校验时若算进去会误报几十处。
- **小尺寸预览图会骗人**：整页缩到 53% 后每行文字只有几像素，放大看图会误以为缺字。判断以脚本校验和单独放大单元格打印为准。
- **校验容差**：行高 14.2 时 `(14.2−4)//14.25 = 0`，单行文字会被误判。公式里加 `max(1, …)` 保底和 0.8 磅容差。

## 给用户说明时的措辞

- 说清根因是「固定行高 + 内容变化」，不是字体或打印设置问题。
- 主动说明原文件未改动，交付的是新文件。
- 提醒以后改完内容需要重新调整行高；可提供手动方法作为补充。
