# excel-audit Excel 交付前校验

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![GitHub stars](https://img.shields.io/github/stars/zzb666888/excel-audit?style=social)](https://github.com/zzb666888/excel-audit/stargazers)
[![GitHub issues](https://img.shields.io/github/issues/zzb666888/excel-audit)](https://github.com/zzb666888/excel-audit/issues)

单文件 PowerShell 脚本：用后台 Excel COM 批量校验工程资料与算量表，交付前拦住公式错误和打印排版问题。

## 功能
- 强制重算全部公式（CalculateFull），再检查结果
- 检查公式错误：`#REF!` / `#DIV/0!` / `#VALUE!` / `#NAME?` / `#N/A` / `#NUM!`，以及 `###` 显示折叠
- 检查左右页边距是否对称、是否水平居中、是否单页宽适配；加 `-FixSymmetricPrintSetup` 可自动修正并保存
- 加 `-ExportPdfDir` 可批量导出 PDF，供交付前目视校验

## 环境
- Windows + Microsoft Excel（需 COM 可用）
- PowerShell 5.1 或更高

## 用法
```powershell
# 校验单个文件
.\audit_excel_com.ps1 -Paths .\算量表.xlsx

# 校验整个目录并自动修正对称排版、导出 PDF
.\audit_excel_com.ps1 -Paths .\资料目录 -FixSymmetricPrintSetup -ExportPdfDir .\pdf输出
```
参数：`-Paths` 文件或目录（可多个）；`-SideMarginInches` 左右边距英寸数，默认 0.45。

## 说明
- `-FixSymmetricPrintSetup` 会改写并保存原文件，运行前请留备份。
- 脚本只校验与排版，不改动公式与数据内容本身。

## 许可证
MIT，见 LICENSE。


## 反馈与贡献
- 试用中遇到问题：欢迎提 Issue，请附输入示例、期望结果和实际结果（注意打码客户/项目信息）。
- 想要新功能：提 Issue 说明使用场景；有代码改进欢迎 PR。
- 如果这个工具帮到了你，欢迎 Star 让更多同行看到。
