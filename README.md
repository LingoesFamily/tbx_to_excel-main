# TBX ↔ Excel 双向转换器

简体中文 | [English](README_EN.md)

## 简介

TBX ↔ Excel 双向转换器是一款功能强大的术语库格式转换工具，支持 TBX（TermBase eXchange）和 Excel 文件之间的双向转换。本工具特别适用于：
- 术语库管理和维护
- 多语言术语库的创建和编辑
- 术语库格式的标准化处理

## 功能特点

- ✅ **双向转换**：支持 TBX 到 Excel 和 Excel 到 TBX 的互转
- ✅ **标准兼容**：生成的 TBX 文件符合国际 TBX-Basic 规范
- ✅ **智能检测**：自动识别 Excel 文件格式，支持简单和标准两种格式
- ✅ **多语言支持**：支持任意数量的语言列
- ✅ **图形界面**：友好的 GUI 操作界面
- ✅ **详细日志**：转换过程透明化，便于问题排查

## TBX 规范说明

本工具生成的 TBX 文件严格遵循 **TBX-Basic** 国际标准：

### 技术规格

| 属性 | 值 |
|------|-----|
| 规范版本 | TBX-Basic (TBXBasiccoreStructV02.dtd) |
| XML 类型 | TBX-Basic |
| 编码 | UTF-8 |
| 语言代码 | 标准化：en → en-US, zh → zh-CN |
| 条目 ID 格式 | TE-001, TE-002, ... |

### 结构层次

```xml
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE martif SYSTEM "TBXBasiccoreStructV02.dtd">
<martif type="TBX-Basic" xml:lang="en">
  <martifHeader>
    <fileDesc>
      <titleStmt>
        <title>Terminology Database</title>
      </titleStmt>
      <sourceDesc>
        <p>Converted from Excel</p>
      </sourceDesc>
    </fileDesc>
    <encodingDesc>
      <p type="DCSName">TBXBasicXCSV02.xcs</p>
    </encodingDesc>
  </martifHeader>
  <text>
    <body>
      <termEntry id="TE-001">
        <langSet xml:lang="en-US">
          <ntig>
            <termGrp>
              <term>Institutional Review Board</term>
            </termGrp>
          </ntig>
        </langSet>
        <langSet xml:lang="zh-CN">
          <ntig>
            <termGrp>
              <term>机构审查委员会</term>
            </termGrp>
          </ntig>
        </langSet>
      </termEntry>
    </body>
  </text>
</martif>
```

## Excel 文件格式要求

### 格式一：标准格式（推荐）

使用语言代码作为列名前缀：

| 列名 | 说明 |
|------|------|
| `en_term` | 英文术语 |
| `zh_term` | 中文术语 |
| `en_termNote_status` | 英文术语状态注释 |
| `zh_descrip_definition` | 中文术语定义 |
| `en_term_2` | 英文第二个术语 |
| `entry_descrip_definition` | 条目级定义 |

**示例数据结构：**

| en_term | zh_term | en_termNote_status | entry_descrip_definition |
|---------|----------|--------------------| ----------------------- |
| Institutional Review Board | 机构审查委员会 | preferred | 负责审查临床试验的委员会 |
| IRB | 机构审查委员会 | abbreviation | IR |

### 格式二：简单格式（两列）

无需列名前缀，系统自动识别：

| EN | 中文 |
|----|------|
| Institutional Review Board | 机构审查委员会 |
| IRB | 机构审查委员会 |

**自动检测规则：**
- 列名包含 `en`、`EN`、`english` → 英文
- 列名包含 `zh`、`ZH`、`cn`、`CN`、`chinese`、`中文` → 中文
- 第一列默认为英文，第二列默认为中文

### 支持的字段类型

**术语级字段：**
- `term` - 术语文本
- `termNote_*` - 术语注释（`*` 为类型，如 `status`、`source`）
- `descrip_*` - 术语描述（`*` 为类型，如 `definition`、`context`）

**条目级字段：**
- `entry_descrip_*` - 条目级描述
- `entry_subject` - 主题/领域
- `entry_id` - 条目 ID

## 安装

### 环境要求

- Python 3.8+
- pandas
- openpyxl
- xlsxwriter
- tkinter（Python 内置）

### 安装步骤

1. 克隆或下载本项目
2. 安装依赖：
   ```bash
   pip install pandas openpyxl xlsxwriter
   ```
3. 运行程序：
   ```bash
   python tbx_to_excel_gui.py
   ```

## 使用方法

### 界面说明

程序主界面包含以下组件：
- **转换方向选择**：TBX → Excel 或 Excel → TBX
- **输入文件选择**：点击"浏览..."选择源文件
- **输出文件选择**：点击"浏览..."选择目标文件
- **开始转换**：执行转换操作
- **日志区域**：显示转换过程的详细信息
- **帮助按钮**：查看详细帮助文档

### 操作流程

#### TBX 转 Excel

1. 选择"TBX → Excel"转换方向
2. 点击"浏览..."选择 TBX 文件
3. 输出文件会自动生成（同一目录下，`.xlsx` 扩展名）
4. 点击"开始转换"按钮

#### Excel 转 TBX

1. 选择"Excel → TBX"转换方向
2. 点击"浏览..."选择 Excel 文件
3. 输出文件会自动生成（同一目录下，`.tbx` 扩展名）
4. 点击"开始转换"按钮

## 常见问题

### Q: Excel 转 TBX 失败怎么办？

**A:** 请检查 Excel 列名格式是否正确：
- 标准格式应使用 `语言代码_字段名` 格式
- 简单格式列名应包含语言标识（en/zh/中文等）

### Q: 中文显示乱码怎么办？

**A:** 确保 Excel 文件数据编码为 UTF-8 或 GBK。保存 Excel 文件时选择正确的编码格式。

### Q: 如何添加更多语言？

**A:** 在 Excel 中添加新列，使用 `语言代码_term` 格式（如 `fr_term`、`de_term`）。

### Q: 支持多术语条目吗？

**A:** 是的。使用编号格式：`语言代码_term_2`（表示该语言的第二个术语）

## 开发者

**Lingoes Family**
**Trae + Deepseek**
**Vibe Coding**

版本：1.0.0
发布日期：2026 年 5 月

## 技术支持

如有问题，请检查：
1. 输入文件格式是否符合要求
2. 文件路径是否包含特殊字符
3. 输出目录是否有写入权限

## 许可证

本项目仅供学习和研究使用。

## 更新日志

### v1.0.0 (2026-05)
- 初始版本发布
- 支持 TBX ↔ Excel 双向转换
- 符合 TBX-Basic 国际标准
- 支持简单和标准两种 Excel 格式
- 友好的 GUI 图形界面
- 详细的帮助文档
