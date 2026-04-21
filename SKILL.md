---
name: md-to-docx
description: >
  将 Markdown 文件转换为正式 Word 文档（.docx）。当用户上传或提供 Markdown 内容，
  并要求"转成 Word"、"导出文档"、"做成 Word"、"生成 docx"等时触发。
  适用于培训材料、报告、方案、课程清单等正式文档的格式化输出。
  始终使用此 skill 来处理 Markdown → Word 的转换，即使用户只是说"帮我做成 Word"。
---

# Markdown -> Word 文档转换

## 概述

使用 `docx` npm 包将结构化 Markdown 内容转换为带格式的专业 Word 文档。
全文使用宋体，黑色为主色调，无彩色。

---

## 执行顺序

| 步骤 | 操作 |
|------|------|
| 1. 内容预处理 | 读取 Markdown，执行编码与符号修正（见下方） |
| 2. 分析结构 | 识别标题层级、列表、表格、段落 |
| 3. 生成脚本 | 按照本 skill 的模板编写 Node.js 脚本 |
| 4. 执行输出 | 运行脚本，复制到 /mnt/user-data/outputs/ |

---

## 第一步：编码与符号预处理

**在生成任何脚本之前，必须先完成以下检查与修正。**

### 1.1 乱码检测

若文本中出现以下特征，说明存在编码错误，需重新以正确编码读取文件：

- 出现 a, E, (tm), i3 等拉丁字母混杂序列 -> UTF-8 被错误解析为 Latin-1
- 出现大量 ? 替换中文字符 -> 编码丢失
- 出现 \x84, \x92 等十六进制转义 -> 字节流未正确解码

修正方式（bash）：

```bash
# 检测文件编码
file -i 原始文件.md
python3 -c "import chardet; print(chardet.detect(open('原始文件.md','rb').read()))"

# 以正确编码重新读取后保存为 UTF-8（示例：GBK -> UTF-8）
python3 -c "open('out.md','w',encoding='utf-8').write(open('原始文件.md',encoding='gbk').read())"
```

### 1.2 符号统一修正

在将文本内容写入 JS 脚本之前，用以下 Python 函数做规范化处理。
代码块（三个反引号包围的区域）内的内容跳过替换。

```python
import re

def clean_text(text):
    # 保护代码块，跳过替换
    code_blocks = {}
    def protect(m):
        key = f'__CODE_{len(code_blocks)}__'
        code_blocks[key] = m.group(0)
        return key
    text = re.sub(r'```[\s\S]*?```', protect, text)

    # 成对直引号 -> 中文弯引号
    text = re.sub(r'"([^"\n]{0,80})"', '\u201c\\1\u201d', text)
    text = re.sub(r"'([^'\n]{0,80})'", '\u2018\\1\u2019', text)

    # 破折号规范化
    text = text.replace('--', '\u2014')
    text = re.sub(r'(?<=[\u4e00-\u9fff]) - (?=[\u4e00-\u9fff])', '\u2014', text)

    # 省略号规范化
    text = text.replace('......', '\u2026\u2026')
    text = text.replace('...', '\u2026')

    # HTML 实体还原
    entities = {
        '&amp;': '&', '&lt;': '<', '&gt;': '>',
        '&nbsp;': ' ', '&#x2019;': '\u2019',
        '&#x201c;': '\u201c', '&#x201d;': '\u201d',
        '&ldquo;': '\u201c', '&rdquo;': '\u201d',
    }
    for entity, char in entities.items():
        text = text.replace(entity, char)

    # 还原代码块
    for key, val in code_blocks.items():
        text = text.replace(key, val)

    return text
```

### 1.3 残留 Markdown 语法处理

检查并处理未转换的原始 Markdown 语法：

| 残留语法 | 处理方式 |
|----------|----------|
| `**文字**` | 提取文字，TextRun 设 `bold: true` |
| `*文字*` | 提取文字，TextRun 设 `italics: true` |
| `` `代码` `` | 提取文字，保持原样 |
| `[文字](链接)` | 仅保留文字 |
| `---` 分隔线 | 转为带底边框的空段落，或忽略 |
| `> 引用` | 去掉 `> `，用斜体灰色段落渲染 |

---

## 文档样式规范

### 页面设置（A4）

```javascript
properties: {
  page: {
    size: { width: 11906, height: 16838 },
    margin: { top: 1440, right: 1440, bottom: 1440, left: 1800 }
  }
}
```

内容宽度 = 11906 - 1440 - 1800 = **8666 DXA**

### 颜色方案（黑灰）

| 元素 | HEX | 说明 |
|------|-----|------|
| 标题、正文 | `000000` | 纯黑 |
| 斜体注释 | `555555` | 深灰 |
| 页眉/页脚文字 | `888888` | 中灰 |
| 分隔线、表格边框 | `AAAAAA` | 浅灰 |
| 信息表头（深） | `333333` | 深灰，白字 |
| 信息表头（浅交替） | `555555` | 中灰，白字 |
| 特性表左列（深） | `EEEEEE` | 极浅灰，黑字 |
| 特性表左列（浅交替） | `F8F8F8` | 近白，黑字 |

### 字体

**全文统一宋体**，脚本中字体名使用 Unicode 转义 `'\u5b8b\u4f53'` 避免编码问题。

| 元素 | size | 磅值 |
|------|------|------|
| 封面主标题 | 56 | 28pt |
| H1 | 32 | 16pt |
| H2 | 28 | 14pt |
| H3 | 24 | 12pt |
| 正文 | 22 | 11pt |
| 页眉/页脚 | 18 | 9pt |

---

## 脚本模板

### 基础引用与工具函数

```javascript
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, LevelFormat, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, Header, Footer, PageNumber
} = require('docx');
const fs = require('fs');

const CW = 8666;
const bd = { style: BorderStyle.SINGLE, size: 1, color: 'AAAAAA' };
const bAll = { top: bd, bottom: bd, left: bd, right: bd };
const q = (s) => '\u201c' + s + '\u201d';

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 400, after: 200 },
    children: [new TextRun({ text, bold: true, size: 32, font: '\u5b8b\u4f53', color: '000000' })]
  });
}
function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 280, after: 140 },
    children: [new TextRun({ text, bold: true, size: 28, font: '\u5b8b\u4f53', color: '000000' })]
  });
}
function h3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 180, after: 80 },
    children: [new TextRun({ text, bold: true, size: 24, font: '\u5b8b\u4f53', color: '000000' })]
  });
}
function p(text, opts) {
  opts = opts || {};
  return new Paragraph({
    spacing: { before: 60, after: 60, line: 360 },
    alignment: opts.align || AlignmentType.JUSTIFIED,
    children: [new TextRun(Object.assign({ text, size: 22, font: '\u5b8b\u4f53', color: '000000' }, opts.run || {}))]
  });
}
function bl(text, level) {
  return new Paragraph({
    numbering: { reference: 'bullets', level: level || 0 },
    spacing: { before: 40, after: 40, line: 340 },
    children: [new TextRun({ text, size: 22, font: '\u5b8b\u4f53', color: '000000' })]
  });
}
function empty() {
  return new Paragraph({ spacing: { before: 60, after: 60 }, children: [] });
}
```

### numbering 配置

```javascript
numbering: {
  config: [
    { reference: 'bullets', levels: [
      { level: 0, format: LevelFormat.BULLET, text: '\u25CF', alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
      { level: 1, format: LevelFormat.BULLET, text: '\u25CB', alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 1080, hanging: 360 } } } }
    ]}
  ]
}
```

### styles 配置

```javascript
styles: {
  default: { document: { run: { font: '\u5b8b\u4f53', size: 22, color: '000000' } } },
  paragraphStyles: [
    { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
      run: { size: 32, bold: true, font: '\u5b8b\u4f53', color: '000000' },
      paragraph: { spacing: { before: 400, after: 200 }, outlineLevel: 0 } },
    { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
      run: { size: 28, bold: true, font: '\u5b8b\u4f53', color: '000000' },
      paragraph: { spacing: { before: 280, after: 140 }, outlineLevel: 1 } },
    { id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true,
      run: { size: 24, bold: true, font: '\u5b8b\u4f53', color: '000000' },
      paragraph: { spacing: { before: 180, after: 80 }, outlineLevel: 2 } },
  ]
}
```

### 页眉/页脚

```javascript
headers: {
  default: new Header({
    children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: 'AAAAAA' } },
      spacing: { before: 0, after: 120 },
      children: [new TextRun({ text: '\u6587\u6863\u6807\u9898', size: 18, font: '\u5b8b\u4f53', color: '888888' })]
    })]
  })
},
footers: {
  default: new Footer({
    children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      border: { top: { style: BorderStyle.SINGLE, size: 2, color: 'AAAAAA' } },
      spacing: { before: 120, after: 0 },
      children: [
        new TextRun({ text: '\u7b2c ', size: 18, font: '\u5b8b\u4f53', color: '888888' }),
        new TextRun({ children: [PageNumber.CURRENT], size: 18, color: '888888' }),
        new TextRun({ text: ' \u9875', size: 18, font: '\u5b8b\u4f53', color: '888888' })
      ]
    })]
  })
}
```

### 信息表（深灰表头，白字，适合基本信息罗列）

```javascript
function infoTable(rows) {
  return new Table({
    width: { size: CW, type: WidthType.DXA },
    columnWidths: [1800, CW - 1800],
    rows: rows.map(function(r, i) {
      var fill = (i % 2 === 0) ? '333333' : '555555';
      return new TableRow({ children: [
        new TableCell({
          borders: bAll, width: { size: 1800, type: WidthType.DXA },
          shading: { fill: fill, type: ShadingType.CLEAR },
          margins: { top: 100, bottom: 100, left: 150, right: 150 },
          verticalAlign: VerticalAlign.CENTER,
          children: [new Paragraph({ alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: r.label, bold: true, size: 22, font: '\u5b8b\u4f53', color: 'FFFFFF' })] })]
        }),
        new TableCell({
          borders: bAll, width: { size: CW - 1800, type: WidthType.DXA },
          margins: { top: 100, bottom: 100, left: 150, right: 150 },
          children: [new Paragraph({ children: [new TextRun({ text: r.value, size: 22, font: '\u5b8b\u4f53', color: '000000' })] })]
        })
      ]});
    })
  });
}
```

### 特性表（浅灰左列，黑字，适合功能/特点描述）

```javascript
function featureTable(rows) {
  return new Table({
    width: { size: CW, type: WidthType.DXA },
    columnWidths: [1800, CW - 1800],
    rows: rows.map(function(r, i) {
      var fill = (i % 2 === 0) ? 'EEEEEE' : 'F8F8F8';
      return new TableRow({ children: [
        new TableCell({
          borders: bAll, width: { size: 1800, type: WidthType.DXA },
          shading: { fill: fill, type: ShadingType.CLEAR },
          margins: { top: 100, bottom: 100, left: 150, right: 150 },
          verticalAlign: VerticalAlign.CENTER,
          children: [new Paragraph({ alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: r.label, bold: true, size: 22, font: '\u5b8b\u4f53', color: '000000' })] })]
        }),
        new TableCell({
          borders: bAll, width: { size: CW - 1800, type: WidthType.DXA },
          margins: { top: 100, bottom: 100, left: 150, right: 150 },
          children: [new Paragraph({ children: [new TextRun({ text: r.value, size: 22, font: '\u5b8b\u4f53', color: '000000' })] })]
        })
      ]});
    })
  });
}
```

### 多列表格（带表头，自动计算列宽）

```javascript
function createFullTable(headers, rows) {
  const colCount = headers.length;
  const colWidth = Math.floor(CW / colCount);
  
  const headerCells = headers.map(h => {
    return new TableCell({
      borders: bAll, width: { size: colWidth, type: WidthType.DXA },
      shading: { fill: '333333', type: ShadingType.CLEAR },
      margins: { top: 100, bottom: 100, left: 150, right: 150 },
      verticalAlign: VerticalAlign.CENTER,
      children: [new Paragraph({ alignment: AlignmentType.CENTER, children: h })]
    });
  });
  
  const tableRows = [new TableRow({ children: headerCells })];
  
  rows.forEach((row, i) => {
    const fill = (i % 2 === 0) ? 'F8F8F8' : 'EEEEEE';
    const dataCells = row.map(cellRuns => {
      return new TableCell({
        borders: bAll, width: { size: colWidth, type: WidthType.DXA },
        shading: { fill: fill, type: ShadingType.CLEAR },
        margins: { top: 100, bottom: 100, left: 150, right: 150 },
        children: [new Paragraph({ children: cellRuns })]
      });
    });
    tableRows.push(new TableRow({ children: dataCells }));
  });
  
  return new Table({
    width: { size: CW, type: WidthType.DXA },
    rows: tableRows
  });
}
```

### 封面标题块

```javascript
new Paragraph({
  alignment: AlignmentType.CENTER,
  spacing: { before: 800, after: 160 },
  children: [new TextRun({ text: '\u4e3b\u6807\u9898', size: 56, bold: true, font: '\u5b8b\u4f53', color: '000000' })]
}),
new Paragraph({
  alignment: AlignmentType.CENTER,
  spacing: { before: 0, after: 160 },
  children: [new TextRun({ text: '\u526f\u6807\u9898', size: 56, bold: true, font: '\u5b8b\u4f53', color: '000000' })]
}),
new Paragraph({
  alignment: AlignmentType.CENTER,
  spacing: { before: 0, after: 600 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: '333333' } },
  children: [new TextRun({ text: '\u673a\u6784\u540d\u79f0', size: 24, font: '\u5b8b\u4f53', color: '333333' })]
}),
```

### 脚本收尾

```javascript
Packer.toBuffer(doc).then(function(buf) {
  fs.writeFileSync('/home/claude/output.docx', buf);
  console.log('Done');
}).catch(function(e) { console.error(e); process.exit(1); });
```

---

## 关键注意事项

### 中文引号嵌套（最常见报错）

```javascript
// 错误：双引号嵌套
p("项目以"三位一体"模式")

// 正确：Unicode 转义
p('\u9879\u76ee\u4ee5\u201c\u4e09\u4f4d\u4e00\u4f53\u201d\u6a21\u5f0f')

// 正确：q() 拼接
p('\u9879\u76ee\u4ee5' + q('\u4e09\u4f4d\u4e00\u4f53') + '\u6a21\u5f0f')
```

常用特殊字符：

| 字符 | Unicode |
|------|---------|
| `"` | `\u201c` |
| `"` | `\u201d` |
| `'` | `\u2018` |
| `'` | `\u2019` |
| `—` | `\u2014` |
| `…` | `\u2026` |
| `宋体` | `\u5b8b\u4f53` |

### 中文内容编码

脚本中所有中文文本使用 Unicode 转义。生成转义的 bash 命令：

```bash
python3 -c "
text = '需要转义的文字'
print(''.join(f'\\\\u{ord(c):04x}' if ord(c) > 127 else c for c in text))
"
```

### 其他常见错误

```javascript
// 错误：硬编码 bullet 字符
new Paragraph({ children: [new TextRun('- 列表项')] })
// 正确：使用 numbering
new Paragraph({ numbering: { reference: 'bullets', level: 0 }, ... })

// 错误：表格缺单元格宽度，或使用 PERCENTAGE
new TableCell({ ... })
// 正确：表格和 TableCell 都设 DXA 宽度
new TableCell({ width: { size: 1800, type: WidthType.DXA }, ... })

// 错误：ShadingType.SOLID 会变黑
shading: { fill: 'EEEEEE', type: ShadingType.SOLID }
// 正确
shading: { fill: 'EEEEEE', type: ShadingType.CLEAR }

// 错误：深色背景未将文字设为白色
new TextRun({ text: '深色背景', color: '000000' })
// 正确：深色背景应配白色文字
new TextRun({ text: '深色背景', color: 'FFFFFF' })

// 错误：把 Markdown 的表格格式分割行（---|---）直接当成数据渲染
// 正确：在解析 Markdown 行时应当检测并跳过格式分割行
```

---

## Markdown 结构映射

| Markdown 元素 | Word 映射 |
|--------------|-----------|
| `# 标题` | `h1()` |
| `## 标题` | `h2()` |
| `### 标题` | `h3()` |
| 正文段落 | `p()` |
| `- 列表项` | `bl(text, 0)` |
| `  - 子列表` | `bl(text, 1)` |
| `> 引用` | `p(text, { run: { italics: true, color: '555555' } })` |
| `**文字**` | `TextRun({ text, bold: true })` |
| 键值对信息块 | `infoTable([{ label, value }])` |
| 特性/功能对照 | `featureTable([{ label, value }])` |
| 空行 | `empty()` |
| 多列 Markdown 表格 | `createFullTable(headers, rows)` |

---

## 执行命令

```bash
npm install -g docx
node /home/claude/gen_doc.js
cp /home/claude/output.docx '/mnt/user-data/outputs/文件名.docx'
```
