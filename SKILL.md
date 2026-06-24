---
name: exam-study-guide-generator
description: "从往年试卷(PDF/Word/扫描件)和复习PPT中提取内容，自动生成结构化复习宝典Word文档。适用于任何课程的考前冲刺复习。"
version: 1.0.0
author: Hermes Agent
license: MIT
platforms: [windows, macos, linux]
metadata:
  hermes:
    tags: [exam, study, OCR, PPT, PDF, Word, 复习, 试卷]
    related_skills: [ocr-and-documents, powerpoint]
---

# 试卷分析 + 复习宝典生成器

根据往年试卷和复习PPT，自动生成包含**知识点讲解 + 例题解析 + 背诵清单**的Word复习宝典。

## 适用场景

- 有往年试卷（PDF/Word/扫描件）
- 有老师给的复习PPT（PDF/PPTX）
- 需要一份从零开始的复习资料
- 课程偏工科（微机原理、电路、数字电子等）

## 整体流程

```
试卷(PDF/Word) → OCR提取题目 → 分析考点频率
                                        ↓
复习PPT(PDF/PPTX) → 提取知识点 → 对比试卷考点 → 生成Word宝典
                                        ↓
                              补充PPT有但试卷未覆盖的内容
```

## 第一步：试卷OCR提取

### 文字型PDF（有可选中文字）
```python
import pymupdf
doc = pymupdf.open("exam.pdf")
for page in doc:
    print(page.get_text())
```

### 扫描型PDF（图片，无法选中文字）
优先用 `rapidocr_onnxruntime`（百度PaddleOCR模型 + ONNX推理，兼容性好）：
```bash
pip install rapidocr_onnxruntime
```
```python
from rapidocr_onnxruntime import RapidOCR
ocr = RapidOCR()
result, _ = ocr("scanned_page.png")
for line in result:
    print(line[1])  # line[1]是文字，line[0]是坐标
```

### Word文档(.doc)
```bash
pip install python-docx
```
```python
from docx import Document
doc = Document("exam.doc")
for para in doc.paragraphs:
    print(para.text)
```

### Word老格式(.doc)兼容
python-docx只支持.docx。对于.doc文件：
1. 用pymupdf尝试（有时也能读）
2. 用系统安装的LibreOffice转换：`soffice --headless --convert-to docx exam.doc`
3. 如果都不行，提示用户手动另存为.docx

### 扫描PDF → 图片 → OCR流程
```python
import pymupdf, os

# 1. PDF页面导出为PNG（300 DPI）
doc = pymupdf.open("scanned_exam.pdf")
os.makedirs("pages", exist_ok=True)
for i, page in enumerate(doc):
    pix = page.get_pixmap(dpi=300)
    pix.save(f"pages/p{i:02d}.png")

# 2. RapidOCR逐页识别
from rapidocr_onnxruntime import RapidOCR
ocr = RapidOCR()
for i in range(len(doc)):
    result, _ = ocr(f"pages/p{i:02d}.png")
    lines = [line[1] for line in result] if result else []
    with open(f"results/p{i:02d}.txt", "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
```

## 第二步：复习PPT提取

PPT通常导出为PDF，用pymupdf直接提取文字：
```python
import pymupdf
doc = pymupdf.open("review_ppt.pdf")
for page in doc:
    text = page.get_text().strip()
    if text:
        print(text)
```

如果是.pptx文件：
```bash
pip install python-pptx
```
```python
from pptx import Presentation
prs = Presentation("review.pptx")
for slide in prs.slides:
    for shape in slide.shapes:
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                print(para.text)
```

## 第三步：考点分析

从OCR结果中识别题型和考点：

1. **分类题目**：按「填空/判断/选择/简答/编程/设计」分组
2. **提取考点关键词**：每个题目标注涉及的知识点
3. **统计频率**：哪些知识点出现次数最多 = 必考内容
4. **与PPT对照**：PPT有但试卷未考的 = 可能是下一次的考点

## 第四步：生成Word宝典

### 文档结构模板

```
封面：课程名 + 考前冲刺复习宝典
使用说明

第一章 [高频考点1]
  1.1 知识点（用表格、列表清晰呈现）
  1.2 例题
    - 原卷题（来自往年试卷，标注年份）
    - 练习题（自己出的，难度适中）
    每题配：【答案】+【解析】+ 答题过程
  1.3 背诵清单（【必背】标记，考前反复看）

第二章 [高频考点2]
  ...同上结构...

第N章 编程/计算大题专练
  - 按题型分类，每种给「模板代码/解题步骤」
  - 考试直接套模板

附录 速查表
  - 关键寄存器/地址/公式一览表
```

### Word生成代码框架
```python
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn

doc = Document()

# 设置默认字体
style = doc.styles["Normal"]
style.font.name = "宋体"
style.font.size = Pt(11)
style.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
style.paragraph_format.line_spacing = 1.5

# 颜色标记体系
# 绿色 = 答案
# 红褐色 = 解析
# 深红色 = 必背
# 蓝色 = 技巧/口诀

def add_memorize(text):
    """必背知识点 - 深红色加粗"""
    p = doc.add_paragraph()
    run = p.add_run("【必背】" + text)
    run.bold = True
    run.font.color.rgb = RGBColor(139, 0, 0)
    run.font.size = Pt(12)

def add_answer(text):
    """答案 - 绿色加粗"""
    p = doc.add_paragraph()
    run = p.add_run("【答案】" + text)
    run.font.color.rgb = RGBColor(0, 128, 0)
    run.bold = True

def add_analysis(text):
    """解析 - 红褐色"""
    p = doc.add_paragraph()
    run = p.add_run("【解析】")
    run.bold = True
    run.font.color.rgb = RGBColor(165, 42, 42)
    p.add_run(text)

def add_tip(text):
    """技巧 - 蓝色斜体"""
    p = doc.add_paragraph()
    run = p.add_run("【技巧】" + text)
    run.font.color.rgb = RGBColor(0, 100, 200)
    run.italic = True
```

## 第五步：PPT对照补充

生成宝典后，逐章与PPT内容比对：
1. PPT有且宝典已覆盖 → ✅ 无需修改
2. PPT有但宝典缺失 → 生成「补充篇」文档，紫色【新增】标记
3. 宝典有但PPT没讲 → 可能是老师不考的内容，标注为低优先级

## 注意事项

### OCR质量
- 扫描件DPI至少300，否则中文识别率低
- RapidOCR对印刷体中文效果好，手写体差
- 数学公式和电路图OCR效果差，需要人工校对

### Word排版
- 用 `python-docx` 的 `add_table()` 画表格（寄存器位定义、地址速查等）
- 大段代码用等宽字体（Consolas）
- 中文字体用宋体/黑体，通过 `qn("w:eastAsia")` 设置
- 每章之间 `doc.add_page_break()` 分页

### 路径含空格
- Windows路径有空格时，用原始字符串 `r"C:\path with spaces\file.docx"`
- PowerShell写Python脚本时，用 `Out-File -Encoding utf8` 而非内联

### 大文件处理
- 如果PPT/试卷很多，先并行提取所有文件的文本
- 再统一分析，避免反复IO
