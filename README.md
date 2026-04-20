# PPT Notes to Word — TommyProductivitySkills

> 将 PowerPoint（PPTX 或内嵌 PPT 的 Word 文档）导出为 Word 讲义，每页 = 高清幻灯片图片 + 完整备注文字（仿宋 16pt、首行缩进两字符、1.5 倍行距）。

---

## 触发词

「导出讲义」「PPT 转 Word 讲义」「PPT notes」「幻灯片导出 Word」

---

## 前置条件

### 字体要求

```bash
# 微软雅黑（LibreOffice 渲染用）
curl -L "https://raw.githubusercontent.com/fernvenue/microsoft-yahei/master/msyh.ttc" \
  -o ~/Library/Fonts/msyh.ttc
fc-cache -f

# 仿宋（备注用，macOS 通常自带）
fc-list | grep FangSong
```

### 依赖

```bash
pip3 install -r requirements.txt
```

---

## 快速使用

### 输入 1：原始 PPTX 文件

```bash
# 1. LibreOffice 导出 PDF
soffice --headless --convert-to pdf --outdir /tmp /path/to/input.pptx

# 2. 渲染幻灯片为高清 PNG（3x = 300dpi）
python3 scripts/render_slides.py /tmp/input.pdf /tmp/slides_out/

# 3. 提取完整备注
python3 scripts/extract_notes.py /tmp/input.pptx /tmp/notes.json

# 4. 生成 Word
python3 scripts/build_doc.py \
    --slides /tmp/slides_out/ \
    --notes /tmp/notes.json \
    --output /path/to/output.docx
```

### 输入 2：内嵌 PPT 的 DOCX 文件

```bash
# 1. 从 DOCX 提取内嵌幻灯片图片
python3 scripts/extract_embedded_slides.py /path/to/input.docx /tmp/slides_out/

# 2. 提取备注（用 DOCX 里的 embedded PPTX）
python3 scripts/extract_notes.py /path/to/input.docx /tmp/notes.json

# 3. 生成 Word
python3 scripts/build_doc.py \
    --slides /tmp/slides_out/ \
    --notes /tmp/notes.json \
    --output /path/to/output.docx
```

---

## 文件说明

```
ppt-notes-to-word/
├── SKILL.md                          ← Agent 使用说明
├── README.md                         ← 本文件
├── requirements.txt                  ← Python 依赖
└── scripts/
    ├── render_slides.py              ← PDF → 高清 PNG
    ├── extract_embedded_slides.py    ← DOCX 内嵌 PPT → 图片
    ├── extract_notes.py              ← PPTX → 完整备注 JSON
    └── build_doc.py                  ← 生成 Word 讲义
```

---

## Word 输出格式规范

| 元素 | 格式 |
|------|------|
| 幻灯片图片 | 居中，宽 6 英寸（≈15.24cm），保持比例 |
| 图片标题 | `【投影片 N】`，11pt，微软雅黑 Bold |
| 备注字体 | 仿宋 16pt，黑色 |
| 备注行距 | 1.5 倍（360 twips）|
| 备注缩进 | 首行缩进两字符 |
| 备注分段 | 保留原 PPT 备注段落结构 |

---

## 已知限制

- **LibreOffice DPI 不可控**：渲染倍数补偿（`--scale 3` = 300dpi）
- **系统必须有微软雅黑**：否则 LibreOffice fallback 导致字体失真
- **PyMuPDF 警告可忽略**：`MuPDF error: format error: No common ancestor in structure tree` 不影响渲染结果

---

## License

MIT
