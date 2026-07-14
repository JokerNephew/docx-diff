# Word DOCX 差异坐标工具

输入两个 `.docx` 文件的绝对路径或相对路径，输出可直接供前端使用的 JSON 差异结果，包括：

- `add`、`modify`、`delete`、`modify_paragraph`
- 左右文档各自独立的页码和多边形坐标
- 跨行、跨页的多个坐标框
- 页面图片路径和每页实际尺寸
- 稳定差异 ID
- 内容匹配置信度、坐标置信度
- 可选的大模型语义复核

工具比较的是逻辑内容，不按照相同页码、相同坐标或相同 Word Run 强行对齐。某个字段增长导致后续内容换行、换页时，未修改的后续内容不会被当成差异。

## 运行环境

- Python 3.10 或更高版本
- `lxml`
- `PyMuPDF`
- 文档渲染器二选一：
  - Windows 且安装 Microsoft Word：推荐 Word COM，版式与 Word 最一致；`pywin32` 会由 Windows 平台依赖自动安装
  - Linux、容器或无 Word 环境：LibreOffice
- 可选 OCR：Tesseract 5，并安装需要的语言包，例如 `chi_sim` 和 `eng`

安装核心功能：

```bash
pip install .
```

LangChain/DeepAgents 接入：

```bash
pip install ".[agent]"
```

运行测试还需要：

```bash
pip install ".[test]"
```

生产环境需要安装文档实际使用的字体。坐标和前端页面图片必须由同一次渲染产生，不能使用另一套 Word 转图片服务替换页面图片。

## 命令行使用

```bash
word-diff left.docx right.docx \
  --output-dir ./word-diff-result \
  --renderer auto
```

比较图片或扫描页中的文字：

```bash
word-diff left.docx right.docx \
  --ocr \
  --ocr-languages chi_sim+eng
```

相对路径按照进程当前工作目录解析。执行后输出 `result.json` 的路径。

需要直接打印 JSON：

```bash
word-diff left.docx right.docx --print-json
```

## Python 使用

```python
from word_diff_tool import compare_word_documents

result = compare_word_documents(
    "documents/left.docx",
    "documents/right.docx",
    output_dir="word_diff_output/example",
    renderer="auto",
    render_dpi=160,
)

print(result["summary"])
print(result["diffs"])
```

独立函数使用确定性算法，不调用大模型。

## LangChain / DeepAgents Tool

工具工厂接收 Agent 已经配置好的模型对象，因此不需要为本工具单独配置 API Key：

```python
from word_diff_tool import create_compare_word_documents_tool

compare_tool = create_compare_word_documents_tool(
    model=model,
    renderer="auto",
    render_dpi=160,
)

agent = create_deep_agent(
    model=model,
    tools=[compare_tool],
)
```

Agent 调用工具时可传入 `use_ocr=true` 和 `ocr_languages="chi_sim+eng"`。OCR 默认关闭。

大模型只会收到低置信度局部文本块，不会收到页面图片，也不会生成坐标。模型返回的块 ID 会经过白名单、重复占用和 JSON 结构校验；失败时自动回退到确定性结果。

## 核心处理流程

1. 从 DOCX OOXML 提取段落、表格单元格、页眉页脚、文本框、脚注和尾注。
2. 合并 Word Run，建立与版式无关的逻辑文本块。
3. 先用未变化文本建立锚点，再在锚点之间进行动态规划匹配。
4. 支持一对一、一对多、多对一的段落匹配及完全相同内容的移动识别。
5. 对匹配内容做字段级或词级差异分析。
6. 两份文档分别渲染为 PDF 和页面 PNG。
7. 可选 OCR 从页面图片中提取 PDF 文字层未覆盖的文字，避免重复识别普通正文。
8. 将逻辑字符范围映射到 PDF 或 OCR 边界框，再转换为页面图片像素坐标。
9. 输出经过固定结构整理的 JSON。

## 坐标规则

```json
{
  "coordinateSystem": {
    "unit": "px",
    "origin": "top-left",
    "pageIndexBase": 0,
    "polygonPointOrder": [
      "top-left",
      "top-right",
      "bottom-right",
      "bottom-left"
    ]
  }
}
```

一个差异可以有多个多边形：

```json
{
  "rightOrd": [
    [[0, 120, 1760], [0, 900, 1760], [0, 900, 1800], [0, 120, 1800]],
    [[1, 120, 80], [1, 680, 80], [1, 680, 120], [1, 120, 120]]
  ]
}
```

上述结果表示同一个右侧差异跨越两个页面。左右两侧的页码、坐标框数量和页面尺寸可以完全不同。

新增时 `leftOrd` 为空，删除时 `rightOrd` 为空。`leftAnchorOrd`、`rightAnchorOrd` 是前端连线和滚动定位使用的附近逻辑锚点，不冒充文字坐标。

每个页面的真实图片尺寸在以下位置返回：

```text
documents.left.pages[n].width
documents.left.pages[n].height
documents.right.pages[n].width
documents.right.pages[n].height
```

前端缩放页面图片时，按照当前显示尺寸与上述原始尺寸的比例同步缩放坐标。

## 主要输出字段

```json
{
  "summary": {"add": 0, "modify": 3, "delete": 0, "same": 0},
  "diffs": [
    {
      "leftOrd": [],
      "rightOrd": [],
      "leftAnchorOrd": [],
      "rightAnchorOrd": [],
      "transcription": {"left": "200", "right": "300"},
      "type": "modify",
      "filterType": "modify",
      "uniqueKey": "稳定 UUID",
      "leftDialogOpen": true,
      "rightDialogOpen": true,
      "matchConfidence": 0.98,
      "coordinateConfidence": 1.0
    }
  ]
}
```

完整结构见 `schemas/result.schema.json`。

`imgSrc` 当前返回本地页面图片路径。Web 服务需要将这些图片上传到自己的文件服务，然后将路径替换成 URL。

## 测试

安装测试依赖并运行自动化测试：

```bash
python -m unittest discover -s tests -v
```

以历史模板生成确定性的 DOCX 变体并输出 Precision/Recall 报告：

```bash
python -m qa.template_regression \
  --output qa-output/template-regression
```

输出目录包含：

- `samples/`：35 对由历史模板确定性生成的真实 `.docx` 变体
- `corpus-report.json`：逐用例和汇总 TP、FP、FN、Precision、Recall

语料将每个预期逻辑编辑作为 ground truth。重复文本只有命中正确的 OOXML `source path` 才计为 TP；命中相邻同文位置会同时产生 FP 和 FN。测试目标为 Precision 与 Recall 均为 100%。

当前回归覆盖：

- 历史模板全部 182 个非空逻辑块的短值、长值、超长多行值、删除，以及全部 183 个插入间隙（911 个单编辑场景）
- 固定随机种子的 1000 个多位置混合修改/删除场景
- Word Run 拆分、纯格式和分页变化不误报，段落拆分/合并与内容移动
- 普通与嵌套表格、整行新增、同单元格多段落、重复字段 occurrence
- 页眉、页脚、文本框、脚注、尾注、超链接、内容控件和修订内容
- `AlternateContent` 双分支文本框去重、内容控件包裹表格、特殊连字符和 `w:sym`
- 长重复文本坐标的单调不复用、真实字符覆盖率和低覆盖降级

## 当前边界

- 支持 `.docx`，不直接支持旧版二进制 `.doc`。
- Word 渲染会在隔离副本上进行；DOCX 外链资源仍需可访问。
- 默认比较文字、表格、页眉页脚、文本框、脚注和尾注。
- 纯字体、颜色、行距、分页和坐标变化不算内容差异。
- OCR 默认关闭；关闭时图片像素、图片内文字、公式图像和嵌入对象不比较，并写入 `warnings`。
- 开启 OCR 后，会比较页面图片中没有被 PDF 文字层覆盖的文字；需要自行安装相应的 Tesseract 语言包。
- OCR 比较的是识别文字，不比较图片本身的颜色、形状或像素变化。
- 特殊字体导致 PDF 文字层不可解析时，会尝试字符映射和 PDF 搜索；仍无法定位时返回空坐标和警告，不伪造坐标。
- OCR 结果受图片清晰度、字体和语言包影响，结果中会保留坐标置信度。
