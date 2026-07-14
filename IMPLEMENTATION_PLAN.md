# Implementation Plan

## Initial State

0.2.0 最小发布包包含解析、匹配、渲染、坐标、OCR 和 DeepAgents/LangChain 工具接口，但不包含任何测试。核心源码与相邻 0.3.0 的非 Web 部分相同。工作区不是 Git 仓库，因此以文件清单、测试输出和指标报告作为变更证据。

## TODO

- 无。

## IN PROGRESS

- 无。

## DONE

- [x] 检查工作区、项目布局、相邻版本和现有测试状态。
- [x] 编写质量规格和验收标准。
- [x] 建立 35 对核心模板语料、911 个位置/长度穷举样例和固定种子混合变更计分器。
- [x] 修复 `AlternateContent`、透明 OOXML 包装层、嵌套表格、可见特殊字符和文本框重复解析。
- [x] 修复重复文本 occurrence/path 对齐与同路径替换归并。
- [x] 修复超长重复文本坐标的非单调复用、覆盖率虚高和页眉/页脚表格分页定位。
- [x] 验证 DeepAgents/LangChain 工具 schema、默认参数、OCR 传参和 LLM 非法返回回退。
- [x] 将 Word COM 渲染隔离到带硬超时、精确 PID 清理和同步文件预复制的子进程。
- [x] 完成真实 Word 渲染/坐标端到端测试、38 项自动化测试与编译检查。
- [x] 更新 README、Windows `pywin32` 平台依赖，重建并隔离安装 wheel。

## BLOCKED

- 无。

## DISCOVERIES

- 发布包没有 `tests/` 或 `qa/`，README 中描述的 51 对语料并未随最小包提供。
- 0.3.0 的核心 Python 文件与 0.2.0 相同，只有 `__init__.py`/Web 层差异，不能作为独立质量证据。
- 工作区根目录不是 Git 仓库，不能依赖 `git diff` 复核。
- 真实 Word 渲染表明重复超长文本可能在 `chunk_character_map` 中回退复用旧位置，并把不完整定位误计为高覆盖率；需强制单调、不复用并按目标字符覆盖降置信度。
- 历史模板 911 个位置/长度扫查中，内容事件数均检出，但 6 个重复值删除对齐到了相邻同文块；Precision/Recall 必须包含 occurrence/path 正确性。
- 本机真实 Word self-compare 曾在第二次渲染中挂起超过 120 秒，左 PDF 已生成但右侧无输出；优化前的 `timeout_seconds` 未作用于 Word COM，会无限阻塞 DeepAgents 调用并遗留 WINWORD 进程。
- 优化前的 wheel 核心依赖没有 `pywin32`；Windows 用户按 README 执行 `pip install .` 或 `.[agent]` 后可能既无 Word COM 支持也无 LibreOffice，发布物并非开箱可用。
- 修复后，核心 35 对语料为 TP=32、FP=0、FN=0；911 个位置/长度样例为 TP=911、FP=0、FN=0；固定种子 1000 个混合样例为 TP=4927、FP=0、FN=0。
- 另外四组固定种子混合扫描均为 100% Precision/Recall；它们验证了当前模板及生成变体，不代表对任意未知 DOCX 的统计保证。
- 真实 Word 端到端样例成功渲染左右各 3 页，检测到唯一修改，左右坐标均由 `block_character_map` 定位且置信度为 1.0；退出后未残留此次启动的 WINWORD 进程。
- 源文件位于同步目录时，Word 直接打开可能挂起；先复制到无侧车文件的临时目录可稳定渲染，因此该步骤已内置在 COM helper。
- 本机未安装 Tesseract，OCR 分支只做了参数/失败路径测试；图片像素、公式和嵌入对象仍属于默认内容差异范围之外。
