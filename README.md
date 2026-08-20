## 功能 / Capabilities

### 中文

`exam-paper-analyzer` 用于组织和分析多年度大学课程考试题库。它可以：

- 建立或增量更新课程专属知识分类；
- 统计题型、分值、频率和年度趋势；
- 登记跨年份相似题和重复模式；
- 生成按知识点整理的练习索引；
- 为每个结论关联 `question_id`、原始来源文件和页码或其他定位信息；
- 生成 Excel 题库、Markdown 分析报告、审计摘要和待复核事项。

它只使用用户提供的结构化题库、Source Registry、课程大纲或教材资料，不把通用课程知识冒充为特定学校的考试证据。

### English

`exam-paper-analyzer` organizes and analyzes multi-year university course exam banks. It can:

- create or incrementally update a course-specific taxonomy;
- calculate question-type, score, frequency, and trend statistics;
- record cross-year similarities and repeated patterns;
- build a topic-based practice index;
- trace every conclusion to a `question_id`, source file, and page or other locator;
- produce an Excel question bank, Markdown analysis report, audit summary, and review queue.

It uses the user-provided structured question bank, Source Registry, syllabus, and textbook materials. General course knowledge is not presented as institution-specific exam evidence.

## 输入与输出 / Inputs and outputs

中文输入：

- Excel 或 CSV 题库；
- Source Registry；
- 课程大纲、教材目录或课程资料；
- 需要增量更新的既有题库。

输出：

- `exam-question-bank.xlsx`；
- `exam-analysis-report.md`；
- 知识点、重点、难点、常见错误和先修知识；
- 频率、分值、趋势、重复模式和练习索引；
- 审计摘要及 `VERIFIED`、`REVIEW_REQUIRED` 或 `BLOCKED` 状态。

English inputs:

- Excel or CSV question banks;
- Source Registry;
- Syllabi, textbook contents, or course materials;
- Existing archives requiring incremental updates.

Outputs may include:

- `exam-question-bank.xlsx`;
- `exam-analysis-report.md`;
- topic definitions, priorities, difficult points, common errors, and prerequisites;
- traceable frequency, score, trend, repeated-pattern, and practice-index results;
- an audit summary with an explicit final status.

## 边界 / Boundaries

- 不负责 OCR。
- 不默认解答题目。
- 不猜测缺失年份、来源、题目内容或分值。
- 不把重复上传误判为跨年份重复考题。
- 依赖或证据不足时必须报告 `BLOCKED` 或 `REVIEW_REQUIRED`。
- 不保证每个环境都具备 Excel 输出依赖。

It does not perform OCR, solve questions by default, guess missing source facts, confuse duplicate uploads with repeated exam questions, or claim complete spreadsheet delivery when dependencies are unavailable.

## 依赖预检 / Dependency preflight

```bash
python3 skills/exam-paper-analyzer/scripts/check_dependencies.py \
  --output /tmp/exam-paper-analyzer-dependencies.json
this is splendid, but i'm your father
