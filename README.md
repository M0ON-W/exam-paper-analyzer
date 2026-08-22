# Exam Paper Analyzer

从多份大学试卷建立可追溯题库，并按用户要求分析知识点、分值、题型、年度变化或重复模式。

默认采用最小可用流程：保留题目、来源定位、年份、知识点和复核状态，只生成用户需要的表格、索引或报告。统计只使用能够追溯到原卷的可靠记录；看不清的内容标记 `[待人工确认]`，不猜测，也不默认生成答案。

本技能不强制十二张工作表、固定评分公式、manifest、哈希、依赖预检或审计报告。已有项目需要兼容旧格式，或用户明确要求更完整的归档时，才按需使用仓库中的参考资料与脚本。

## English

Build a traceable question bank from multiple university exam papers and produce only the requested topic, score, question-type, trend, or repeated-pattern analysis.

The default workflow keeps the smallest useful set of source-linked question records. It does not impose a fixed workbook, scoring formula, manifest, hash set, preflight, or audit report. Unreadable content remains marked for review, and answers are not generated unless requested.
