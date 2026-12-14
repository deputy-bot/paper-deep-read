# 双篇对比表模板 — 两篇论文对比

> 当用户给出两篇论文时，在各自精读笔记之外，额外套用本模板生成对比表。
> 占位符 A / B 分别代表两篇论文。

---

# {{title_A}} vs {{title_B}} · 对比

## 基本信息

| 维度 | 论文 A | 论文 B |
|------|--------|--------|
| 标题 | {{title_A}} | {{title_B}} |
| 作者 | {{authors_A}} | {{authors_B}} |
| 发表 | {{venue_A}} | {{venue_B}} |
| 研究问题 | {{question_A}} | {{question_B}} |

## 方法对比

| 维度 | 论文 A | 论文 B |
|------|--------|--------|
| 核心思路 | {{approach_A}} | {{approach_B}} |
| 关键创新 | {{novelty_A}} | {{novelty_B}} |
| 关键公式 | {{formula_A}} | {{formula_B}} |
| 假设 | {{assumption_A}} | {{assumption_B}} |

## 实验对比

| 维度 | 论文 A | 论文 B |
|------|--------|--------|
| 数据集 | {{datasets_A}} | {{datasets_B}} |
| 基线 | {{baselines_A}} | {{baselines_B}} |
| 评价指标 | {{metrics_A}} | {{metrics_B}} |
| 关键数字 | {{numbers_A}} | {{numbers_B}} |
| 是否同数据集 | {{same_data}} | — |

## 复现对比

| 维度 | 论文 A | 论文 B |
|------|--------|--------|
| 数据公开 | {{data_open_A}} | {{data_open_B}} |
| 代码公开 | {{code_open_A}} | {{code_open_B}} |
| 超参数完整 | {{hp_A}} | {{hp_B}} |
| 复现难度 | {{difficulty_A}} | {{difficulty_B}} |

## 异同小结

**相同点**：
- {{same_1}}
- {{same_2}}

**不同点**：
- {{diff_1}}
- {{diff_2}}

**适用场景建议**：
- 选 A 当 ... {{scenario_A}}
- 选 B 当 ... {{scenario_B}}
