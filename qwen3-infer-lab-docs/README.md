# qwen3-infer-lab-docs（资料仓库）

《计算机组成与体系结构》课程项目 —— 题目（四）Qwen / Gemma 开源小模型推理优化的**资料仓库**：
设计文档、实验日志、原始数据、结果图表与最终报告。

核心仓库（代码 + commit 历史）：`qwen3-infer-lab`
本仓库只放文档、数据与报告，不含代码。

## 目录

| 路径 | 内容 |
| --- | --- |
| `docs/01-背景与选题.md` | 真实负载、选题理由、基础版/进阶版范围界定 |
| `docs/02-系统设计与优化方案.md` | 基线与优化阶梯、模块设计、关键实现决策 |
| `docs/03-实验设置与测法.md` | 软硬件环境、数据来源与许可、指标定义与统计口径 |
| `docs/04-结果与分析.md` | 原始数据表、Roofline 对照、逐项归因分析 |
| `docs/05-AI使用说明.md` | AI 参与的环节、用途与验证方式 |
| `docs/06-分工与提交清单.md` | 三人分工建议、提交前检查项 |
| `data/prompts.jsonl` | 评测输入文本（自写） |
| `data/model-source.md` | 权重出处、版本、SHA256、许可 |
| `results/` | `bench_raw.csv` / `bench_summary.csv` / `bench.json` / `machine.json` / `correctness.json` / 四张图 |
| `report/` | 项目报告 Word 源文件与 PDF 成品 |
| `tools/build_report.py` | 由数据自动生成报告 DOCX/PDF 的脚本（保证报告数字与原始数据一致） |

## 一句话结论

在 RTX 4060 Laptop 上，Qwen3-0.6B 单流解码从基线 23.3 tok/s 提升到 **121.9 tok/s（5.23×）**，
达到实测显存带宽下 Roofline 上限的 **76%**；批量 8 路聚合 **263 tok/s（11.3×）**。
关键结论：解码是带宽受限负载，但**真正的瓶颈是每步约 2000 次 kernel 启动**（Windows/WDDM 约 20 µs/次），
CUDA Graph 固化解码步比单纯换数据类型有效得多。
