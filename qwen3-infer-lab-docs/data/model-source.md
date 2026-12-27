# 模型与数据来源

## 模型

| 项 | 值 |
| --- | --- |
| 名称 | Qwen3-0.6B |
| 仓库 | https://huggingface.co/Qwen/Qwen3-0.6B（镜像：https://hf-mirror.com/Qwen/Qwen3-0.6B） |
| 许可 | Apache-2.0 |
| 权重文件 | `model.safetensors`，1433.7 MB |
| SHA256（权重） | `f47f71177f32bcd101b7573ec9171e6a57f4f4d31148d38e382306f42996874b` |
| 分词器 | `tokenizer.json` 10.9 MB，SHA256 `aeb13307a71acd8fe81861d94ad54ab689df773318809eed3cbe794b4492dae4` |
| 结构参数 | hidden 1024 / 28 层 / 16 头 / 8 KV 头 / head_dim 128 / FFN 3072 / vocab 151936 / rope_theta 1e6 / tied embedding |
| 获取方式 | `python scripts/fetch_model.py`（默认写入 `~/.cache/huggingface`） |
| 使用范围 | 仅用于本课程项目的推理性能实验，未再分发权重 |

## 评测输入

`data/prompts.jsonl`，全部为本项目自写文本（中文技术说明 + 一段 Python 代码 + 一句英文），
无第三方版权问题。基准实验统一使用 `bench-01`，按需截断/重复到 128 token；
正确性对拍使用 `eval-01` ~ `eval-04`。

## 参考实现（仅用于对拍）

- `transformers==4.51.3`（Qwen3 官方实现），Apache-2.0；
- 对拍脚本：`scripts/run_correctness.py`，只读取 logits，不参与被测路径。

## 本仓库代码许可

MIT（见核心仓库 `LICENSE`）。
