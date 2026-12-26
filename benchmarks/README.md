# benchmarks

独立 Benchmark 子项目（计划第 8 章）。**不依赖产品运行时代码**，只依赖 `@word-agent/protocol` 的类型与 `yaml`。

## 当前状态（截至 2026-12-26）

- 最新报告 `reports/latest.md` / `reports/latest.json`（由 `pnpm bench` 重新生成）：**26 个用例全部跳过（`skipped: no-word-host`），实际执行 0，通过 0，失败 0，结论 `unverified`**。
- `unverified` **不等于通过**；在配置真实 Word 宿主并实际执行全部用例之前，0.2.0 发布说明必须保留「benchmarks 0/26 未验证」。
- 刷新方式：设置 `WAI_BENCH_HOST_URL`（真实 Word 中运行的宿主的 URL）与 `WAI_BENCH_HOST_TOKEN`，再运行 `pnpm bench`。没有宿主时命令按约定以退出码 2 结束，并写出 `unverified` 报告。
- `reports/` 下的 `latest.json` / `latest.md` 被 `.gitignore` 忽略，不入库；以上数字来自本次实跑输出。

## 目录

| 路径 | 说明 |
|---|---|
| `cases/*.yaml` | 用例定义，格式见计划 8.5 |
| `fixtures/*.docx` | 由 `tools/fixtures/Generate-Fixtures.py` 生成的测试文档 |
| `reports/latest.json` / `latest.md` | 最近一次运行结果 |
| `src/loader.ts` | 用例加载与严格校验 |
| `src/runner.ts` | 执行器（含 no-word-host 跳过语义） |
| `src/report.ts` | 报告生成（通过率 / P50 / P95 / 失败分类） |
| `src/run.ts` | CLI 入口 |
| `src/adapters/wordHost.ts` | 真实 Word 宿主适配器（HTTP） |

## 运行

```powershell
# 生成 / 重新生成 fixture（需要带 python-docx 的解释器）
& 'C:\Users\<user>\AppData\Local\Programs\Python\Python313\python.exe' ..\tools\fixtures\Generate-Fixtures.py

# 跑全部用例（需要真实 Word 宿主）
$env:WAI_BENCH_HOST_URL = 'http://127.0.0.1:5199'
$env:WAI_BENCH_HOST_TOKEN = '<宿主 token>'
node --experimental-strip-types src/run.ts
```

## 退出码

| 码 | 含义 |
|---|---|
| 0 | 全部执行且通过 |
| 1 | 有失败 / 错误 / 超时 |
| 2 | 未验证：没有任何用例真正执行（通常是 `no-word-host`） |

## 重要约定

- **目标不可用一律 `skipped: "no-word-host"`，绝不伪造通过。** 报告结论会是 `unverified`。
- 用例 `expect` 中的 `"unchanged"` 需要基线值；没有基线即判定失败（无法证明未变）。
- `{min,max}` 形式的期望值按数值区间断言，用于"页数在 25~45 之间"这类无法写死的指标。
- 未知字段会被拒绝：拼错的字段（例如 `preconditons`）会让用例"看起来通过"，必须报错。
