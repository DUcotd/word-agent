# benchmarks

独立 Benchmark 子项目（计划第 8 章）。**不依赖产品运行时代码**，只依赖 `@word-agent/protocol` 的类型与 `yaml`。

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
