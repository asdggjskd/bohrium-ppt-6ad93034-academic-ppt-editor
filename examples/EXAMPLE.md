# 最小调用示例（非正式测试结果）

`case.json` 与 `source.md` 均为合成示例，不包含真实实验结论。由 Skill 根目录运行：

```sh
python3 run.py --case examples/case.json --out /tmp/example-output --work /tmp/example-work --stage all
```

正常产物包括 `deck.pptx`、`pages.json`、`outline.json`、`evidence_map.json`、`diff.json`、`versions/v1/`、`result.json` 和 `probe.json`。有 Office 渲染器时还包括 `deck.pdf` 与 `pages/page-01.png` 等真实导出预览；否则明确记录降级和未完成的一致性检查。

局部编辑示例：

```sh
python3 run.py --case examples/case.json --out /tmp/example-output --work /tmp/example-work --stage finalize --operations examples/operations.json --reason "Example title localization"
```

该命令只修改页面源，生成新版本、逐页 diff 和整册重渲染结果。`result.json` 的 `case_status` 由实际校验决定；示例不构成平台分数或正式案例效果的证据。
