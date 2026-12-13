# 可复用工作流（合成示例，非正式测试答案）

以下命令均从 Skill 根目录执行，输入为本目录的合成材料。`/tmp/ppt-demo` 与 `/tmp/ppt-work` 可替换为其他空目录；Windows 下可使用等价的本地路径。

## 1. 从材料生成一版可编辑稿

```sh
python3 run.py --case examples/case.json --out /tmp/ppt-demo --work /tmp/ppt-work --stage prepare
```

检查 `/tmp/ppt-work/pages.json` 与 `/tmp/ppt-work/source_text.json`。实际使用时，Agent 应依据原文在此阶段修改页面主张、要点、证据、图表和备注；不要从文件名或既有知识补写内容。然后执行：

```sh
python3 run.py --case examples/case.json --out /tmp/ppt-demo --work /tmp/ppt-work --stage finalize --reason "Initial source-grounded generation"
```

预期行为：生成 `deck.pptx`、`pages.json`、`outline.json`、`evidence_map.json`、`data_map.json`、`diff.json`、`versions/v1/`、`run_log.json` 与 `result.json`。有 Office 渲染器时导出 `deck.pdf` 和逐页 PNG；没有时保留 PPTX，并将 PPTX 渲染一致性明确记为未完成。

## 2. 只编辑指定页面

`operations.json` 示例为局部操作。执行：

```sh
python3 run.py --case examples/case.json --out /tmp/ppt-demo --work /tmp/ppt-work --stage finalize --operations examples/operations.json --reason "Localized title and order edit"
```

预期行为：生成 `versions/v2/` 与新的整册渲染，`diff.json.changed_pages` 只列出实际变化的页面和元数据。可用操作：`update_page`、`insert_page`、`delete_page`、`move_page`、`replace_pages`、`set_meta`。编辑对象是页面源，不是 PPTX 或母版。

## 3. 回到一个已审计版本

```sh
python3 run.py --case examples/case.json --out /tmp/ppt-demo --work /tmp/ppt-work --stage rollback --version 1 --reason "Restore the reviewed page source"
```

预期行为：恢复 v1 的页面源，同时生成一个新的版本和 diff；历史版本不会被覆盖。重复执行 unchanged finalize 应复用当前版本，而不是不断增加版本号。

## 4. 独立复核清单

1. 打开 `deck.pptx`，检查文字、图表和原图仍可编辑，备注存在，模板母版未被替换。
2. 对照 `result.json.verification_summary` 与逐项 `verification`，任何 fail 都应能定位到具体页面或导出环节。
3. 对照 `result.json.evidence_coverage`，抽查 `evidence_map.json` 的引文和页内测量值；图表数值可在 `data_map.json` 回查。
4. 比较 `versions/v1/pages.json`、`versions/v2/pages.json` 与对应 `diff.json`，确认局部编辑没有改写无关页面。
5. 查看 `run_log.json` 的调用命令、起止时间和 `package_sha256`，确认产物对应的 Skill 版本；查看 `probe.json` 判断失败是否来自缺失渲染器或字体。
6. 阅读 `RUBRIC.md` 按评分点定位证据。该索引不构成平台得分或相对基础 Agent 的定量提升声明。

## 不适用与失败处理

缺少科学材料、必要输出契约或必需 Python 依赖时，结果应标为 `blocked` 并写入 `missing_information`。位图无法取数、模板槽位不足、字体缺失、页数冲突和导出失败应分别记录；不得用占位图、生成曲线或估计值冒充完成。
