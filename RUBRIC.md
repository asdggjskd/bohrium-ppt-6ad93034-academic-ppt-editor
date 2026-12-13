# 评分点—可复核证据索引

本索引帮助评审定位实际产物和实测检查，不是分数声明，也不替代平台的基础 Agent/Skill Agent 对照。

| 评分点 | 交付物中的直接证据 | 复核方式 |
|-|-|-|
| 任务完成度：页数、页序、叙事角色、备注、导出件 | `pages.json`、`outline.json`、`deck.pptx`、`deck.pdf` 或明确标注的降级预览、`result.json` 的 `slide_count*` 检查 | 对照任务约束检查页数与页序；打开 PPTX 逐页查看备注；检查导出件是否存在及状态 |
| 结果正确性：数值、图表、图注、引用与来源一致 | `evidence_map.json`、`data_map.json`、`figure_map.json`、`number:*`、`chart:*`、`visual:*` 检查 | 抽查引文是否逐字位于指定源页；核对页内每个测量值是否出现在本页证据中；核对图表值与系列来源 |
| 结果完整性：主线、页结构、图表引用、讲解逻辑、模板、导出 | `outline.json` 的角色序列、`pages.json` 的主张与备注、`render.json` 的模板绑定、导出检查 | 检查问题—方法—结果—限制—结论是否由材料支持；查看版式、字体、图注与导出结果 |
| 结果可核验性：源文件、页级标准、导出件、diff、日志、版本 | 源文件 SHA-256、`evidence_map.json`、`versions/v*/pages.json`、`versions/v*/diff.json`、`run_log.json`、`probe.json` | 用 `run_log.json` 的确切命令和包指纹复跑；比较相邻版本页面源与 diff；按版本命令回退 |
| 使用增益：质量、效率与公平对照 | 本包只提供可复跑机制和产物，不提供自制对照分数 | 采用平台固定案例、相同输入和基础 Agent/Skill Agent 对照结果 |
| 新增能力：页序、槽位、图表绑定、局部编辑 | `templates/page_archetypes.json`、`layout_map.json`、源数据绑定图表、`update_page` 等操作、版本快照 | 检查图表系列值是否直接来自引文；执行一次局部编辑，确认未编辑页内容不变且母版未改 |
| 方法改进：取舍、页序、槽位约束、图表重绘、编辑定位、导出校验 | 角色分批页序、真实占位符绑定、同指标同单位测量句成图、逐页 diff、正文—视觉联合布局检查 | 阅读 `lib/deck.py` 与 `lib/evidence.py`；结合对应检查项复核，而非仅阅读说明 |
| 调用与易用性 | `SKILL.md` 固定序列、`examples/EXAMPLE.md`、`examples/WORKFLOWS.md` | 从合成示例依次执行生成、编辑和回退命令 |
| 运行稳定性 | `probe.json`、字体替换记录、版式边界与重叠检查、幂等复跑 | 在无模板/有模板、缺字体和重复运行场景下检查状态与产物 |
| 异常处理 | `missing_information`、`uncertainty`、依赖缺失的 `blocked`、占位视觉和编造数值的失败检查 | 分别提供缺失材料、不可用视觉、无来源数值和缺失依赖，确认不会伪报完成 |
| 文档与资源复用 | `SUBMISSION.md`、`RUBRIC.md`、`schema/`、`templates/`、`examples/` | 按文档独立运行；复用页面骨架、schema 和局部操作示例 |
| GitHub 公开链接 | 包根 `GITHUB_URL.txt`；公开仓库包含同一提交文件集 | 未登录打开链接，并核对 `SKILL.md` 与提交版本 |

## 结果摘要的快速读法

`result.json` 的 `verification_summary` 汇总 pass/fail/warning 数量；`evidence_coverage` 汇总内容页数、有证据页数、证据行数、失败数值检查数、原图数与图表数。这些字段只是既有实测结果的索引，不参与状态判定，也不把缺失渲染器或缺失证据包装为完成。
