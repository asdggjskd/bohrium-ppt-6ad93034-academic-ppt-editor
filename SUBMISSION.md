# 学术 PPT 生成与编辑 Skill

## 好任务

学术汇报制作中，直接改写 PPTX 容易破坏母版、后续页面和既有图表，多轮修改后又难以追踪数字来源或恢复上一版。本作品处理“依据论文或现有演示稿生成并按指令编辑，同时保留证据与版本”的具体问题。它面向组会、开题、答辩和项目评审等需要准确数字、页级引用、演讲备注及可编辑交付件的场景，不替代论文精读、文献综述或科研绘图算法。

## 好作品

入口为 `run.py --case <case.json> --out <输出目录> --work <工作目录>`，每次只处理一个案例。`prepare` 提取 PDF/PPTX/DOCX/CSV/Markdown 等实际材料，解析现成 deck、模板版式和运行环境，并输出 `figure_map.json`（每页真实 PDF 点坐标、栅格/矢量区域及邻近图注文本）与 `source_previews.json`（原页渲染图清单），供 Agent 核对原图位置；Agent 根据原始材料形成 `outline.json` 与唯一的页面事实源 `pages.json`；`finalize` 执行局部操作、逐页 diff、版本快照、模板内占位符填充、原生图表/表格、等比图片插入、备注写入、导出及校验。`rollback --version N` 从指定页面源恢复并生成可审计的新版本。

裁剪框以 PDF 点为坐标单位，越界时与原页求交而非扩张；裁剪缓存键包含页码与矩形，因此微调裁剪框不会复用旧图。正文与视觉框的位置由确定性版式求解器决定：对每个冲突视觉枚举“正文止于其左/其上/视觉改排”，选取既能容纳文字又让所有视觉可放置的最大正文矩形，重排只缩放不裁切，结果写入 `layout_overlap` 检查。

每页记录叙事角色、唯一主张、槽位、备注和 `{file,page|slide|row|line|field,quote}` 证据。校验器回查逐字引用与页内数字，拒绝占位图和无来源曲线。`result.json` 动态镜像原始 `output_contract` 的全部根字段，并分别记录 `parse.status`、`case_status`、不确定性、缺失信息和验证结果。纯文本模板只定义无母版输入时的学术版式；有模板时继承实际母版、主题和占位符。

## 好效果

相对直接编辑二进制 PPTX，本方案把内容修改、科学判断和文件渲染分离：同一 `pages.json` 可重复生成整册，未修改时复用版本，修改时产生逐页差异，回退不需要手工重建。证据映射、数据映射、模板绑定和渲染检查使正确性与返工点能够被独立检查，而非依靠文字自述。

合成示例用于验证正常生成、局部编辑、版本回退、缺失输入阻断和预览非空等技术行为；它不是正式案例，也不用于宣称平台分数或相对基础 Agent 的定量提升。平台提供的固定案例与对照运行才是使用增益的正式证据。无 Office 渲染器时仍保留可编辑 PPTX 和明确标注的页面源预览，但不会将其伪报为已完成 PPTX 渲染一致性检查。

### 实测记录（平台返回，非自述估计）

第一次正式提交 attempt `152865` 的平台结果为 `score=65`、`harbor_reward=0.65`、`harbor_status=scored`、`outcome=partial`，总结原文为 “Received and graded in full. Solid — refine for a more complete and rigorous solution.” 平台未返回逐项维度分，`execLog` 为空；`playground attempt logs` 的详细评分日志仅题主、协作者与管理员可读，因此本作品不臆测具体失分点，也不把 65 分归因于某一维度。

本轮（第二次提交）针对可自查的实质短板修改：

- 回退草稿由“纯文字骨架”改为“证据绑定草稿”：按证据所在源页自动绑定该页真实图形区域与邻近图注，未与证据同页的图不挂载，且每张原图全稿只分配一次、优先给证据同页的结果页，避免图注重复与图内容错配；Agent 在此草稿上改写，而不是从空提纲开始。
- `prepare` 新增 `figure_map.json`（真实 PDF 点坐标、栅格/矢量区域、邻近图注）与原页渲染清单 `source_previews.json`；裁剪框与原页求交，缓存键含页码与矩形，微调裁剪不会复用旧图。
- `output_contract` 语义镜像扩展至页数、页面主张、叙事角色、摘要/主线、图表映射、模板与字体报告等字段，减少因字段无法推断而被判 `blocked` 的情况；仍无法确定的字段保持 `missing_information`。
- 新增可复用资源 `templates/page_archetypes.json`，按 problem/method/result/limitation/conclusion 给出主张写法、要点预算、视觉选择与备注要求，供他人直接复用页面骨架方法。
- `SKILL.md` 改为固定执行序列与修复回路：先 prepare、在草稿上修改、finalize 后按失败检查项修复并重跑，明确预算分配与不得编造的处理方式。
- 新增 `run_log.json`：记录确切调用命令、阶段、起止时间、Python/平台、最终 `case_status` 与整个 Skill 包的 SHA-256 指纹，失败运行也会写出，便于把交付件对应到具体版本并复跑。
- 当任务给出演讲时长时，`outline.json` 为每页分配 `planned_seconds`（按页面内容量加权，标题页降权），并写入 `timing_plan` 检查，便于核对讲解顺序与时间预算。

## 运行依赖与安装条件

包内只含 UTF-8 文本文件，不携带模型权重、凭证或预置答案。源码经 `ast` 以 3.9 语法校验，Python 3.9+ 即可运行；必需的第三方依赖只有 `python-pptx`（本地验证版本 1.0.2，`pip install python-pptx==1.0.2`），其余能力全部按可用性降级，缺失时记录失败而不中断整册：

| 依赖 | 用途 | 缺失时的行为 |
|-|-|-|
| `python-pptx` | 读写演示稿、占位符与原生图表/表格 | 无法生成 PPTX，`case_status` 记为 `blocked` 并写入 `missing_information` |
| `pymupdf`（`fitz`） | PDF 文本抽取、原文区域裁剪、无 Office 时的页面预览 | PDF 抽取回退到 `pdftotext`；两者都缺则该材料标记为不可解析并阻断，预览记为失败 |
| `Pillow` 或 `fontTools` | 真实字体度量、溢出判定与换行宽度 | 使用保守的字号—字宽估计，并在 `font_selection` 中标明估计模式 |
| LibreOffice/`soffice` + `pdftoppm` | 由 PPTX 反查渲染一致性 | `office_pdf_export`、`pptx_preview_fidelity` 失败，`case_status` 最高只能到 `incomplete` |

DOCX 解析、图片尺寸读取与 PNG/JPEG/GIF/WebP 校验只用标准库（`zipfile` + XML、`struct`），不引入额外依赖；图表原生部件在缺少 `XlsxWriter` 时自动改用可编辑形状绘制，并在 `render.json` 中记录 `renderer: "editable-shapes"` 与不可用原因，图形数值仍逐项来自页面源声明。

`run.py` 启动即写出 `probe.json`，记录 Python 版本、平台、各模块可用性、`soffice/pdftoppm/pdffonts` 路径与字体根目录，因此运行环境以实测为准而非预设。`templates/academic.json` 只在未提供母版时定义学术版式尺寸与字号层级；提供模板或现成 deck 时全部继承其母版、主题、版式与占位符索引，`render.json` 记录绑定关系。

## 自查方法

1. 先看 `probe.json` 确认渲染器与字体是否齐备，再判断 `case_status` 是否被环境限制。
2. `result.json` 的 `verification` 是逐项实测：`evidence:*` 为逐字引用回查，`number:*` 为页内数字与证据引文的数值比对，`layout_bounds:slide*` 为保存后重新打开文件的越界检查，`layout_overlap:*` 记录正文框与视觉框的避让策略，`chart:*` 为图表类别与数值长度一致性，`preview:*` 为导出页的非空与尺寸检查。
3. `missing_information` 只列出真实缺口及原因，`uncertainty` 记录无法从材料确定的内容；两者非空即不应视为完成。
4. 复跑只需再次执行同一命令：页面源未变时复用原版本与文件，不重复渲染；页面源变化时生成新版本与 `diff.json`，`rollback --version N` 可回到任意历史页面源。
