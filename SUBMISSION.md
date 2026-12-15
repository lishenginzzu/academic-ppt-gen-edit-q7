# 参赛作品说明：学术 PPT 生成与编辑 Skill (`academic-ppt-gen-edit`)

> 对应赛题：郑州大学分站赛第二期 · 题 07《学术 PPT 生成与编辑》（`ppt-6ad93034`）
> 提交形式：纯 UTF-8 文本 Skill 包（不含二进制成品、不含预制正式答案、不含凭证或 API Key）

---

## 一、好任务：解决什么真实科研问题，为什么值得做

科研人员在组会、开题、中期检查、学位答辩、学术会议和项目评审中，需要反复将同一份论文、实验数据表或已有汇报草稿组织成结构清晰、事实准确、符合既定母版规范的学术幻灯片，并在导师或合作者提出修改意见后进行多轮局部迭代。

现有基础 Agent 或通用演示工具在这一高频科研场景中存在六类顽固痛点：
1. **整段搬运与版式崩塌**：把论文摘要或段落直接塞进文本框，脱离模板母版硬编码坐标，导致文字溢出、元素重叠、导出 PDF/PNG 后裁切错位。
2. **科学事实漂移与虚假图表**：凭印象对小数取整（如将 `94.37%` 改为 `94%`）、图注与图表编号/单位不一致，或在缺少原始数值表时凭空生成占位曲线。
3. **局部编辑引发连带破坏**：修改某一页内容或更换受众/语言时，顺手改坏 Slide Master 字体配色、页脚，甚至误伤未修改页面。
4. **图表来源边界不清**：未区分“只能裁切引用原图”的位图/显微图与“可基于精确数据表重绘”的原生图表。
5. **版本不可追踪、无法回退**：多轮修改后说不清哪一版是交付版、每轮改了什么及理由，改坏后无法回退到上一版。
6. **输出契约与渲染核验缺失**：声称完成导出却未真实渲染 PDF/PNG 检查，或丢失 `result.json` 的原始 `output_contract` 字段。

本任务值得做成标准化、可复跑的 Agent Skill，因为将“模板锁定、证据映射、手术刀式局部编辑、XML 不变量校验、真实渲染 QA 与版本回退”封装为确定性工具链后，既能显著提升单次成稿的科学严谨性与版面稳定性，也能大幅减少多轮迭代中的返工和人工修图成本。

---

## 二、好作品：Skill 怎么用，关键流程、输入输出与适用条件

### 1. 核心架构与六阶段工作流

本 Skill（入口 `SKILL.md`）提供 7 个轻量、模块化的纯 Python CLI 工具（位于 `scripts/`）及配套规范、JSON Schema 与异常处理手册（位于 `references/` 与 `docs/`），完整覆盖“从零生成”与“基于起始稿局部编辑/多轮迭代”两类核心场景：

| 阶段 | 工具脚本 | 核心能力与新增价值 |
|---|---|---|
| Stage 1 盘点与早落盘 | `scripts/inspect_workspace.py` | 一键读取 `/input/case.json`、`task.md`、`environment/resources.yaml`，对所有原始输入文件计算 SHA-256 哈希，识别依赖与系统字体（`fc-list`），并立即初始化保留 `case_id` 与全部 `output_contract` 字段的 `/app/output/result.json` 断点。 |
| Stage 2 解析 | `scripts/extract_sources.py` & `scripts/inspect_pptx.py` | 真实解析 PDF 文本（带页码锚点）、CSV/XLSX 数据表与嵌入图像，并支持高 DPI 区域裁切；深度剖析 `.pptx` 模板母版、全部 `slide_layout` 占位符几何、主题色/字体与既有页面形状树及规范化 XML 哈希。 |
| Stage 3A 生成 | `scripts/build_deck.py` | 依据声明式 `deck_spec.json` 与真实 `.pptx` 模板生成可编辑演示稿：**按占位符真实几何结构智能匹配母版版式（自动避开底标题版式）、自动继承模板主题色（`accent1/accent2/dk1/lt2`）、长标题自动防折行压正文、支持 `kpi_cards` / `process_steps` / 非重叠 `key_takeaway` / 300 DPI `academic_chart` 及结构化演讲备注**；自动保存 `versions/v1.pptx`、`evidence_map.json/.md` 与 `version_ledger.json`。 |
| Stage 3B 手术刀编辑 | `scripts/edit_deck.py` | 依据 `edit_ops.json`（完整支持 12 种编辑操作，**递归支持组合形状 GroupShape 及 `match_text` 定位**）执行局部编辑；`replace_substring` 采用 Run/段落原地替换以保留粗体/颜色/多级项目符号；**零摩擦 Protected-Token Guard**；Mode B 无既有证据表时**自动初始化逐页 `evidence_map.json/.md`**，并通过 OpenXML SHA-256 哈希校验母版与未修改页面零连带破坏，生成 `diff_*.json/.md` 与一键回退清单。 |
| Stage 4 渲染与双重 QA | `scripts/verify_deck.py` | 使用隔离配置文件调用 LibreOffice 真实导出 PDF 并栅格化逐页 PNG 与 `contact_sheet.png`；**内置基于 Pillow 的真实渲染 PNG 视觉密度与边缘裁切评分表（留白率、外缘裁切风险、视觉元素计数）**，让纯文本推理模型也能感知渲染版面质量；自动检查页数、时长偏差、越界、重叠、溢出、图片纵横比、容器缺失字体、演讲备注、以及覆盖文本/表格/GroupShape 的小数与图号核验，并支持修改前后 PDF 像素级作用域比对。 |
| Stage 5 契约组装 | `scripts/assemble_result.py` | 读取原始 `/input/case.json` 的 `output_contract` 与 `case_id`，**自动语义填充常见契约字段并报告剩余未填字段（配合 `--extra-fields` 零遗漏）**，校验所有实际产物文件存在且非空，如实汇总 `status`、`sources`、`evidence_mapping`、`changes` 与 `uncertainties`，输出合法的 `/app/output/result.json`。 |

### 2. 输入、输出与适用条件
- **输入**：`/input/case.json`、`task.md` 及实际科研材料（PDF 论文、CSV/XLSX 数据表、图像、真实 `.pptx` 模板，及编辑任务所需的起始 `.pptx`）。
- **运行时输出**（位于 `/app/output`，允许包含二进制成果）：可编辑 `.pptx`、真实渲染的 `.pdf` 与逐页 `.png`/`contact_sheet.png`、逐页证据映射 `evidence_map.json/.md`、版本台账 `version_ledger.json`、逐页差异 `diff_*.md`、回退清单 `rollback_manifest.json`、质量审计 `qa_report.json/.md` 以及严格保留原始契约字段的 `result.json`。
- **适用条件**：适用于实验型、综述型、理论型科研论文的学术演示生成、局部编辑与多轮迭代；依赖 Python 3.8+、`python-pptx`、`lxml`（及可选 `PyMuPDF`/`pdfplumber`/`pypdf`、`Pillow`、`openpyxl`、`LibreOffice`、`pdftoppm`）。当某项可选依赖缺失时，工具链自动降级并在 `qa_report.json` 与 `result.json` 中如实报告边界，不伪造运行状态。

---

## 三、好效果：验证方式、与基础方案对比及诚实边界

### 1. 本地端到端自测验证（非平台正式案例成绩）
> **诚实声明**：本提交包尚未获得平台 3 个隐藏正式案例的 Harbor 评测成绩，以下仅报告提交前在本机使用合成科研材料运行 `scripts/self_test.py` 得到的**真实、可复现的本地集成验证结果**，绝不冒充平台正式评测分数或白板对照结果。

在临时测试目录（完全独立于本提交包）中，我们运行 `python scripts/self_test.py` 验证了完整闭环：
- **模板锁定生成（v1）**：基于合成多版式 16:9 模板、含精确小数的科研摘要、数据表与测试图生成 5 页学术 `.pptx`，验证母版保留、占位符绑定、图片锁纵横比插入与 `evidence_map.json/.md` 生成。
- **手术刀式局部编辑、受保护 Token 拦截与不变量守护（v1 -> v2）**：验证 `replace_substring` 精确子串替换与 `move_resize_shape` 几何微调；验证 **Protected-Token Guard 自动拦截**企图将 `1.84` 静默取整为 `1.8` 的非授权改写，同时放行附带 `allow_fact_change=true` 与 `evidence_ref` 的合法编辑；校验 `master_xml_preserved = true` 且未修改页面 OpenXML 哈希 `untouched_slides_preserved = true`。
- **一键回退与渲染 PDF 像素作用域验证**：调用 `edit_deck.py --rollback --to-version v1` 校验字节级一致；使用合成多页 PDF 验证 `verify_deck.py` 的像素级作用域审计（允许页局部变更通过、越界/非允许页变更精准报错）与演讲时长总和校验；像素比对在 PyMuPDF 与 `pdftoppm`+Pillow 两种后端下均可运行，并以内置高斯模糊+灰度阈值吸收 LibreOffice 亚像素抗锯齿噪声，避免未修改页被误报。
- **QA 与契约组装验证**：运行 `verify_deck.py` 完成越界/重叠/溢出/纵横比/备注/证据小数核查及**图/表/式编号存在性核查**（合成材料中已正确标注的 `Fig. 1 / Fig. 2 / Table 1` 不误报，伪造的 `Fig. 99` 被精准拦截为 `CITATION_NOT_IN_SOURCE` 警告）；验证 `assemble_result.py` 完整保留原始 `output_contract` 字段与 `case_id`，并合并 `intake_report.json` 的输入文件 SHA-256/字节数来源证明（本机无 `soffice` 时如实记录 `render_status = failed_no_soffice` 并将 `result.json` 诚实标为 `partial`，在装有 LibreOffice 的 Harbor 容器中执行完整 PDF+PNG 渲染）。

### 2. 相对基础 Agent、科学空间能力与现有方案的结构性优势
详细对比矩阵与可复跑合成题集见 `docs/design_and_comparison.md` 与 `examples/benchmark_suite/`。概括而言：
- **对比基础 Agent（无 Skill）**：将容易出错的 `python-pptx` 模板解析、XML 局部编辑、防连带破坏校验、PDF/PNG 渲染与视觉密度 QA、以及契约 JSON 组装从临时手写代码升级为可复用 CLI，在 64 次请求 / 900 秒预算内可提早落盘 `v1` 并留出充足余量做多轮核验。
- **对比科学空间平台原生能力（Bohrium / ScienceOS）**：科学空间擅长上游文献检索、论文问答与科研任务编排，本 Skill 作为其**下游确定性演示工程与审计层**互补衔接，补齐真实 `.pptx` 母版/占位符锁定、OpenXML 级无连带破坏局部编辑、渲染 PNG 视觉密度审计与一键版本回退能力。
- **对比开源一键转 PPT 工具（如 Markdown/Marp/Beamer 类方案）**：直接操作真实 `.pptx` 母版与占位符，支持可编辑原生表格/图表与已有演示稿的局部手术刀式编辑，而非单向静态转换。
- **对比商用在线 PPT 插件**：全程离线可复跑、严格约束“不编造数字/不凭空重绘位图”、提供逐页论文证据映射与 OpenXML 级版本 diff/回退，满足科研汇报的可核验与可审计要求。
