# ppt-template-adapt

Agentic Science Playground「学术 PPT 模板与格式适配」(ppt-710fbc72) 的参赛 Skill：
把一份现有学术演示稿**真实迁入**目标模板（母版/版式/占位符继承可查），数字逐字搬运、
图片等比重排、字号阶梯防溢出、整册批量一致性（页码/页脚/标题位/字号层级），
导出 PDF/PNG 并逐页记录偏差，全流程可复跑、可核验。

## 组成

```
SKILL.md                        工作流编排（6 阶段；重活全部脚本化）
scripts/ta_probe.py             阶段0 探测：模板版式目录/主题字体色/源稿逐页审计/媒体抽取/工具与字体盘点
scripts/ta_check.py             阶段2 门禁：版式引用/数字逐字/证据引文/文本适配(字号阶梯)/图片比例/对比度
scripts/ta_build.py             阶段3 构建：复制模板重建每页(真继承)、等比放图、拉丁/东亚字体配对、批量页码页脚、偏差与版本记录
scripts/ta_export.py            阶段4 导出：PDF/PNG、完整性、文本存活、非空白、图片数一致、字体替换记录、整册一致性审计、逐页偏差对照
references/plan-schema.md       迁移计划 JSON 契约（模型唯一创作物）
references/template-playbook.md 版式挑选/占位符回退/字体阶梯/CJK 配对/图表适配
references/consistency-rules.md 批量一致性规则与审计清单
references/failure-playbook.md 15 类失败的降级矩阵
examples/minimal-example.md     最小调用示例（标注为示例）
```

## 用法（平台运行时）

输入 `/input/case.json` + 材料（源稿 pptx、目标模板 pptx、可选论文）后：

```bash
python3 scripts/ta_probe.py   --case /input/case.json --task /input/task.md --work /app/work --result-out /app/output/result.json
# 模型读 probe-digest.json 写 /app/work/migrate-plan.json
python3 scripts/ta_check.py   --plan /app/work/migrate-plan.json --probe /app/work/probe.json
python3 scripts/ta_build.py   --plan /app/work/migrate-plan.json --probe /app/work/probe.json --out /app/output/deck.pptx --work /app/work --version-tag v1
python3 scripts/ta_export.py  --deck /app/output/deck.pptx --work /app/work --probe /app/work/probe.json --plan /app/work/migrate-plan.json --out-dir /app/output
# 模型填充 /app/output/result.json（含 output_contract 字段）
```

依赖：python-pptx（必需）；PIL / pymupdf / soffice（可选，缺失时诚实降级）。无网络需求。

## 本地验证（合成夹具，非正式案例）

- **migrate**：7 页 4:3 源稿（混排字体/超长文本/2 图/小位图/备注）迁入 16:9 模板，
  6 页输出；页码+页脚逐页渲染验证；图片纵横比 1.593/3.875/1.333 与源完全一致；
  小位图 3.6× 放大被如实记录；门禁抓出捏造数字（72.5）与不可解析版式名（exit 2）。
- **reformat**：无模板路径，原稿 7 页保留，原地加页码/页脚/字号下限，全部记录。
- **build**：仅模板+材料，新增页数字必须声明 numbers_exception，漏声明即硬失败。

夹具与运行记录在仓库 `localtest/`（`make_fixtures.py` 可再生成；运行产物未入库）。
