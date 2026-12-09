# 物业办公协作助手 v0.9.1-R2｜公开试用候选

**状态：试用候选。** 本地候选尚未替换原仓库默认分支；正式下载请在审核合并后回到原仓库页面使用 Code → Download ZIP，或运行：

    git clone https://github.com/hexiaoxinmff/property-work-assistant.git

## 安装与调用

把解压后的整个文件夹放入所用 Agent 支持的技能目录，文件夹名使用 property-work-assistant，并确认 SKILL.md 位于该文件夹根目录。Codex 项目级目录通常为 .agents/skills/property-work-assistant/；其他 Agent 请按其技能加载说明操作。不要只复制 SKILL.md，A、B 模块和脚本需要保持相对目录结构。

办公文件工具需当前环境已有对应依赖：Word 使用 python-docx，Excel 使用 openpyxl，文字通知图片使用 Pillow 与可用中文字体。仓库不会自动安装依赖；缺少依赖时使用者应按组织批准的来源和权限处理。Python 3.9 或更新版本为建议环境，A 的 CSV 试跑不依赖新增大型库。\n\n加载后可这样调用：

- “请按物业办公协作助手整理这份巡检记录，缺失信息标待确认。”
- “用 A 分析这批账单和收款，先核对映射、统计期和异常，再给内部报告。”
- “用 B 起草商户沟通；先校验 A 摘要，未经授权不要承诺金额或处理结果。”

## 虚构 CSV 试跑

示例数据/正常样例/含虚构账单、收款、核销、调整 CSV；映射模板.json 是字段映射参考。Python 3 可从仓库根目录运行：

    python modules/analysis/report_pipeline.py --bills 示例数据/正常样例/账单.csv --payments 示例数据/正常样例/收款.csv --allocations 示例数据/正常样例/核销.csv --adjustments 示例数据/正常样例/调整.csv --start 2026-11-01 --end 2026-11-30 --scope tenant --tenant T01 --evidence-confirmed --outdir 本地试跑输出
    python modules/manager/summary_guard.py 本地试跑输出/联动摘要.json
    python modules/analysis/build_workbook.py 本地试跑输出/核算结果.json 本地试跑输出/财务核对版.xlsx

仅当操作员确已核对输入凭证时才使用 --evidence-confirmed；上面的输入完全虚构，参数只用于样例演示。输出目录须是新目录。XLSX 读取与工作簿生成需要当前 Python 环境已有 openpyxl；没有时用 CSV，勿为试跑自动安装依赖。项目汇总用 --scope project 且不带 --tenant；项目摘要不可转为单商户催缴依据。A→B 金额草稿只可使用守卫放行的单商户摘要金额。

## 离线看板

解压后可双击 演示/正常.html、演示/完整月比较.html 和 演示/异常待核.html，无需登录、服务器或联网。三页只展示虚构数据；异常页会显示待核提示。不要把 HTML 当作财务底稿，也不要用它替代授权财务核账。

## 安全与范围

公开试用包不含财务 Excel、核算 JSON、真实台账、内部验收日志、个人偏好或第三方源码归档。正式处理前须由授权人员复核来源、字段映射、期间、账单与流水关联；到款不是收入或利润。Skill 只能起草沟通内容，不代发消息、不替代审批，也不确认真实债权。
\n