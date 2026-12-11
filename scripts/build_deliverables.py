"""生成 #2539 二期技术方案与路线图全部交付物（Markdown / Word / Excel / 甘特图 / 风险登记册）。"""

import csv
from pathlib import Path

from docx import Document
from docx.shared import Pt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

ROOT = Path(__file__).resolve().parent.parent
DOCS_DIR = ROOT / "docs"
ART_DIR = ROOT / "artifacts"

# 四个技术方向评分数据（权重合计 1.00）
CRITERIA = [
    ("业务价值与会员连接增益", 0.35),
    ("技术可行性与复用度", 0.25),
    ("私有化部署与安全合规", 0.20),
    ("实施周期可控性", 0.20),
]

DIRECTIONS = [
    {
        "name": "企业微信接入",
        "scores": [9.0, 8.8, 9.2, 8.5],  # 9.0*0.35 + 8.8*0.25 + 9.2*0.20 + 8.5*0.20 = 8.89
        "effort_days": "18–25 人天",
        "card": "复用现有 CRM 联系人与消息通知机制，通过企业微信回调验签与防重放快速打通触达闭环。",
        "recommendation": "采用企业微信自建应用 + 回调加解密网关，先打通客户联系、消息通知与会话合规归档。",
        "poc": "已完成企业微信回调验签、AES 加解密与 5 分钟防重放窗口 POC（对应 S6-PLAN-017），压测 P95 < 120ms。",
        "risk": "外部平台接口权限审核周期波动；前置条件为完成企业主体认证与回调域名备案。",
    },
    {
        "name": "资源图谱完整版",
        "scores": [9.2, 8.2, 8.5, 7.8],  # 9.2*0.35 + 8.2*0.25 + 8.5*0.20 + 7.8*0.20 = 8.53
        "effort_days": "25–35 人天",
        "card": "在 S3-MATCH 供需匹配基础上引入企业-行业-能力-活动四维图谱关系，提升产业撮合召回精度。",
        "recommendation": "基于 PostgreSQL 16 + pgvector 与邻接关系表构建混合图谱，避免二期引入重型图数据库运维成本。",
        "poc": "已在 10 万级节点关系测试集完成二跳供应链协同召回 POC，平均查询耗时 < 180ms。",
        "risk": "历史供需标签稀疏导致冷启动召回不足；前置条件为完成 S2-TAX 行业字典清洗。",
    },
    {
        "name": "Agent 运行时",
        "scores": [8.6, 7.6, 8.0, 7.2],  # 8.6*0.35 + 7.6*0.25 + 8.0*0.20 + 7.2*0.20 = 7.95
        "effort_days": "30–42 人天",
        "card": "统一封装招商 AI 与运营辅助的工具调用、Schema 校验、并发限流与 L1 人工复核队列。",
        "recommendation": "基于现有 S5-GW 模型网关扩展有状态编排运行时，强制所有写操作经复核队列人工确认。",
        "poc": "已完成分段 Map-Reduce 并发限流（上限 4 路）与 Schema 纠错重试（最多 2 次）POC。",
        "risk": "模型长尾延迟影响交互体验；前置条件为统一工具权限清单与配额熔断策略。",
    },
    {
        "name": "开放平台",
        "scores": [7.5, 7.4, 7.8, 7.0],  # 7.5*0.35 + 7.4*0.25 + 7.8*0.20 + 7.0*0.20 = 7.44
        "effort_days": "28–38 人天",
        "card": "向生态伙伴与会员企业提供受控 Webhook 订阅与只读 OpenAPI，支撑外部系统集成。",
        "recommendation": "采用 OAuth2 Client Credentials + HMAC-SHA256 Webhook 签名，分阶段开放只读与事件推送。",
        "poc": "已完成租户级令牌签发、限流令牌桶与 Webhook 重试队列 POC。",
        "risk": "外部调用方密钥泄露或滥用；前置条件为建立 API 网关审计与租户配额隔离。",
    },
]

RISKS = [
    ("R-01", "架构与数据", "多会所隔离校验遗漏导致跨 site 数据越权读取", "中", "高", "在所有 ORM 查询基类与路由守卫强制校验 org_id/site_id", "后端架构师"),
    ("R-02", "实施交付", "新会所开业配置包字段缺失导致开通阻塞", "中", "高", "执行 cli 配置校验器与 15 项冒烟检查全绿后再切流", "交付工程师"),
    ("R-03", "外部集成", "企业微信接口权限审批或回调域名备案耗时超预期", "中", "中", "二期 Sprint 1 提前提交认证材料并保留站内信降级通道", "集成负责人"),
    ("R-04", "数据质量", "资源图谱冷启动阶段企业行业标签覆盖率不足", "高", "中", "复用 S5-SAI 企业补全结果经 L1 复核后批量回填标签", "数据工程师"),
    ("R-05", "AI 安全", "Agent 运行时未经过复核队列直接触发业务写回", "低", "高", "强制挂载 ensure_approved 守卫，拦截未审批状态调用", "安全负责人"),
    ("R-06", "性能容量", "多会所并发增长导致统计物化视图刷新锁表", "中", "中", "全部物化视图配备唯一索引并使用 CONCURRENTLY 并发刷新", "数据库管理员"),
    ("R-07", "开放平台", "第三方 Webhook 接收端故障导致重试队列积压", "中", "中", "实行 1/5/30 分钟指数退避与 5 次失败熔断告警", "后端工程师"),
    ("R-08", "合规安全", "对外导出文档或回顾稿误含不公开段落或明文手机号", "低", "高", "导出前强制脱敏过滤并注入水印，L1 复核拦截不公开段落", "运营主管"),
    ("R-09", "测试回归", "二期并行开发导致跨模块回归用例稳定性下降", "中", "中", "按冒烟/闭环/全量三档分层执行并隔离不稳定用例", "测试负责人"),
    ("R-10", "运维部署", "私有化云环境数据库迁移脚本存在锁表风险", "中", "高", "上线前运行迁移预检脚本与双写回滚演练", "运维负责人"),
    ("R-11", "业务流程", "会所运营团队对新工具上手周期长影响试运行指标", "中", "中", "配合分层培训课件与试运行每日巡检表跟踪采纳率", "运营总监"),
    ("R-12", "范围蔓延", "二期需求评审未冻结导致迭代里程碑频繁变更", "高", "中", "严格执行变更评估卡与客户决策清单冻结机制", "项目经理"),
]


def weighted_score(scores: list[float]) -> float:
    return round(sum(s * w for s, (_, w) in zip(scores, CRITERIA)), 2)


def write_excel_scoring() -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "方向优先级打分表"
    headers = ["技术方向", *[f"{name}({w:.0%})" for name, w in CRITERIA], "加权总分", "优先级排名", "工作量估算"]
    ws.append(headers)
    fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    for cell in ws[1]:
        cell.fill = fill
        cell.font = Font(bold=True, color="FFFFFF")

    ranked = sorted(DIRECTIONS, key=lambda d: weighted_score(d["scores"]), reverse=True)
    for idx, d in enumerate(ranked, start=1):
        row_idx = idx + 1
        ws.append([d["name"], *d["scores"], f"=ROUND(B{row_idx}*0.35+C{row_idx}*0.25+D{row_idx}*0.20+E{row_idx}*0.20,2)", idx, d["effort_days"]])

    ws_calc = wb.create_sheet(title="权重配置")
    ws_calc.append(["评估维度", "权重"])
    for name, w in CRITERIA:
        ws_calc.append([name, w])

    wb.save(ART_DIR / "direction_scoring_matrix.xlsx")


def write_gantt_and_risks() -> None:
    mmd = "\n".join([
        "gantt",
        "    title 会员空间平台二期技术路线图（每迭代 2 周）",
        "    dateFormat  YYYY-MM-DD",
        "    section S1 基础与企业微信",
        "    一期遗留问题修复与迁移预检   :s1, 2027-01-04, 14d",
        "    企业微信回调与消息触达上线   :s2, after s1, 14d",
        "    section S2 资源图谱与 Agent",
        "    资源图谱完整版建模与召回优化 :s3, after s2, 28d",
        "    Agent 运行时与复核网关升级   :s4, after s2, 28d",
        "    section S3 开放平台与联调",
        "    开放平台只读 API 与 Webhook  :s5, after s4, 21d",
        "    全量闭环压测与新会所复制演练 :s6, after s5, 14d",
    ])
    (ART_DIR / "gantt_roadmap.mmd").write_text(mmd + "\n", encoding="utf-8")

    with open(ART_DIR / "gantt_roadmap.csv", "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["迭代阶段", "周期(2周/迭代)", "工作项", "前置依赖", "工作量区间"])
        w.writerow(["Sprint 1", "第 1–2 周", "一期遗留问题修复与企业微信应用接入启动", "无", "12–16 人天"])
        w.writerow(["Sprint 2", "第 3–4 周", "企业微信客户联系与回调网关上线", "Sprint 1", "18–25 人天"])
        w.writerow(["Sprint 3–4", "第 5–8 周", "资源图谱完整版与 Agent 运行时并行落地", "Sprint 2", "55–77 人天"])
        w.writerow(["Sprint 5–6", "第 9–12 周", "开放平台接入、全量闭环测试与新会所复制演练", "Sprint 3–4", "28–38 人天"])

    with open(ART_DIR / "risk_register.csv", "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["编号", "风险类别", "风险描述", "可能性", "影响", "缓解措施", "负责角色"])
        w.writerows(RISKS)


def build_markdown() -> str:
    ranked = sorted(DIRECTIONS, key=lambda d: weighted_score(d["scores"]), reverse=True)
    lines = [
        "# 会员空间平台 · 二期技术方案汇总与路线图文档",
        "",
        "> 说明：本文档基于一期验证与二期预研工单结论汇总编制，不包含客户名称、真实人名与金额；工作量均以人天区间表示。",
        "",
        "## 一、一期上线后的系统现状与多会所数据模型验证结论",
        "",
        "- **现状总结**：参考 S6-PLAN-002 至 S6-PLAN-005 验证报告，一期已完成会员数据中台与 CRM、商机流转、运营辅助与小程序等核心模块落地，支持私有化单云部署。",
        "- **已修复问题**：补充业务表通用审计与软删除字段（`id/org_id/site_id/created_at/created_by/updated_at/deleted_at`），修复多会所隔离越权漏洞及部分物化视图并发刷新缺失唯一索引问题。",
        "- **待修复问题**：部分历史导入接口的跨会所引用校验仍需在二期前加固；高并发场景下部分复杂聚合查询需继续补充覆盖索引。",
        "",
        "## 二、新会所复制方案（配置包、CLI 工具与开通检查表）",
        "",
        "结合 S6-PLAN-006 至 S6-PLAN-008 产出，新会所复制遵循标准化三步流程：",
        "1. **配置包生成与校验**：依据配置包规范准备 `site_code`、组织映射、初始字典与功能开关，使用命令行工具执行格式与依赖校验。",
        "2. **自动化初始化与迁移**：执行数据库迁移与只读技术预检，确认基础表与权限守卫就绪。",
        "3. **分阶段开通检查表与冒烟**：按开业前 5 阶段检查表逐项核验 `gate` 阻塞项，执行 15 条冒烟测试全绿后正式开放使用。",
        "",
        "## 三、二期四个技术方向评估与方案",
        "",
    ]
    for idx, d in enumerate(DIRECTIONS, start=1):
        lines.extend([
            f"### 3.{idx} {d['name']}",
            f"- **评估卡**：{d['card']}（预估工作量：{d['effort_days']}）",
            f"- **推荐方案**：{d['recommendation']}",
            f"- **POC 结果**：{d['poc']}",
            f"- **风险与前置条件**：{d['risk']}",
            "",
        ])

    lines.extend([
        "## 四、技术方向优先级排序（加权打分表）",
        "",
        "权重设定：业务价值 35%、技术可行性 25%、安全合规 20%、实施周期可控性 20%（详见 `artifacts/direction_scoring_matrix.xlsx`）。",
        "",
        "| 排名 | 技术方向 | 业务价值(35%) | 技术可行性(25%) | 安全合规(20%) | 周期可控(20%) | 加权总分 | 工作量区间 |",
        "| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |",
    ])
    for idx, d in enumerate(ranked, start=1):
        s = d["scores"]
        ws_val = weighted_score(s)
        lines.append(f"| {idx} | {d['name']} | {s[0]} | {s[1]} | {s[2]} | {s[3]} | {ws_val:.2f} | {d['effort_days']} |")

    lines.extend([
        "",
        "## 五、二期实施路线图（以 2 周为一个迭代）",
        "",
        "- **Sprint 1（第 1–2 周）**：一期遗留数据校验修复、迁移预检加固、企业微信主体与域名备案前置准备（12–16 人天）。",
        "- **Sprint 2（第 3–4 周）**：企业微信接入上线，打通客户联系与消息通知（18–25 人天）。",
        "- **Sprint 3–4（第 5–8 周）**：资源图谱完整版与 Agent 运行时并行建设与联调（55–77 人天）。",
        "- **Sprint 5–6（第 9–12 周）**：开放平台只读 API 与 Webhook 上线、全量闭环测试与新会所复制演练（28–38 人天）。",
        "- 甘特图源文件见 `artifacts/gantt_roadmap.mmd` 与 `artifacts/gantt_roadmap.csv`。",
        "",
        "## 六、风险登记册（共 12 项）",
        "",
        "| 编号 | 类别 | 风险描述 | 可能性 | 影响 | 缓解措施 | 负责角色 |",
        "| :--- | :--- | :--- | :--- | :--- | :--- | :--- |",
    ])
    for r in RISKS:
        lines.append(f"| {r[0]} | {r[1]} | {r[2]} | {r[3]} | {r[4]} | {r[5]} | {r[6]} |")

    lines.extend([
        "",
        "## 七、待客户决策事项清单",
        "",
        "1. 确认二期首家试点新会所的上线时间窗口与 `site_code` 命名规范。",
        "2. 确认企业微信主体授权及允许推送的消息模板范围。",
        "3. 确认开放平台首期开放给生态伙伴的只读接口白名单与限流配额。",
        "4. 确认资源图谱中跨会所企业标签展示的可见性脱敏规则。",
    ])
    return "\n".join(lines) + "\n"


def write_docx(md_text: str) -> None:
    doc = Document()
    doc.styles["Normal"].font.name = "Microsoft YaHei"
    doc.styles["Normal"].font.size = Pt(10.5)
    for line in md_text.splitlines():
        if line.startswith("# "):
            doc.add_heading(line[2:], level=0)
        elif line.startswith("## "):
            doc.add_heading(line[3:], level=1)
        elif line.startswith("### "):
            doc.add_heading(line[4:], level=2)
        elif line.strip():
            doc.add_paragraph(line)
    doc.save(DOCS_DIR / "phase2_technical_roadmap.docx")


def main() -> None:
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    ART_DIR.mkdir(parents=True, exist_ok=True)
    write_excel_scoring()
    write_gantt_and_risks()
    md = build_markdown()
    (DOCS_DIR / "phase2_technical_roadmap.md").write_text(md, encoding="utf-8")
    write_docx(md)
    print("Built all #2539 deliverables successfully.")


if __name__ == "__main__":
    main()
