# invoice-tax-anomaly-auditor (v1.0.0)

原生 Excel (`.xlsx`) / CSV 发票报销台账异常审计 Agent Skill（零第三方依赖）。

## 核心审计能力
- **重复报销拦截**：精确查重发票号码 + 疑似同日同商户同金额重复开票预警。
- **连号与卡审批线拆分拦截**：识别 3 张以上连号发票与贴近 ¥1k/2k/5k/10k 审批线的拆分报销。
- **中国增值税法定税率与价税算术核验**：拦截非法定税率（非 0%/1%/3%/5%/6%/9%/13%）与 `不含税 × 税率 != 税额` 错误。

## 快速开始
```bash
python3 audit_invoices.py --file reimbursement_ledger.xlsx
```

## 开源协议
MIT License
