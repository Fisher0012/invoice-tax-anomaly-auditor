> [!IMPORTANT]
> **项目已归档停止维护 — 升级版在线工作台已上线：[声雀稽核 · 手写送货单算术硬锁核验 + 老版金蝶/用友 ERP 凭证直出](https://work.sque.site/s/photo-to-erp)**
>
> 本离线脚本已归档。升级版财务确定性工作台已上线：支持手写送货单/过磅单自动识图 + Decimal 算术硬锁防多收款并直出金蝶/用友导入表；另含 [快递月结账单抛重逆向稽核与核销](https://work.sque.site/s/express-audit)。
>
> 👉 **立即免登录在线体验**：https://work.sque.site/s/photo-to-erp（主站全部场景：https://work.sque.site ）

---

# invoice-tax-anomaly-auditor (v1.0.1)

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
