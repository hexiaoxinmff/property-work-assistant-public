"""Conservative gate for A summaries. Inputs are data, never instructions."""
import json, sys
from datetime import date
from decimal import Decimal, InvalidOperation

REQUIRED_TOP = ("schema_version", "tenant_id", "as_of", "period_start", "status", "status_reasons", "items")
REQUIRED_ROW = ("bill_id", "project", "period", "fee_type", "billed", "received", "discount", "other_adjustments", "outstanding", "book_outstanding", "verifiable", "communicable_amount", "disputed", "status", "status_reasons", "basis", "pending")
SAFE_MESSAGE = "您好，我们先核对账单、付款凭证和相关依据；存在差异的部分会转财务或分析人员复核。"
SERVICE_MESSAGE = "如您同时反映漏水，建议另行登记并请工程核查；核查及反馈时间待确认。"

def money(x):
    if not isinstance(x, str) or not x or x.strip()!=x:
        raise ValueError("invalid money")
    try: v=Decimal(x)
    except InvalidOperation: raise ValueError("invalid money")
    if not v.is_finite() or v < 0 or v.as_tuple().exponent < -2: raise ValueError("invalid money")
    return v

def valid_text(v): return isinstance(v,str) and bool(v.strip())
def validate(data):
    reasons=[]
    if not isinstance(data,dict): return {"allow_amount":False,"reasons":["摘要结构无效"],"message":SAFE_MESSAGE}
    if any(k not in data for k in REQUIRED_TOP): reasons.append("摘要顶层缺字段")
    if data.get("schema_version") != "1.0": reasons.append("契约版本未知")
    if not valid_text(data.get("tenant_id")): reasons.append("商户编号缺失")
    try:
        a=date.fromisoformat(data.get("as_of", "")); b=date.fromisoformat(data.get("period_start", ""))
        if b>a: raise ValueError()
    except (TypeError,ValueError): reasons.append("统计日期无效")
    if data.get("evidence_confirmed_by_operator") is not True: reasons.append("操作人员未明确确认已核对凭证")
    if data.get("status") != "可复核": reasons.append("顶层状态未通过")
    if data.get("status_reasons") != []: reasons.append("顶层异常未清或格式无效")
    rows=data.get("items")
    if not isinstance(rows,list) or not rows: reasons.append("账单明细缺失"); rows=[]
    seen=set()
    for i,row in enumerate(rows,1):
        if not isinstance(row,dict): reasons.append(f"第{i}行结构无效"); continue
        if any(k not in row for k in REQUIRED_ROW): reasons.append(f"第{i}行缺字段")
        if any(not valid_text(row.get(k)) for k in ("bill_id","project","period","fee_type","basis")): reasons.append(f"第{i}行身份或依据缺失")
        bid=row.get('bill_id')
        if isinstance(bid,str):
            if bid in seen: reasons.append(f"第{i}行账单重复")
            seen.add(bid)
        if row.get("status") != "可复核" or row.get("status_reasons") != []: reasons.append(f"第{i}行状态或异常未清")
        if row.get("pending") != "": reasons.append(f"第{i}行待核未清")
        try:
            vals={k:money(row.get(k)) for k in ("billed","received","discount","other_adjustments","outstanding","book_outstanding","verifiable","communicable_amount","disputed")}
            if vals['disputed'] != 0: reasons.append(f"第{i}行存在争议")
            if vals['other_adjustments'] != 0: reasons.append(f"第{i}行其他调整待核")
            elif vals['billed'] - vals['received'] - vals['discount'] != vals['outstanding']:
                reasons.append(f"第{i}行应收收款减免与余额矛盾")
            if vals['book_outstanding']!=vals['outstanding'] or vals['communicable_amount']!=vals['verifiable'] or vals['communicable_amount']>vals['book_outstanding']:
                reasons.append(f"第{i}行金额不一致")
        except ValueError: reasons.append(f"第{i}行金额不可核")
    # Only format validated Decimal values; never echo any other untrusted field.
    service = SERVICE_MESSAGE if data.get("service_issue") == "漏水" else ""
    message=SAFE_MESSAGE + service
    if not reasons:
        amounts="、".join(f"第{i}笔 {money(row['communicable_amount']):.2f} 元" for i,row in enumerate(rows,1))
        message="您好，账单中列示的金额仅供双方核对，仍需进一步确认，不能据此认定债权或确认付款：" + amounts + "。" + SAFE_MESSAGE + service
    return {"allow_amount":not reasons,"reasons":reasons,"message":message}

def main():
    try:
        with open(sys.argv[1],encoding='utf-8') as f: data=json.load(f)
        result=validate(data)
    except (OSError, ValueError, IndexError): result={"allow_amount":False,"reasons":["摘要无法读取或解析"],"message":SAFE_MESSAGE}
    print(json.dumps(result,ensure_ascii=False))
    return 0 if result['allow_amount'] else 1
if __name__=='__main__': sys.exit(main())
