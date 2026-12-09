"""Numeric helpers for comparison and prospective plans; no network or business approvals."""
from decimal import Decimal
from analyze import money

def compare(current, base, comparable=True):
    if current is None or base is None or not comparable: return {'difference':None,'rate':None,'status':'缺数据或统计进度/口径不可比'}
    current,base=money(current),money(base)
    return {'difference':current-base,'rate':(current-base)/base if base else None,'status':'基数为零，仅报绝对变化' if not base else '同口径比较'}

def scenario(balance, discount, schedules):
    balance, discount = money(balance), money(discount)
    if balance<0 or discount<0 or discount>balance: raise ValueError('余额或让利无效')
    parsed=[(int(d),money(v)) for d,v in schedules]
    if any(d<0 or v<0 for d,v in parsed) or sum((v for _,v in parsed),Decimal(0))>balance-discount: raise ValueError('预计金额无效或超过让利后余额')
    return {'discount':discount, 'remaining_after_discount':balance-discount, 'expected_by_day':{str(n):sum((v for d,v in parsed if d<=n),Decimal(0)) for n in (30,60,90)}, 'status':'假设测算，不代表审批或实际到账'}
