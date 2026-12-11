# ponytail: A→D直配溯源自检(期间核查"标准物质信息为空"修复的回归守卫); 运行: .venv/Scripts/python test_crm_ad.py
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from login_html import _extract_crm_from_chain

# 1) A→D 直配: D 自身 detailList 带 A 源信息,应提取到 CRM 且名称从行兜底
ad = [{'level': 'D', 'original_code': 'A-123', 'parent_name': '', '_detail_list': [
    {'originalCode': 'A-123', 'originalName': '萘',
     'originalNo': '萘\nCK-CG-2025117-[0.005-1.00]-20251117', 'originalConcentration': '99.5(%)'}]}]
crm = _extract_crm_from_chain(ad)
assert crm and crm['controlled_no'] == 'CK-CG-2025117-[0.005-1.00]-20251117', crm
assert crm['name'] == '萘' and crm['purity'] == 0.995, crm

# 2) 混源 D(A+B): 只认 A 源行, B 行不串号
mix = [{'level': 'D', 'original_code': 'A-123,B-456', 'parent_name': '', '_detail_list': [
    {'originalCode': 'B-456', 'originalName': 'B液', 'originalNo': 'B液\nCK-CG-9999',
     'originalConcentration': '1.0(mg/mL)'},
    {'originalCode': 'A-123', 'originalName': '萘', 'originalNo': '萘\nCK-CG-2025117',
     'originalConcentration': '99.5(%)'}]}]
crm2 = _extract_crm_from_chain(mix)
assert crm2 and crm2['controlled_no'] == 'CK-CG-2025117' and crm2['name'] == '萘', crm2

# 3) 无 A 源行的 D(B/C 链中段)仍跳过 → None(旧行为不回归)
bc = [{'level': 'D', 'original_code': 'C-100', 'parent_name': '', '_detail_list': [
    {'originalCode': 'C-100', 'originalName': 'x', 'originalNo': 'x\nCK-FCM-1',
     'originalConcentration': ''}]}]
assert _extract_crm_from_chain(bc) is None

# 4) B/C 带 A 源(原有路径): 名称精确匹配分支不回归
b = [{'level': 'B', 'original_code': 'A-123', 'parent_name': '萘', '_detail_list': [
    {'originalCode': 'A-123', 'originalName': '萘', 'originalNo': '萘\nCK-CG-2025117',
     'originalConcentration': '99.5(%)'}]}]
crm4 = _extract_crm_from_chain(b)
assert crm4 and crm4['controlled_no'] == 'CK-CG-2025117' and crm4['name'] == '萘', crm4

print('ALL_OK')
