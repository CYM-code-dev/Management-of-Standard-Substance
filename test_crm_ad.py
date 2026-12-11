# ponytail: A→D直配溯源自检(期间核查"标准物质信息为空"修复的回归守卫); 运行: .venv/Scripts/python test_crm_ad.py
# A源行真实契约: detailList源行 originalCode='L-<领用id>'(旧数据'A-…'), originalNo="A-xxxx\nCIRSxxx\nCK-CG-xxx"
# 或缺 originalNo(A→D直配,编号取记录 solutionCode 前3段)
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from login_html import _extract_crm_from_chain

# 1) A→D 直配真实形态(D-10494): L-源行无 originalNo + 移取/定容分组行 → 编号取 solutionCode 前3段
ad = [{'level': 'D', 'original_code': 'A-25590',
       'solution_code': 'CK-CG-2026005-[0.005-1.00]-20261103', 'parent_name': '',
       '_detail_list': [
           {'groupName': '移取体积', 'originalCode': None, 'originalName': None, 'receivedQuantity': 0.0},
           {'groupName': '定容体积', 'originalCode': None, 'originalName': None, 'receivedQuantity': 0.0},
           {'originalCode': 'L-135971', 'originalId': 135971, 'originalName': '24种多环芳烃混标 GB/T28189',
            'originalConcentration': '100(mg/L)'}]}]
crm = _extract_crm_from_chain(ad)
assert crm and crm['controlled_no'] == 'CK-CG-2026005', crm
assert crm['name'] == '24种多环芳烃混标 GB/T28189' and crm['purity'] == 100.0, crm

# 2) 源行带 originalNo 三行(B-3531 形态) → 取末行 CK-CG,不用前缀兜底
b2 = [{'level': 'B', 'original_code': 'A-25590', 'parent_name': '24种多环芳烃混标 GB/T28189',
       'solution_code': 'CK-CG-2026005-1.00-20260615',
       '_detail_list': [{'originalCode': 'L-115825', 'originalId': 115825,
                         'originalName': '24种多环芳烃混标 GB/T28189',
                         'originalNo': 'A-25590\nCIRS402362-2\nCK-CG-2026005',
                         'originalConcentration': '100(mg/L)', 'volume': '10.00'}]}]
crm2 = _extract_crm_from_chain(b2)
assert crm2 and crm2['controlled_no'] == 'CK-CG-2026005' and crm2['name'] == '24种多环芳烃混标 GB/T28189', crm2

# 3) 混源 D(A+B): B 源行被排除,只认 A/L 源行,不串号
mix = [{'level': 'D', 'original_code': 'A-123,B-456', 'parent_name': '',
        'solution_code': 'CK-CG-2025117-[0.1-1.0]-20251117',
        '_detail_list': [
            {'originalCode': 'B-456', 'originalName': 'B液', 'originalNo': 'B液\nCK-CG-9999',
             'originalConcentration': '1.0(mg/mL)'},
            {'originalCode': 'L-999', 'originalName': '萘', 'originalNo': 'A-123\nCK-CG-2025117',
             'originalConcentration': '99.5(%)'}]}]
crm3 = _extract_crm_from_chain(mix)
assert crm3 and crm3['controlled_no'] == 'CK-CG-2025117' and crm3['name'] == '萘', crm3

# 4) 无 A 源的 D(B/C 链中段)仍跳过 → None(旧行为不回归)
bc = [{'level': 'D', 'original_code': 'C-100', 'parent_name': '', '_detail_list': [
    {'originalCode': 'C-100', 'originalName': 'x', 'originalNo': 'x\nCK-FCM-1',
     'originalConcentration': ''}]}]
assert _extract_crm_from_chain(bc) is None

# 5) B/C 带 A 源(原有路径): 名称精确匹配分支不回归
b = [{'level': 'B', 'original_code': 'A-123', 'parent_name': '萘', '_detail_list': [
    {'originalCode': 'A-123', 'originalName': '萘', 'originalNo': '萘\nCK-CG-2025117',
     'originalConcentration': '99.5(%)'}]}]
crm5 = _extract_crm_from_chain(b)
assert crm5 and crm5['controlled_no'] == 'CK-CG-2025117' and crm5['name'] == '萘', crm5

print('ALL_OK')
