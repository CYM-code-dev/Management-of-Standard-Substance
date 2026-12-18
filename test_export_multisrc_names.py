# -*- coding: utf-8 -*-
"""自检：多源 D 记录导出时母体标液列首点行应显示"名称+浓度"两行（场景三/四）。
单源只显示浓度数值；混标组分行走 componentName（已有逻辑，回归确认不破坏）。
"""
import json
import zipfile
import re
import html as html_mod

import login_html

app = login_html.app
app.config['TESTING'] = True


def _export(payload):
    client = app.test_client()
    with client.session_transaction() as s:
        s['logged_in'] = True
    resp = client.post('/api/lims/export_bbcd_docx', data=json.dumps(payload),
                       content_type='application/json')
    assert resp.status_code == 200, f"export failed: {resp.status_code} {resp.data[:200]}"
    return resp.data


def _docx_paragraphs(data):
    """按表格顺序取单元格文本（简化：全部 w:t 拼接按段落切）。"""
    import io
    z = zipfile.ZipFile(io.BytesIO(data))
    xml = z.read('word/document.xml').decode('utf-8')
    text = re.sub(r'</w:p>', '\n', xml)
    text = re.sub(r'<[^>]+>', '', text)
    return [html_mod.unescape(t).strip() for t in text.split('\n') if t.strip()]


def _row(payload):
    return {
        'receivedQuantity': '0.10', 'medium': '正己烷', 'volume': '10.00',
        'configurationConcentration': '1.01', 'configurationUnit': 'μg/mL',
        'receivedUint': 'mL', 'resultCode': 'CK-CG-2OT-1.00-20261217',
        'originalNo': 'CG2026175\nCK-CG-2026175-101.40-20261218', 'dilutionIdx': 0,
    }


# 场景三：两个母体（首点 2 行）+ 逐级链 1 行
payload = {
    'solution_name': '18OT', 'solution_code': 'CK-CG-18OT-[0.002-0.20]-20261217',
    'detail_list': [
        dict(_row(None), originalName='四辛基锡烷', originalConcentration='101.40(μg/mL)'),
        dict(_row(None), originalName='17种有机锡混标', originalConcentration='100.00(μg/mL)',
             configurationConcentration='1.00'),
        dict(_row(None), originalName='', originalConcentration='1.00(μg/mL)',
             configurationConcentration='0.20', resultCode='CK-CG-18OT-0.20-20261217', dilutionIdx=1),
    ],
}
paras = _docx_paragraphs(_export(payload))
joined = '\n'.join(paras)
assert '四辛基锡烷' in joined and '17种有机锡混标' in joined, f"首点行缺名称: {paras[:40]}"
# 逐级链行只有浓度，不带名称
idx_020 = paras.index('CK-CG-18OT-0.20-20261217')
assert '0.20' in paras, "链行浓度缺失"
print('场景三 多源首点行名称+浓度: OK')

# 场景一：单源只显示浓度数值（回归：不额外带名称）
payload1 = {
    'solution_name': '1OT', 'solution_code': 'CK-CG-1OT-[0.10-1.00]-20261217',
    'detail_list': [
        dict(_row(None), originalName='四辛基锡烷', originalConcentration='101.40(μg/mL)'),
        dict(_row(None), originalName='', originalConcentration='1.00(μg/mL)',
             configurationConcentration='0.20', resultCode='CK-CG-1OT-0.20-20261217', dilutionIdx=1),
    ],
}
paras1 = _docx_paragraphs(_export(payload1))
# 表头"标准物质名称"本来就有名称；数据行区（末个表头'有效期'之后）只应出现浓度数值
_data1 = paras1[paras1.index('有效期', paras1.index('母体标液(μg/mL)')) + 1:]
assert '四辛基锡烷' not in _data1, f"单源数据行不应显示名称: {_data1[:10]}"
print('场景一 单源只显示浓度数值: OK')

# 混标组分行（componentName）回归：仍两行"物质名+浓度值"
payloadm = {
    'solution_name': 'mix', 'solution_code': 'CK-CG-mix-[0.10-1.00]-20261217',
    'detail_list': [
        dict(_row(None), componentName='dpm', originalName='3PAE混标',
             originalConcentration='100.00(μg/mL)', configurationConcentration='1.00'),
        dict(_row(None), componentName='dnop', originalName='3PAE混标',
             originalConcentration='100.00(μg/mL)', configurationConcentration='1.00'),
    ],
}
parasm = _docx_paragraphs(_export(payloadm))
assert 'dpm' in parasm and 'dnop' in parasm, f"混标组分名缺失: {parasm[:30]}"
print('混标 componentName 两行显示: OK')

# 场景四(合并导出)：di=-1 祖先行带真实名称 → 名称+浓度；di=0 单行(名称=溶液自身名，恢复回退泄漏) → 只显示数值
rowA = {'receivedQuantity': '0.40', 'medium': '正己烷', 'volume': '2.00',
        'configurationConcentration': '0.20', 'configurationUnit': 'μg/mL',
        'receivedUint': 'mL', 'resultCode': 'CK-CG-18OT-0.20-20261217', 'dilutionIdx': 1}
payloadg = {
    'solution_name': '18OT', 'solution_code': 'CK-CG-18OT-[0.002-0.20]-20261217',
    'is_merged_export': True,
    'detail_list': [
        dict(rowA, dilutionIdx=-1, originalName='四辛基锡烷', originalConcentration='101.40(μg/mL)',
             receivedQuantity='0.10', volume='10.00', configurationConcentration='1.01',
             resultCode='CK-CG-2OT-1.00-20261217'),
        dict(rowA, dilutionIdx=-1, originalName='17种有机锡混标', originalConcentration='100.00(μg/mL)',
             receivedQuantity='1.00', volume='10.00', configurationConcentration='10.00',
             resultCode='CK-CG-2OT-1.00-20261217'),
        dict(rowA, dilutionIdx=0, originalName='18OT', originalConcentration='1.00(μg/mL)',
             configurationConcentration='0.20'),
        dict(rowA, dilutionIdx=1, originalName='', originalConcentration='0.20(μg/mL)',
             configurationConcentration='0.10', resultCode='CK-CG-18OT-0.10-20261217'),
    ],
}
parasg = _docx_paragraphs(_export(payloadg))
_data = parasg[parasg.index('有效期', parasg.index('母体标液(μg/mL)')) + 1:]
assert '四辛基锡烷' in _data and '17种有机锡混标' in _data, f"祖先行缺名称: {_data[:16]}"
# 泄漏自身名不应出现（18OT 不是母体名）；链行只有数值
assert '18OT' not in _data, f"自身名泄漏到母体标液列: {_data[:16]}"
print('合并导出祖先行名称+浓度、自身名不泄漏: OK')

# 场景五(合并导出链内中间产物)：祖先链 B(1014)→C(101.40) 与 17种 并存时，
# 表头编号应只列根源 [1014, 100.00]，中间产物 101.40 不列
rowB = {'medium': '正己烷', 'configurationUnit': 'μg/mL', 'receivedUint': 'mL'}
payloadh = {
    'solution_name': '18OT', 'solution_code': 'CK-CG-18OT-[0.002-0.20]-20261217',
    'is_merged_export': True,
    'detail_list': [
        dict(rowB, dilutionIdx=-1, originalName='四辛基锡烷', originalConcentration='1014(μg/mL)',
             originalNo='CG2026175\nCK-CG-2026175-1014-20261217',
             resultCode='CK-CG-2026175-101.40-20261218'),
        dict(rowB, dilutionIdx=-1, originalName='四辛基锡烷', originalConcentration='101.40(μg/mL)',
             originalNo='CG2026175\nCK-CG-2026175-101.40-20261218',
             resultCode='CK-CG-2OT-1.00-20261217'),
        dict(rowB, dilutionIdx=-1, originalName='17种有机锡混标', originalConcentration='100.00(μg/mL)',
             originalNo='CG2026147\nCK-CG-2026147-100.00-20260610',
             resultCode='CK-CG-2OT-1.00-20261217'),
        dict(rowB, dilutionIdx=0, originalName='18OT', originalConcentration='1.00(μg/mL)',
             originalNo='', resultCode='CK-CG-18OT-0.20-20261217'),
    ],
}
parash = _docx_paragraphs(_export(payloadh))
_hdr = parash[:parash.index('母体标液(μg/mL)')]
assert any(p.startswith('CK-CG-2026175-1014-20261217') for p in _hdr), '表头缺根源编号 1014'
assert any(p.startswith('CK-CG-2026147-100.00-20260610') for p in _hdr), '表头缺根源编号 100.00'
assert not any('101.40' in p for p in _hdr), '中间产物 101.40 不应列入表头'
print('合并导出表头剔除链内中间产物: OK')

print('\n全部通过')
