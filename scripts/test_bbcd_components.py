# -*- coding: utf-8 -*-
"""混标组分串规范化最小自检（无框架，assert 直跑）：
.venv/Scripts/python scripts/test_bbcd_components.py"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from login_html import _normalize_consumable_item, _parse_multi_conc_str

# 真实样例（CK-CN-2026004 组分串截取，pageObj/detail 同构；组分名含括号）
RAW = "甲萘威:100200.0;多菌灵:50500.0;十三吗啉(克林菌):99500.0"
out = _normalize_consumable_item({"concentration": RAW, "concentrationUnitName": "μg/L"})
assert out["concentration"] == (
    "甲萘威:100200.0(μg/L);多菌灵:50500.0(μg/L);十三吗啉(克林菌):99500.0(μg/L)"
), out["concentration"]

# 幂等：已是程序括号格式 → 原样返回
s2 = "甲萘威:100(μg/L);多菌灵:50.0(μg/L)"
assert _normalize_consumable_item({"concentration": s2, "concentrationUnitName": "μg/L"})["concentration"] == s2

# 单值串 / 无全局单位 → 不改写（走现有单源模式）
assert _normalize_consumable_item({"concentration": "1000.0", "concentrationUnitName": "μg/mL"})["concentration"] == "1000.0"
assert _normalize_consumable_item({"concentration": RAW, "concentrationUnitName": ""})["concentration"] == RAW

# 值非法的组分跳过，剩余 ≥2 才改写；只剩 1 个不改写
out5 = _normalize_consumable_item({"concentration": "甲萘威:abc;多菌灵:50500.0;西玛津:100400.0", "concentrationUnitName": "μg/L"})
assert "甲萘威" not in out5["concentration"] and "多菌灵:50500.0(μg/L)" in out5["concentration"]
assert _normalize_consumable_item({"concentration": "甲萘威:abc;多菌灵:50500.0", "concentrationUnitName": "μg/L"})["concentration"] == "甲萘威:abc;多菌灵:50500.0"

# _parse_multi_conc_str（save_solution_mix 多组分分支用）
mc = _parse_multi_conc_str("甲萘威:100(μg/L);多菌灵:50.0(μg/L)")
assert mc and abs(mc[0][1] - 100) < 1e-9 and mc[1][0] == "多菌灵"
assert _parse_multi_conc_str("1000.0") is None
assert _parse_multi_conc_str("甲萘威:100(μg/L)") is None  # 单组分不算多组分

print("test_bbcd_components: all ok")
