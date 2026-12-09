# -*- coding: utf-8 -*-
"""钉钉群消息自动通知：标液即将过期提醒。

每个工作日 15:00（trigger_hour 可配置）：
  1. 获取一个存活的 LIMS 会话（内存→磁盘 session 文件→OCR 自动登录）；
  2. 查询全部 储备液(B)/应用液(C)/工作液(D)，筛选「即将过期」且配制人在名单内、
     总有效期>阈值、未废弃的记录；
  3. 加签后以 markdown 推送到钉钉群。

设计要点：
- 不复制 login_html 的登录/查询逻辑，复用其 RemoteSystem 与 getSolutionAdata 调用范式；
- 通过 sys.modules['__main__'] 取得「正在运行的」login_html（生产里它是 __main__），
  避免 `import login_html` 造成二次执行/第二份 Flask 实例；
- 验证码是算术题 A+B（0~9，仅加法）：ddddocr 读出后取前两位数字字符求和作为答案，
  天然屏蔽尾部 '=?' 的误读（实测 6/6 准确）。

无前端；由 login_html.__main__ 在 WERKZEUG_RUN_MAIN 守卫下调用 start() 拉起后台线程。
也可命令行手动触发：python dingtalk_notify.py --run-now / --test-send
"""
import base64
import datetime
import glob
import hashlib
import hmac
import json
import os
import re
import sys
import threading
import time
from urllib.parse import quote_plus

import requests

import lims_auto_login

CONFIG_FILE = "config.json"
STATE_FILE = "dingtalk_state.json"
_DINGTALK_LOG = "[DingTalk]"

# 调度状态（_last_run_date / _last_eod_alert_date 持久化到 STATE_FILE，重启不丢）
_flag = False
_thread = None
_last_run_date = None     # 当天已成功发送（或确认无到期项）→ 当天不再重试/补发
_last_eod_alert_date = None  # 当天已发过"截止查询失败"最终警告 → 每天最多1条
_last_attempt_dt = None   # 上次尝试时刻 → 控制 retry_interval_minutes 重试间隔
_last_excel_notify_date = None  # Excel月度提醒：当天已成功发送（或确认无到期项）→ 当天不再重试
_last_excel_attempt_dt = None   # Excel月度提醒：上次尝试时刻 → 控制重试间隔
_last_device_remind_date = None  # 设备使用率提醒：当天已发送 → 当天不再重试
_last_device_check_date = None   # 设备使用率检查：当天已处理 → 当天不再重试
_last_device_attempt_dt = None   # 设备使用率：上次尝试时刻 → 控制重试间隔
_last_inventory_run = None       # 入库提醒：已完成时段 "YYYY-MM-DD HH:MM"（每天两个时段各自判重）
_last_inventory_attempt_dt = None  # 入库提醒：上次尝试时刻 → 控制重试间隔

# 入库提醒时段（工作日各查一次 LIMS 未入库样品并提醒）
_INVENTORY_SLOTS = ("09:00", "15:00")

_last_photo_run = None           # 制样照片提醒：已完成时段 "YYYY-MM-DD HH:MM"（每天两个时段各自判重）
_last_photo_attempt_dt = None    # 制样照片提醒：上次尝试时刻 → 控制重试间隔
_photo_reminded_nos = {}         # 制样照片提醒：已提醒过的单号 → 提醒日期（一次即止）
_photo_ok_nos = {}               # 制样照片提醒：已确认有照片的单号 → 确认日期（免重复查）

# 制样照片提醒时段（工作日各查一次）
_PHOTO_SLOTS = ("10:00", "14:00")

_last_order_run = None           # 16143下单提醒：已完成时段 "YYYY-MM-DD HH:MM"
_last_order_attempt_dt = None    # 16143下单提醒：上次尝试时刻 → 控制重试间隔
_order_reminded_nos = {}         # 16143下单提醒：已提醒过的单号 → 提醒日期（一次即止）

# 16143项目下单提醒时段（工作日16:00一次）
_ORDER_SLOTS = ("16:00",)

_last_exceed_notify_date = None  # 超标月报：当天已成功发送（或确认无超标）→ 当天不再重试
_last_exceed_attempt_dt = None   # 超标月报：上次尝试时刻 → 控制重试间隔

# 超标周报：每周三 [9,11) 窗口触发（节假日顺延下一工作日）；默认实验室名单（config orgs 可覆盖）
_EXCEED_ORGS_DEFAULT = ("消费品实验室", "食品接触材料实验室", "物理实验室", "医疗器械实验室")


# ==================== 配置 / 工作日 ====================
def _load_cfg():
    try:
        with open(CONFIG_FILE, encoding="utf-8") as f:
            return json.load(f).get("dingtalk") or {}
    except Exception as e:
        print(f"{_DINGTALK_LOG} 读取 config.json 失败: {e}")
        return {}


def _departments():
    """读 config.json 根的 departments（_load_cfg 只返回 dingtalk 段，取不到）。"""
    try:
        with open(CONFIG_FILE, encoding="utf-8") as f:
            return (json.load(f).get("departments") or {})
    except Exception:
        return {}


def _load_state():
    """读取持久化状态（last_run_date / last_eod_alert_date / last_excel_notify_date /
    last_device_remind_date / last_device_check_date / last_inventory_run），
    使重启后判重/补发正确。"""
    global _last_run_date, _last_eod_alert_date, _last_excel_notify_date
    global _last_device_remind_date, _last_device_check_date
    try:
        with open(STATE_FILE, encoding="utf-8") as f:
            st = json.load(f)
    except Exception:
        return
    for key, target in (
        ("last_run_date", "_last_run_date"),
        ("last_excel_notify_date", "_last_excel_notify_date"),
        ("last_device_remind_date", "_last_device_remind_date"),
        ("last_device_check_date", "_last_device_check_date"),
        ("last_eod_alert_date", "_last_eod_alert_date"),
        ("last_exceed_notify_date", "_last_exceed_notify_date"),
    ):
        v = st.get(key)
        if not v:
            continue
        try:
            d = datetime.datetime.strptime(str(v)[:10], "%Y-%m-%d").date()
        except Exception:
            continue
        globals()[target] = d
    # last_inventory_run 是 "日期 时段" 复合串（如 "2026-09-10 09:00"），原样恢复
    global _last_inventory_run
    _last_inventory_run = st.get("last_inventory_run") or None
    # 制样照片提醒：已完成时段 + 已提醒单号（一次即止）；45 天前旧编号清除（查询窗口仅30天）
    global _last_photo_run, _photo_reminded_nos, _photo_ok_nos
    _last_photo_run = st.get("last_photo_run") or None
    cutoff = (datetime.date.today() - datetime.timedelta(days=45)).isoformat()
    _photo_reminded_nos = {k: v for k, v in (st.get("photo_reminded_nos") or {}).items()
                           if str(v) >= cutoff}
    _photo_ok_nos = {k: v for k, v in (st.get("photo_ok_nos") or {}).items()
                     if str(v) >= cutoff}
    # 16143下单提醒：已完成时段 + 已提醒单号（一次即止），同一 cutoff 清理
    global _last_order_run, _order_reminded_nos
    _last_order_run = st.get("last_order_run") or None
    _order_reminded_nos = {k: v for k, v in (st.get("order_reminded_nos") or {}).items()
                           if str(v) >= cutoff}


def _save_state():
    """持久化当天状态。"""
    try:
        st = {
            "last_run_date": _last_run_date.isoformat() if _last_run_date else None,
            "last_eod_alert_date": _last_eod_alert_date.isoformat() if _last_eod_alert_date else None,
            "last_excel_notify_date": _last_excel_notify_date.isoformat() if _last_excel_notify_date else None,
            "last_device_remind_date": _last_device_remind_date.isoformat() if _last_device_remind_date else None,
            "last_device_check_date": _last_device_check_date.isoformat() if _last_device_check_date else None,
            "last_inventory_run": _last_inventory_run,
            "last_photo_run": _last_photo_run,
            "photo_reminded_nos": _photo_reminded_nos,
            "photo_ok_nos": _photo_ok_nos,
            "last_order_run": _last_order_run,
            "order_reminded_nos": _order_reminded_nos,
            "last_exceed_notify_date": _last_exceed_notify_date.isoformat() if _last_exceed_notify_date else None,
        }
        with open(STATE_FILE, "w", encoding="utf-8") as f:
            json.dump(st, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"{_DINGTALK_LOG} 写状态文件失败: {e}")


def _date_set(cfg, key):
    out = set()
    for s in cfg.get(key, []) or []:
        try:
            out.add(datetime.datetime.strptime(str(s).strip()[:10], "%Y-%m-%d").date())
        except Exception:
            continue
    return out


def _lh_holidays(year):
    """从正在运行的 login_html 取该年度节假日映射（{iso_date: bool}，true=放假/false=补班）；无则 None。"""
    try:
        lh = _get_lh()
        fn = getattr(lh, "get_holidays", None)
        if fn:
            mapping, _src = fn(year)
            return mapping
    except Exception as e:
        print(f"{_DINGTALK_LOG} 读取节假日缓存失败 year={year}: {e}")
    return None


def is_workday(d, cfg=None):
    """d: datetime.date。
    优先级：config.json 手动覆盖(extra_workdays/holidays) > 共享节假日缓存(法定假日/调休) > 周一~周五。"""
    cfg = cfg if cfg is not None else _load_cfg()
    ds_h = _date_set(cfg, "holidays")
    ds_w = _date_set(cfg, "extra_workdays")
    if d in ds_w:
        return True
    if d in ds_h:
        return False
    mapping = _lh_holidays(d.year)
    if mapping:
        key = d.strftime("%Y-%m-%d")
        if key in mapping:
            return not mapping[key]   # true=放假→非工作日；false=补班→工作日
    return d.weekday() < 5


def next_workday(d, cfg=None):
    """从 d 的次日开始，首个工作日。"""
    cfg = cfg if cfg is not None else _load_cfg()
    cur = d + datetime.timedelta(days=1)
    # 上限 40 天，防配置异常死循环
    for _ in range(40):
        if is_workday(cur, cfg):
            return cur
        cur += datetime.timedelta(days=1)
    return cur


def prev_workday(d, cfg=None):
    """d 之前（不含 d）最近的工作日。"""
    cfg = cfg if cfg is not None else _load_cfg()
    cur = d - datetime.timedelta(days=1)
    # 上限 40 天，防配置异常死循环
    for _ in range(40):
        if is_workday(cur, cfg):
            return cur
        cur -= datetime.timedelta(days=1)
    return cur


def _add_workdays(d, n, cfg=None):
    """d 之后第 n 个工作日（d 本身不计）。用于"受理日期+2个工作日"的宽限期判断。"""
    cfg = cfg if cfg is not None else _load_cfg()
    cur = d
    found = 0
    # 上限 60 天，防配置异常死循环
    for _ in range(60):
        cur += datetime.timedelta(days=1)
        if is_workday(cur, cfg):
            found += 1
            if found >= n:
                return cur
    return cur


def _parse_expiry_date(val):
    """把 Excel 有效期单元格原值解析成 datetime.date；失败返回 None。
    支持 datetime/date 对象与多种日期字符串格式。"""
    if val is None:
        return None
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    s = str(val).strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d",
                "%d-%m-%Y", "%m/%d/%Y", "%Y年%m月%d日"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def _excel_target_date(year, month, day, cfg=None):
    """月度提醒的目标发送日：从 day 号往前回溯到首个工作日
    （day 是工作日即用 day；否则回到上一个工作日）。25 号每月都有，无月末越界。"""
    cfg = cfg if cfg is not None else _load_cfg()
    d = datetime.date(year, month, day)
    for _ in range(day):
        if is_workday(d, cfg):
            return d
        d -= datetime.timedelta(days=1)
    return d


def _nth_workday_after_26(year, month, n, cfg=None):
    """从 month 的 27 号起严格向后数的第 n 个工作日（n>=1）。
    27 号本身若是工作日即第 1 个；否则顺延。跨月/跨年由 timedelta 自然推进，
    is_workday 按各日期所在年取节假日缓存。"""
    cfg = cfg if cfg is not None else _load_cfg()
    cur = datetime.date(year, month, 27)
    found = 0
    for _ in range(40):
        if is_workday(cur, cfg):
            found += 1
            if found == n:
                return cur
        cur += datetime.timedelta(days=1)
    return cur


def _device_period(today):
    """本期 = 上月27号 ~ 本月26号（与 device_usage.csv 的 period_start/period_end 对齐，返回 ISO 串）。"""
    end = datetime.date(today.year, today.month, 26)
    first = datetime.date(today.year, today.month, 1)
    start = (first - datetime.timedelta(days=1)).replace(day=27)  # 上月末日→replace 为上月27号
    return start.isoformat(), end.isoformat()


# ==================== LIMS 会话获取 ====================
def _get_lh():
    """取得正在运行的 login_html 模块。
    生产环境 login_html 以 __main__ 运行；此处直接取 __main__，避免二次 import 执行。"""
    m = sys.modules.get("__main__")
    if m and hasattr(m, "RemoteSystem") and hasattr(m, "user_systems"):
        return m
    import login_html  # 独立测试时（login_html 非 __main__）正常导入一次
    return login_html


def _acquire_system(cfg):
    """按 内存会话→磁盘 session 文件→OCR 登录 的顺序取一个可用 RemoteSystem；无则 None。"""
    lh = _get_lh()
    RemoteSystem = lh.RemoteSystem

    # 1) 内存中存活会话
    for sys_ in list(lh.user_systems.values()):
        if getattr(sys_, "current_user", None):
            try:
                if sys_.verify_session():
                    return sys_
            except Exception:
                continue

    # 2) 磁盘 session 文件（任意账号，统一在 login_html.SESSION_DIR 下）
    sess_dir = getattr(lh, "SESSION_DIR", ".")
    for sess_file in glob.glob(os.path.join(sess_dir, "session_*.json")):
        username = os.path.basename(sess_file)[len("session_"):-len(".json")]
        sys_ = RemoteSystem("dt_" + username)
        sys_.current_user = username
        try:
            if sys_.load_session() and sys_.verify_session():
                print(f"{_DINGTALK_LOG} 复用磁盘会话: {username}")
                return sys_
        except Exception:
            continue

    # 3) OCR 自动登录（专用账号）—— 复用 lims_auto_login，返回 LoginResult
    #    （字段与 RemoteSystem 鸭子兼容：session/base_url/current_pid/current_real_name）
    acc = cfg.get("ocr_account") or {}
    if acc.get("username") and acc.get("password"):
        try:
            res = lims_auto_login.auto_login(acc["username"], acc["password"])
            if res:
                print(f"{_DINGTALK_LOG} OCR 登录成功（{res.current_real_name}）")
                return res
        except Exception as e:
            print(f"{_DINGTALK_LOG} OCR 登录异常: {e}")
    return None


# ==================== LIMS 查询 / 过滤 ====================
def _fetch_all(system, sol_type):
    """分页取某类型的全部有效记录（status=1）。复用 getSolutionAdata 范式。"""
    base = system.base_url
    url = f"{base}/detectionManager/manager/dtSolutionConfigure/getSolutionAdata"
    headers = {"Referer": f"{base}/web/solutionConfigure.html?menuId=544"}
    items, page = [], 1
    while page <= 50:
        params = {
            "_search": "false", "nd": str(int(time.time() * 1000)),
            "pageSize": 9999, "pageNo": page, "sidx": "", "sord": "asc",
            "solutionName": "", "solutionCode": "", "customType": "", "configStatus": "",
            "controlledNo": "", "storageLocation": "",
            "configureStartDate": "", "configureEndDate": "", "configureUserName": "",
            "receiveUserName": "", "auditStatus": "", "status": "1", "type": sol_type,
            "pid": system.current_pid or "", "pname": system.current_real_name or "",
            "loginId": system.current_pid or "",
        }
        resp = system.session.get(url, params=params, headers=headers, timeout=20)
        rd = (resp.json() or {}).get("resultData") or {}
        page_items = rd.get("voList", []) or []
        items.extend(page_items)
        if not rd.get("hasNext", False):
            break
        page += 1
    return items


def _fetch_pending_inventory(system):
    """查「轻工-释放项目统计」近30天样品，返回受理超4小时仍未入库的记录（按受理时间升序）。

    pageCustomQueryStatistics：query 为 JSON 串（受理起止日期），acceptTime 形如
    "2026-09-08 08"（小时精度），inventoryTime 为 null 表示未入库。"""
    base = system.base_url
    url = f"{base}/detectionManager/manager/statisticalAnalysis/pageCustomQueryStatistics"
    headers = {"Referer": f"{base}/web/"}
    today = datetime.date.today()
    query = json.dumps({
        "acceptStartTime": (today - datetime.timedelta(days=29)).isoformat(),
        "acceptEndTime": today.isoformat(),
    }, ensure_ascii=False)
    now = datetime.datetime.now()
    matches, page = [], 1
    while page <= 50:
        params = {
            "_search": "false", "nd": str(int(time.time() * 1000)),
            "pageSize": 9999, "pageNo": page, "sidx": "", "sord": "asc",
            "query": query, "name": "自定义查询", "deputyName": "轻工-释放项目统计",
            "pid": system.current_pid or "", "pname": system.current_real_name or "",
            "loginId": system.current_pid or "",
        }
        resp = system.session.get(url, params=params, headers=headers, timeout=20)
        rd = (resp.json() or {}).get("resultData") or {}
        for it in rd.get("voList", []) or []:
            if it.get("inventoryTime"):
                continue
            try:
                at = datetime.datetime.strptime(str(it.get("acceptTime") or "").strip(),
                                                "%Y-%m-%d %H")
            except Exception:
                continue
            if now >= at + datetime.timedelta(hours=4):
                matches.append(it)
        if not rd.get("hasNext", False):
            break
        page += 1
    matches.sort(key=lambda x: str(x.get("acceptTime") or ""))
    return matches


def _fetch_accept_users(system, detection_nos):
    """按检测单号（detectionNo 去掉末3位样品序号，如 TN26090315001→TN26090315）查
    detection/pageObj，返回 {单号: acceptUserName(客服)}。查不到的不入字典。"""
    base = system.base_url
    url = f"{base}/detectionManager/manager/detection/pageObj"
    headers = {"Referer": f"{base}/web/"}
    out = {}
    for no in detection_nos:
        params = {
            "_search": "false", "nd": str(int(time.time() * 1000)),
            "pageSize": 1, "pageNo": 1, "sidx": "", "sord": "asc",
            "detectionType": "PRODUCT", "orgId": "", "acceptUserId": "",
            "auditStatus": "", "keyword": no,
            "pid": system.current_pid or "", "pname": system.current_real_name or "",
            "loginId": system.current_pid or "",
        }
        try:
            resp = system.session.get(url, params=params, headers=headers, timeout=20)
            vo = ((resp.json() or {}).get("resultData") or {}).get("voList") or []
            if vo and vo[0].get("acceptUserName"):
                out[no] = vo[0]["acceptUserName"]
        except Exception as e:
            print(f"{_DINGTALK_LOG} 查客服失败 no={no}: {e}")
    return out


def _fetch_make_samples(system, cfg):
    """查近30天受理、制样标记 A 的样品（sample/pageObj），剔除「未收样」和受理
    未满 2 个工作日宽限期（含小时：受理时刻+2个工作日的同一时刻未到不算到期）的行，
    按检测单号分组：{detectionNo: [样品行, ...]}。"""
    base = system.base_url
    url = f"{base}/detectionManager/manager/sample/pageObj"
    headers = {"Referer": f"{base}/web/"}
    today = datetime.date.today()
    now = datetime.datetime.now()
    groups, page = {}, 1
    while page <= 50:
        params = {
            "_search": "false", "nd": str(int(time.time() * 1000)),
            "pageSize": 9999, "pageNo": page, "sidx": "", "sord": "asc",
            "acceptStartDate": (today - datetime.timedelta(days=29)).isoformat(),
            "acceptEndDate": today.isoformat(),
            "makeSampleMarkNames": "A",
            "sampleReceiveStatus": "SAMPLE_RECEIVE_STATUS_ALREADY",
            "pid": system.current_pid or "", "pname": system.current_real_name or "",
            "loginId": system.current_pid or "",
        }
        resp = system.session.get(url, params=params, headers=headers, timeout=20)
        rd = (resp.json() or {}).get("resultData") or {}
        for it in rd.get("voList", []) or []:
            if it.get("processStatus") == "未收样":
                continue
            try:
                at = datetime.datetime.strptime(
                    str(it.get("acceptTime") or "").strip(), "%Y-%m-%d %H:%M:%S")
            except Exception:
                try:
                    at = datetime.datetime.strptime(
                        str(it.get("acceptTime") or "").strip(), "%Y-%m-%d %H")
                except Exception:
                    continue
            due = datetime.datetime.combine(_add_workdays(at.date(), 2, cfg), at.time())
            if now < due:
                continue  # 受理未满2个工作日（到同一时刻），仍在宽限期内
            no = str(it.get("detectionNo") or "")
            if no:
                groups.setdefault(no, []).append(it)
        if not rd.get("hasNext", False):
            break
        page += 1
    return groups


def _has_photo(system, sample_id):
    """样品照片是否已上传（selectPhoto 的 resultData 非空即有照片）。"""
    base = system.base_url
    url = f"{base}/detectionManager/manager/samplePhoto/selectPhoto"
    headers = {"Referer": f"{base}/web/"}
    params = {
        "sampleId": sample_id,
        "pid": system.current_pid or "", "pname": system.current_real_name or "",
        "loginId": system.current_pid or "",
    }
    resp = system.session.get(url, params=params, headers=headers, timeout=20)
    rd = (resp.json() or {}).get("resultData")
    return bool(rd)


def _order_sample_ids(system, detection_no, fallback):
    """ListToNo 取整单全部样品 id。sample/pageObj 是不完整视图（部分样品不返回，
    曾致有照片的单子被误报无照片），照片检查必须用 ListToNo；空则回退 pageObj 行。"""
    base = system.base_url
    url = f"{base}/detectionManager/manager/samplePhoto/ListToNo"
    headers = {"Referer": f"{base}/web/"}
    params = {
        "_search": "false", "nd": str(int(time.time() * 1000)),
        "pageSize": 9999, "pageNo": 1, "sidx": "", "sord": "asc",
        "no": detection_no,
        "pid": system.current_pid or "", "pname": system.current_real_name or "",
        "loginId": system.current_pid or "",
    }
    resp = system.session.get(url, params=params, headers=headers, timeout=20)
    rd = (resp.json() or {}).get("resultData")
    items = rd.get("voList") if isinstance(rd, dict) else rd
    ids = [it.get("id") for it in (items or []) if it.get("id")]
    return ids or [s.get("id") for s in fallback]


def _report_ok(system, detection_no):
    """报告是否已 OK：reportGrant/pageObj 按 keyword=单号能查到记录即算报告已完成。
    不带 processStatus 过滤——报告状态会流转（待发放→待归档→已发放），
    按"待发放"过滤会漏掉已发放的单子。"""
    base = system.base_url
    url = f"{base}/detectionManager/manager/reportGrant/pageObj"
    headers = {"Referer": f"{base}/web/"}
    today = datetime.date.today()
    params = {
        "_search": "false", "nd": str(int(time.time() * 1000)),
        "pageSize": 1, "pageNo": 1, "sidx": "", "sord": "asc",
        "acceptStartDate": (today - datetime.timedelta(days=29)).isoformat(),
        "acceptEndDate": today.isoformat(),
        "sort": "0",
        "keyword": detection_no,
        "pid": system.current_pid or "", "pname": system.current_real_name or "",
        "loginId": system.current_pid or "",
    }
    resp = system.session.get(url, params=params, headers=headers, timeout=20)
    rd = (resp.json() or {}).get("resultData") or {}
    return bool(rd.get("voList"))


def _date_md(val):
    """受理/要求时间转 "MM-DD HH"：支持毫秒时间戳（pageAuditAll 的 acceptTime）
    与 "YYYY-MM-DD HH:MM:SS.0" 字符串；失败原样返回截断值。"""
    s = str(val or "").strip()
    try:
        return datetime.datetime.fromtimestamp(int(s) / 1000).strftime("%m-%d %H")
    except Exception:
        return s[5:13] if len(s) >= 13 else s


def _to_date(val):
    """日期值转 date：支持毫秒时间戳、"YYYY-MM-DD[ HH:MM:SS[.0]]"、ISO 串；失败返回 None。"""
    s = str(val or "").strip()
    try:
        return datetime.datetime.fromtimestamp(int(float(s)) / 1000).date()
    except Exception:
        pass
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.datetime.strptime(s[:19], fmt).date()
        except Exception:
            continue
    return None


_NUM = r"[-+]?\d+(?:\.\d+)?"


def _parse_limit(s):
    """standardVal（如 "≤50"/"≥5"/"10~20"）解析成限值结构；解析不了返回 None。
    ('max', v, strict)：上限型，report>v（strict 时 >=v）即超标；
    ('min', v, strict)：下限型，report<v（strict 时 <=v）即超标；
    ('range', lo, hi)：区间型，区间外即超标。
    ponytail: 纯数字按上限型处理（限值未带比较符时的假设）。"""
    t = re.sub(r"\s+", "", str(s or ""))
    m = re.fullmatch(rf"({_NUM})[~～\-–—]({_NUM})", t)
    if m:
        return ("range", float(m.group(1)), float(m.group(2)))
    m = re.match(rf"^([≤≦<])=?({_NUM})", t)
    if m:
        return ("max", float(m.group(2)), m.group(1) == "<")
    m = re.match(rf"^([≥≧>])=?({_NUM})", t)
    if m:
        return ("min", float(m.group(2)), m.group(1) == ">")
    m = re.match(rf"^({_NUM})\D*$", t)
    if m:
        return ("max", float(m.group(1)), False)
    return None


def _parse_report_val(s):
    """reportVal 取第一个数字（"506"/"0.03mg/kg"/"<0.01"）；非数值（"N.D."等）→ None。"""
    m = re.search(_NUM, str(s or ""))
    return float(m.group()) if m else None


def _is_exceed(limit, rv):
    """数值交叉核对：rv 为 None（非数值结果）或限值解析失败 → 不超标。"""
    if limit is None or rv is None:
        return False
    if limit[0] == "max":
        return rv >= limit[1] if limit[2] else rv > limit[1]
    if limit[0] == "min":
        return rv <= limit[1] if limit[2] else rv < limit[1]
    return rv < limit[1] or rv > limit[2]


def _exceed_selftest():
    """超标数值交叉核对的自检断言（--selfcheck）。"""
    assert _parse_report_val("506") == 506
    assert _parse_report_val("N.D.") is None
    assert _parse_report_val("<0.01") == 0.01
    assert _parse_report_val("0.03mg/kg") == 0.03
    assert _parse_limit("≤50") == ("max", 50.0, False)
    assert _parse_limit("<50") == ("max", 50.0, True)
    assert _parse_limit("≥5") == ("min", 5.0, False)
    assert _parse_limit("10~20") == ("range", 10.0, 20.0)
    assert _parse_limit("10-20") == ("range", 10.0, 20.0)
    assert _parse_limit("50 g/L") == ("max", 50.0, False)
    assert _parse_limit("未检出") is None
    assert _is_exceed(_parse_limit("≤50"), 506) is True
    assert _is_exceed(_parse_limit("≤50"), 50) is False
    assert _is_exceed(_parse_limit("<50"), 50) is True
    assert _is_exceed(_parse_limit("≥5"), 3) is True
    assert _is_exceed(_parse_limit("≥5"), 5) is False
    assert _is_exceed(_parse_limit("10~20"), 21) is True
    assert _is_exceed(_parse_limit("10~20"), 10) is False
    assert _is_exceed(_parse_limit("≤50"), None) is False
    assert _to_date(1796176800000) is not None
    assert _to_date("2026-11-17 17:16:05") == datetime.date(2026, 11, 17)
    assert _to_date("garbage") is None
    print("exceed selfcheck OK")


def _fetch_order_audits(system, cfg):
    """查受理日期在上一工作日~今天、16143项目（消费品实验室）、结果未审核的
    明细行（resultCheckIn/pageAuditAll，按 检测单×项目 一行），按检测单号分组：
    {detectionNo: [行, ...]}。"""
    base = system.base_url
    url = f"{base}/detectionManager/manager/resultCheckIn/pageAuditAll"
    headers = {"Referer": f"{base}/web/detectionResultAuditListMgt.html?menuId=43"}
    today = datetime.date.today()
    start_d = prev_workday(today, cfg)
    groups, page = {}, 1
    while page <= 50:
        params = {
            "_search": "false", "nd": str(int(time.time() * 1000)),
            "pageSize": 200, "pageNo": page, "sidx": "", "sord": "asc",
            "acceptStartDate": start_d.isoformat(),
            "acceptEndDate": today.isoformat(),
            "decideProjectMethodName": "16143",
            "decideProjectOrgName": "23",
            "auditStatus": "CHECK_UNREVIEWED",
            "pid": system.current_pid or "", "pname": system.current_real_name or "",
            "loginId": system.current_pid or "",
        }
        resp = system.session.get(url, params=params, headers=headers, timeout=20)
        rd = (resp.json() or {}).get("resultData") or {}
        for it in rd.get("voList", []) or []:
            sp = it.get("sampleProject") if isinstance(it.get("sampleProject"), dict) else {}
            no = str(sp.get("detectionNo") or it.get("detectionNo") or "")
            if no:
                groups.setdefault(no, []).append(it)
        if not rd.get("hasNext", False):
            break
        page += 1
    return groups


def _fetch_exceed_records(system, orgs):
    """查上周（结果审核日期 auditTime 周一~周日）在指定实验室的超标明细
    （statisticalAnalysis/pageCustomQueryStatistics，自定义查询「项目超标查询」，
    LIMS 方定制、须用查询属主账号会话——服务端已按超标过滤，返回行即超标行）。

    ⚠️ 2026-12-09 实测：query.orgName 传具体实验室名只会返回消费品数据（SQL 的
    org 过滤没接对值），传 **空串=全部实验室**（含食品接触材料/日化等）。
    故固定 orgName=""，客户端按 decideProjectOrgName ∈ orgs + auditTime ∈ 上周 过滤。
    返回 (exceed_rows, disagreements, skipped)：
      exceed_rows   超标行（归一化：顶层 checkInTime/standardVal/reportVal/meteringUnit
                    + nested sampleProject，下游不用改）
      disagreements [(row, reason)] 数值交叉核对对不上的行（仅干跑打印）
      skipped       auditTime 解析失败且被跳过的行数"""
    base = system.base_url
    url = f"{base}/detectionManager/manager/statisticalAnalysis/pageCustomQueryStatistics"
    headers = {"Referer": f"{base}/web/customQuery.html?menuId=621"}  # 自定义查询页
    today = datetime.date.today()
    lw_monday = today - datetime.timedelta(days=today.weekday() + 7)  # 上周一
    lw_sunday = lw_monday + datetime.timedelta(days=6)                # 上周日
    query = {
        "acceptStartTime": "", "acceptEndTime": "",
        "checkInStartTime": "", "checkInEndTime": "",
        "auditStartTime": lw_monday.isoformat(), "auditEndTime": lw_sunday.isoformat(),
        "orgName": "",
    }
    exceed, disagreements, skipped = [], [], 0
    seen = set()
    page = 1
    while page <= 50:
        params = {
            "_search": "false", "nd": str(int(time.time() * 1000)),
            "pageSize": 200, "pageNo": page, "sidx": "", "sord": "asc",
            "query": json.dumps(query, ensure_ascii=False),
            "name": "自定义查询", "deputyName": "项目超标查询",
            "pid": system.current_pid or "", "pname": system.current_real_name or "",
            "loginId": system.current_pid or "",
        }
        resp = system.session.get(url, params=params, headers=headers, timeout=60)
        rd = (resp.json() or {}).get("resultData") or {}
        for r in rd.get("voList", []) or []:
            org = str(r.get("decideProjectOrgName") or "")
            if org not in orgs:
                continue
            d = _to_date(r.get("auditTime"))
            if d is None or not (lw_monday <= d <= lw_sunday):
                if d is None:
                    skipped += 1
                continue
            key = (str(r.get("no")), org)  # 同一编号（单号+小号）多个超标项目只保留一条
            if key in seen:
                continue
            seen.add(key)
            row = {
                "checkInTime": r.get("checkInTime"),
                "standardVal": r.get("standardVal"),
                "reportVal": r.get("reportVal"),
                "meteringUnit": r.get("meteringUnitName"),
                "sampleProject": {
                    "detectionNo": r.get("no"),
                    "sampleName": r.get("name"),
                    "detectionProjectName": r.get("projectName"),
                    "decideProjectOrgName": org,
                    "sampleSmallNo": "",
                    "standardNo": r.get("standardNo"),
                },
            }
            exceed.append(row)
            if not _is_exceed(_parse_limit(r.get("standardVal")),
                              _parse_report_val(r.get("reportVal"))):
                disagreements.append(
                    (row, f"服务端判超标但数值核对不出（{r.get('reportVal')} vs {r.get('standardVal')}）"))
        if page == 50 and rd.get("hasNext"):
            print(f"{_DINGTALK_LOG} 超标周报：翻页达上限50页仍未取完，结果可能不完整")
        if not rd.get("hasNext", False):
            break
        page += 1
    exceed.sort(key=lambda x: (str(x.get("sampleProject", {}).get("decideProjectOrgName") or ""),
                               str(x.get("checkInTime") or "")))
    return exceed, disagreements, skipped


def _build_exceed_md(rows, period, total=None, batch_tag=None):
    """超标周报 markdown：按实验室分组，每条超标记录一行「序号. 单号」。
    period 为审核日期范围串；total/batch_tag 用于分批发送时标注总条数与批次。"""
    groups = {}
    for it in rows:
        sp = it.get("sampleProject") if isinstance(it.get("sampleProject"), dict) else {}
        groups.setdefault(str(sp.get("decideProjectOrgName") or "未知实验室"), []).append((sp, it))
    n = len(rows)
    title = f"🧪 检测结果超标周报（{period}，{total or n}条）"
    head = f"**{period}**（审核日期）\n\n检测结果超标 **{total or n}** 条"
    if batch_tag:
        head += f"（{batch_tag}，本批 {n} 条）"
    lines = [head + "：", ""]
    for org in sorted(groups):
        lines.append(f"**【{org}】{len(groups[org])} 条**")
        for i, (sp, _it) in enumerate(sorted(groups[org],
                                             key=lambda x: str(x[1].get("checkInTime") or "")), 1):
            lines.append(f"{i}. {sp.get('detectionNo') or ''}")
        lines.append("")
    return title, "\n".join(lines)


def probe_exceed():
    """只读探测 pageAuditAll：字段键集合、org/reportStatusColor 分布、checkInTime/
    standardVal/reportVal 形态、日期参数语义（受理 vs 登记）、auditStatus 取值效果。
    不发钉钉、不写状态。"""
    from collections import Counter
    cfg = _load_cfg()
    system = _acquire_system(cfg)
    if not system:
        print(f"{_DINGTALK_LOG} 无可用 LIMS 会话，探测中止")
        return
    base = system.base_url
    url = f"{base}/detectionManager/manager/resultCheckIn/pageAuditAll"
    headers = {"Referer": f"{base}/web/detectionResultAuditListMgt.html?menuId=43"}
    today = datetime.date.today()
    this_first = today.replace(day=1)
    lm_first = (this_first - datetime.timedelta(days=1)).replace(day=1)

    def _query(accept_start, accept_end, extra=None, pages=2):
        rows, rd, page = [], {}, 1
        while page <= pages:
            params = {
                "_search": "false", "nd": str(int(time.time() * 1000)),
                "pageSize": 200, "pageNo": page, "sidx": "", "sord": "asc",
                "acceptStartDate": accept_start.isoformat(),
                "acceptEndDate": accept_end.isoformat(),
                "pid": system.current_pid or "", "pname": system.current_real_name or "",
                "loginId": system.current_pid or "",
            }
            params.update(extra or {})
            t0 = time.time()
            resp = system.session.get(url, params=params, headers=headers, timeout=90)
            rd = (resp.json() or {}).get("resultData") or {}
            print(f"  [query] accept {accept_start}~{accept_end} extra={extra or '-'} "
                  f"pageNo={page} 耗时={time.time() - t0:.1f}s totalCount={rd.get('totalCount')}")
            rows.extend(rd.get("voList", []) or [])
            if not rd.get("hasNext", False):
                break
            page += 1
        return rows, rd

    def _sp(it):
        return it.get("sampleProject") if isinstance(it.get("sampleProject"), dict) else {}

    def _date_span(rr, get_val):
        ds = sorted({d.isoformat() for d in (_to_date(get_val(it)) for it in rr) if d})
        return f"{ds[0]} ~ {ds[-1]}" if ds else "(无)"

    wide_start = (lm_first - datetime.timedelta(days=31)).replace(day=1)
    rows, rd = _query(wide_start, today)
    print(f"\n===== 探测1 宽窗口 accept {wide_start}~{today} 前2页 =====")
    print(f"totalCount={rd.get('totalCount')} 本批行数={len(rows)}")
    if rows:
        print(f"顶层键({len(rows[0])}): {','.join(sorted(rows[0].keys()))}")
        sp0 = _sp(rows[0])
        print(f"sampleProject键({len(sp0)}): {','.join(sorted(sp0.keys()))}")
    print(f"decideProjectOrgName 分布: {dict(Counter(str(_sp(it).get('decideProjectOrgName') or '?') for it in rows))}")
    print(f"reportStatusColor 分布: {dict(Counter(str(_sp(it).get('reportStatusColor') or '?') for it in rows))}")
    print("行样本(前10，仅关键字段):")
    for it in rows[:10]:
        sp = _sp(it)
        print(f"  checkInTime={it.get('checkInTime')!r} standardVal={it.get('standardVal')!r} "
              f"reportVal={it.get('reportVal')!r} unit={it.get('meteringUnit')!r} "
              f"RED={sp.get('reportStatusColor')!r} statusColor={sp.get('statusColor')!r} "
              f"org={sp.get('decideProjectOrgName')!r} orgId={sp.get('decideProjectOrgId')!r} "
              f"no={sp.get('detectionNo')!r} acceptTime={sp.get('acceptTime')!r}")
    print(f"standardVal 样本(40): {[str(it.get('standardVal')) for it in rows[:40]]}")
    print(f"reportVal 样本(40): {[str(it.get('reportVal')) for it in rows[:40]]}")

    narrow_start = today - datetime.timedelta(days=7)
    rows2, _ = _query(narrow_start, today)
    print(f"\n===== 探测2 窄窗口 accept {narrow_start}~{today}（{len(rows2)}行）日期参数语义 =====")
    print(f"  checkInTime 范围: {_date_span(rows2, lambda it: it.get('checkInTime'))}")
    print(f"  acceptTime 范围:  {_date_span(rows2, lambda it: _sp(it).get('acceptTime'))}")
    print("  → 若 acceptTime 范围≈窄窗口而 checkInTime 更宽，则日期参数=受理日期（生产已按宽窗口+客户端过滤）")

    print("\n===== 探测3 auditStatus 参数对比（近7天窗口 totalCount） =====")
    for label, extra in (("不传", None),
                         ("CHECK_UNREVIEWED", {"auditStatus": "CHECK_UNREVIEWED"}),
                         ("AUDIT_SUCCESS", {"auditStatus": "AUDIT_SUCCESS"})):
        _, rd3 = _query(narrow_start, today, extra=extra, pages=1)
        print(f"  auditStatus={label}: totalCount={rd3.get('totalCount')}")


def _type_label(order):
    pfx = str(order or "").split("-")[0].upper()
    return {"B": "储备液", "C": "应用液", "D": "工作液"}.get(pfx, "标液")


def _collect_expiring(system, cfg):
    """返回即将过期、需通知的记录列表（不按配制人筛选）。
    按 notify_groups 的配制人名单分组路由由 run_once 完成。"""
    today = datetime.date.today()
    nw = next_workday(today, cfg)
    min_days = int(cfg.get("min_total_validity_days", 3))

    seen, matches = set(), []
    for sol_type in ("SOLUTION_TYPE_E", "SOLUTION_TYPE_D"):  # E=B+C, D=工作液
        for it in _fetch_all(system, sol_type):
            lid = it.get("id")
            if lid and lid in seen:
                continue
            if lid:
                seen.add(lid)

            vstr = str(it.get("validityDate") or "").strip()[:10]
            cstr = str(it.get("configureDate") or "").strip()[:10]
            if not vstr or not cstr:
                continue
            try:
                vdate = datetime.datetime.strptime(vstr, "%Y-%m-%d").date()
                cdate = datetime.datetime.strptime(cstr, "%Y-%m-%d").date()
            except Exception:
                continue

            # 即将过期：今天 < 有效期 <= 下一个工作日（严格大于今天避免重复推送；
            # 周五时 next_workday=下周一，自然覆盖本周末到期项）
            if not (today < vdate <= nw):
                continue
            # 整瓶有效期 > 阈值 天才通知（短效液不刷屏）
            if (vdate - cdate).days <= min_days:
                continue
            # 已废弃的跳过
            if it.get("disposeUserName"):
                continue
            matches.append(it)

    # 按到期日升序
    matches.sort(key=lambda x: str(x.get("validityDate") or ""))
    return matches


def _person_of(it):
    return str(it.get("configuratorName") or it.get("creatorName") or "").strip()


def _route_by_group(items, cfg):
    """按 notify_groups 把记录按配制人路由到不同群：返回 [(group, [items]), ...]，
    仅保留有命中的组，顺序同 notify_groups。不在任何组名单内的记录被丢弃。
    无 notify_groups 时回退单组（顶层 webhook + 顶层 configurators），兼容旧配置。"""
    groups = cfg.get("notify_groups") or []
    if not groups:
        top = {
            "webhook": cfg.get("webhook"),
            "secret": cfg.get("secret"),
            "configurators": cfg.get("configurators") or [],
        }
        names = set(top["configurators"])
        routed = [it for it in items if _person_of(it) in names]
        return [(top, routed)] if routed else []
    out = []
    for g in groups:
        names = set(g.get("configurators") or [])
        routed = [it for it in items if _person_of(it) in names]
        if routed:
            out.append((g, routed))
    return out


def _collect_excel_expiring(path, today, min_days, max_days):
    """读指定 Excel 路径，返回「今天+min_days ≤ 有效期 ≤ 今天+max_days」的条目（按有效期升序）。
    每条 {group, labNo, name, cas, expiry(datetime.date)}。读/解析异常上抛由调用方处理。"""
    rows = _get_lh().read_excel_expiry_rows(path)
    lo = today + datetime.timedelta(days=min_days)
    hi = today + datetime.timedelta(days=max_days)
    out = []
    for r in rows:
        # 使用情况为「用完」的不通知
        if "用完" in (r.get("usage") or ""):
            continue
        exp = _parse_expiry_date(r.get("expiry_raw"))
        if exp is None or not (lo <= exp <= hi):
            continue
        out.append({
            "group": r.get("group") or "",
            "labNo": r.get("labNo") or "",
            "name": r.get("name") or "",
            "cas": r.get("cas") or "",
            "expiry": exp,
        })
    out.sort(key=lambda x: x["expiry"])
    return out


# ==================== 钉钉发送（加签） ====================
def _sign_url(webhook, secret):
    ts = str(round(time.time() * 1000))
    string_to_sign = f"{ts}\n{secret}"
    hmac_code = hmac.new(secret.encode("utf-8"), string_to_sign.encode("utf-8"),
                         digestmod=hashlib.sha256).digest()
    sign = quote_plus(base64.b64encode(hmac_code))
    return f"{webhook}&timestamp={ts}&sign={sign}"


def send_markdown(title, md_text, cfg=None, webhook=None, secret=None):
    """加签后发送 markdown；返回 (ok, resp_json)。
    webhook/secret 未传则取 cfg.webhook/cfg.secret（LIMS 标液提醒群）。
    Excel 月度提醒走另一个群时由调用方传入 excel_webhook/excel_secret。"""
    cfg = cfg if cfg is not None else _load_cfg()
    webhook = webhook or cfg.get("webhook")
    secret = secret or cfg.get("secret")
    if not webhook or not secret:
        print(f"{_DINGTALK_LOG} 缺少 webhook/secret 配置")
        return False, {"errcode": -1, "errmsg": "missing webhook/secret"}
    url = _sign_url(webhook, secret)
    payload = {"msgtype": "markdown", "markdown": {"title": title, "text": md_text}}
    resp = requests.post(url, json=payload, timeout=10)
    try:
        data = resp.json()
    except Exception:
        data = {"errcode": resp.status_code, "errmsg": resp.text[:200]}
    return data.get("errcode") == 0, data


def _build_message(items, cfg):
    # 排序：第一关键字=配制人（按 configurators 名单顺序，名单外排最后），
    #       第二关键字=标液类型（工作液 D → 应用液 C → 储备液 B），
    #       末位再按到期日升序，保证组内稳定。
    configurators = cfg.get("configurators") or []
    person_order = {name: i for i, name in enumerate(configurators)}
    type_order = {"D": 0, "C": 1, "B": 2}
    _pidx_fallback = len(person_order)

    def _sort_key(it):
        order = str(it.get("configureOrder") or "")
        pfx = order.split("-")[0].upper()
        person = str(it.get("configuratorName") or it.get("creatorName") or "").strip()
        return (person_order.get(person, _pidx_fallback), person,
                type_order.get(pfx, 99), str(it.get("validityDate") or ""))

    items = sorted(items, key=_sort_key)

    # 日期范围取自实际到期日（最早~最晚），单日则只显示一个日期
    vdates = sorted(str(it.get("validityDate") or "")[:10] for it in items)
    md = [d[5:] for d in vdates if len(d) >= 10]  # -> "MM-DD"
    if not md:
        rng = "?"
    elif md[0] == md[-1]:
        rng = md[0]
    else:
        rng = f"{md[0]} ~ {md[-1]}"
    n = len(items)
    title = f"⏰ LIMS标准溶液即将过期提醒（{n}瓶）"
    lines = [
        f"以下 **{n}** 瓶标液将于 **{rng}** 到期，请尽快处理：",
        "",
    ]
    for i, it in enumerate(items, 1):
        name = it.get("solutionName") or "(未命名)"
        order = str(it.get("configureOrder") or "")
        code = str(it.get("solutionCode") or "")
        person = str(it.get("configuratorName") or it.get("creatorName") or "").strip() or "-"
        vd = str(it.get("validityDate") or "")[:10]      # "YYYY-MM-DD"
        vd_md = vd[5:] if len(vd) >= 10 else ""           # -> "MM-DD"
        lines.append(f"{i}. {_type_label(order)}·**{name}**（{order} · {code}）｜ {person} ｜ {vd_md}")
        lines.append("")
    return title, "\n".join(lines)


def _build_excel_message(rows, min_days, max_days):
    """标准品 Excel 即将过期月度提醒的 markdown。rows 来自 _collect_excel_expiring。"""
    dates = sorted(r["expiry"] for r in rows)
    rng = dates[0].isoformat() if dates[0] == dates[-1] else f"{dates[0].isoformat()} ~ {dates[-1].isoformat()}"
    n = len(rows)
    title = f"📅 标准品即将过期月度提醒（{n}个）"
    lines = [
        f"以下 **{n}** 个标准品将于 **{min_days}~{max_days}天内**（{rng}）到期，请及时确认：",
        "",
    ]
    for i, r in enumerate(rows, 1):
        group = r["group"] or "未分组"
        lab = r["labNo"] or "-"
        name = r["name"] or "(未命名)"
        cas = r["cas"] or "-"
        lines.append(f"{i}. 【{group}】{lab} · **{name}** ｜ CAS号: {cas} ｜ 有效期: {r['expiry'].isoformat()}")
        lines.append("")
    return title, "\n".join(lines)


# ==================== 主流程 ====================
def _eod_warning(cutoff_h, cfg):
    """到截止点仍当天未成功发送 → 发一次最终警告（每天最多1条）。"""
    global _last_eod_alert_date
    today = datetime.date.today()
    if _last_eod_alert_date == today or not cfg.get("alert_on_session_failure", True):
        return
    send_markdown(
        "标液提醒-今日查询失败",
        f"⚠️ **今日标液查询失败，请人工核查**\n\n"
        f"已自动重试至 {cutoff_h}:00 截止，仍未成功推送今日即将过期提醒。",
        cfg,
    )
    _last_eod_alert_date = today
    _save_state()


def run_once():
    """执行一次完整的：取会话→采集→按配制人分组发送到各自钉钉群。
    采集成功（或确认无到期项）→ 标记当天完成（持久化）；
    采集环节失败 → 不标记，由调度器按 retry_interval_minutes 重试。"""
    global _last_run_date
    cfg = _load_cfg()
    if not (cfg.get("notify_groups") or cfg.get("webhook")):
        print(f"{_DINGTALK_LOG} dingtalk 配置缺失，跳过")
        return
    today = datetime.date.today()

    # 取会话 + 采集：任一异常都视为失败（告警一次 + 不标记完成 → 等待重试）
    try:
        system = _acquire_system(cfg)
        if system is None:
            raise RuntimeError("无可用 LIMS 登录会话（内存/磁盘/OCR 均失败）")
        all_items = _collect_expiring(system, cfg)
    except Exception as e:
        print(f"{_DINGTALK_LOG} 执行失败: {e}")
        return

    if not all_items:
        print(f"{_DINGTALK_LOG} 今日无即将过期标液，不发送")
        _last_run_date = today
        _save_state()
        return

    # 按配制人分组，每组发到各自群
    groups = _route_by_group(all_items, cfg)
    if not groups:
        print(f"{_DINGTALK_LOG} 采集到 {len(all_items)} 条，但无配制人落在任一通知组名单内，不发送")
        _last_run_date = today
        _save_state()
        return

    for g, items in groups:
        # _build_message 用 configurators 决定组内排序，故把本组名单注入子 cfg
        sub_cfg = dict(cfg)
        sub_cfg["configurators"] = g.get("configurators") or []
        title, md = _build_message(items, sub_cfg)
        ok, data = send_markdown(title, md, cfg,
                                 webhook=g.get("webhook"), secret=g.get("secret"))
        names = ",".join(g.get("configurators") or [])
        print(f"{_DINGTALK_LOG} 组[{names}] 发送 {len(items)} 条，{'成功' if ok else '失败'}: {data}")

    # 采集成功即标记当天完成：避免重试导致已成功群组重复发送刷屏；
    # 单组发送失败当天接受丢失（见日志），不再重试。
    _last_run_date = today
    _save_state()


def run_excel_notify(min_days=None, max_days=None):
    """执行一次 Excel 月度提醒：遍历 departments，每个启用且配置了 excelPath 的部门
    读其 Excel→筛「今天+min_days~今天+max_days」到期→发到该部门提醒群。
    循环结束即标记当天完成（持久化）：单个部门失败不触发整体重试，避免已发部门重复发。"""
    global _last_excel_notify_date
    cfg = _load_cfg()
    ee = cfg.get("excel_expiry") or {}
    if min_days is None:
        min_days = int(ee.get("min_days", 30))
    if max_days is None:
        max_days = int(ee.get("max_days", 60))
    today = datetime.date.today()

    depts = _departments()
    if not depts:
        print(f"{_DINGTALK_LOG} departments 未配置，跳过 Excel 月度提醒")
        _last_excel_notify_date = today
        _save_state()
        return

    for name, d in depts.items():
        rem = d.get("excelRemind") or {}
        if not rem.get("enabled", True):
            continue
        path = (d.get("excelPath") or "").strip()
        if not path:
            continue
        mn = int(rem.get("min_days", min_days))
        mx = int(rem.get("max_days", max_days))
        if d.get("excelRemind"):
            # 部门显式配置了提醒 → 只发部门自己的群；webhook 没配就跳过，不回退全局群（FCM 曾因此发进消费品群）
            webhook = rem.get("webhook")
            secret = rem.get("secret") or cfg.get("excel_secret") or cfg.get("secret")
        else:
            webhook = cfg.get("excel_webhook") or cfg.get("webhook")
            secret = cfg.get("excel_secret") or cfg.get("secret")
        if not webhook or not secret:
            print(f"{_DINGTALK_LOG} Excel 提醒[{name}] 缺少 webhook/secret，跳过")
            continue
        try:
            rows = _collect_excel_expiring(path, today, mn, mx)
        except Exception as e:
            print(f"{_DINGTALK_LOG} Excel 提醒[{name}] 采集失败: {e}")
            continue
        if not rows:
            continue
        title, md = _build_excel_message(rows, mn, mx)
        ok, data = send_markdown(title, md, cfg, webhook=webhook, secret=secret)
        print(f"{_DINGTALK_LOG} Excel 提醒[{name}] 发送 {len(rows)} 条，{'成功' if ok else '失败'}: {data}")

    _last_excel_notify_date = today
    _save_state()


# ==================== 设备使用率 月度提醒 ====================
DEVICE_REMIND_TEXT = '【月度提醒】请于今日下班前完成"设备使用率"数据的提交，谢谢配合'


def _required_device_ids(cfg):
    return [str(x).strip() for x in ((cfg.get("device_usage") or {}).get("required_ids") or [])
            if str(x).strip()]


def run_device_remind():
    """26号后第1个工作日：发固定提交提醒到默认群；成功即标记当天完成。"""
    global _last_device_remind_date
    cfg = _load_cfg()
    if not cfg.get("webhook"):
        print(f"{_DINGTALK_LOG} dingtalk webhook 缺失，跳过设备使用率提醒")
        return
    ok, data = send_markdown("设备使用率-月度提交提醒", DEVICE_REMIND_TEXT, cfg)
    print(f"{_DINGTALK_LOG} 设备使用率提醒发送，{'成功' if ok else '失败'}: {data}")
    if ok:
        _last_device_remind_date = datetime.date.today()
        _save_state()


def run_device_check():
    """26号后第2个工作日：读 device_usage.csv，对照本期(上月27~本月26)找缺失编号并通知。
    全部已提交 → 标记完成不发；发送失败 → 不标记，窗口内自动重试。"""
    global _last_device_check_date
    cfg = _load_cfg()
    required = _required_device_ids(cfg)
    if not required:
        print(f"{_DINGTALK_LOG} device_usage.required_ids 未配置，跳过检查")
        return
    today = datetime.date.today()
    p_start, p_end = _device_period(today)
    import device_usage
    rows = device_usage._load_device_usage()
    present = {r.get("device_id") for r in rows
               if r.get("period_start") == p_start and r.get("period_end") == p_end}
    missing = [i for i in required if i not in present]
    if not missing:
        print(f"{_DINGTALK_LOG} 设备使用率本期({p_start}~{p_end})全部已提交，不发送")
        _last_device_check_date = today
        _save_state()
        return
    md = ("以下编号缺少本期使用率统计信息，请及时补充：\n\n"
          + "\n\n".join(f"- {i}" for i in missing))
    ok, data = send_markdown("设备使用率-本期缺失提醒", md, cfg)
    print(f"{_DINGTALK_LOG} 设备使用率缺失通知({len(missing)}个)发送，{'成功' if ok else '失败'}: {data}")
    if ok:
        _last_device_check_date = today
        _save_state()


def run_inventory_remind():
    """样品入库提醒：查近30天「轻工-释放项目统计」中受理超4小时未入库的样品并通知。
    无未入库项 → 标记本时段完成不发；发送失败 → 不标记，窗口内自动重试。"""
    global _last_inventory_run
    cfg = _load_cfg()
    iv = cfg.get("inventory_remind") or {}
    if not (iv.get("webhook") and iv.get("secret")):
        print(f"{_DINGTALK_LOG} inventory_remind webhook/secret 未配置，跳过入库提醒")
        return
    system = _acquire_system(cfg)
    if not system:
        print(f"{_DINGTALK_LOG} 无可用 LIMS 会话，跳过入库提醒（不标记，下轮重试）")
        return
    try:
        items = _fetch_pending_inventory(system)
    except Exception as e:
        print(f"{_DINGTALK_LOG} 入库提醒查询失败（不标记，下轮重试）: {e}")
        return
    now = datetime.datetime.now()
    slot = max((s for s in _INVENTORY_SLOTS if now.strftime("%H:%M") >= s), default=None)
    if not items:
        print(f"{_DINGTALK_LOG} 近30天无受理超4小时未入库样品，不发送")
        if slot:
            _last_inventory_run = f"{now.date()} {slot}"
            _save_state()
        return
    # 补查每条对应检测单的客服（acceptUserName）
    nos = sorted({str(it.get("detectionNo") or "")[:-3] for it in items} - {""})
    users = _fetch_accept_users(system, nos)
    lines = []
    for it in items:
        segs = [f"受理 {it.get('acceptTime') or ''}",
                f"项目 {it.get('projectName') or ''}"]
        u = users.get(str(it.get("detectionNo") or "")[:-3])
        if u:
            segs.append(f"客服 {u}")
        lines.append(f"- {it.get('detectionNo') or ''} {it.get('sampleName') or ''}"
                     f"（{'，'.join(segs)}）")
    md = (f"### 释放样品入库提醒\n以下 {len(items)} 个样品受理已超过4小时仍未入库，请及时入库：\n\n"
          + "\n\n".join(lines))
    ok, data = send_markdown("释放样品入库提醒", md, cfg,
                             webhook=iv.get("webhook"), secret=iv.get("secret"))
    print(f"{_DINGTALK_LOG} 入库提醒({len(items)}个)发送，{'成功' if ok else '失败'}: {data}")
    if ok and slot:
        _last_inventory_run = f"{now.date()} {slot}"
        _save_state()


def run_photo_remind():
    """制样照片未上传提醒：查近30天勾选制样、受理满2个工作日且全部样品无照片的单子并通知。
    单号提醒过一次即写入状态永不重提；查到照片的单号记入缓存免重复查；
    分批（每批50单）发送，每批成功才标记该批，失败不标记窗口内重试。"""
    global _last_photo_run, _photo_reminded_nos, _photo_ok_nos
    cfg = _load_cfg()
    ph = cfg.get("make_sample_photo_remind") or {}
    if not (ph.get("webhook") and ph.get("secret")):
        print(f"{_DINGTALK_LOG} make_sample_photo_remind webhook/secret 未配置，跳过制样照片提醒")
        return
    system = _acquire_system(cfg)
    if not system:
        print(f"{_DINGTALK_LOG} 无可用 LIMS 会话，跳过制样照片提醒（不标记，下轮重试）")
        return
    try:
        groups = _fetch_make_samples(system, cfg)
    except Exception as e:
        print(f"{_DINGTALK_LOG} 制样照片提醒查询失败（不标记，下轮重试）: {e}")
        return
    now = datetime.datetime.now()
    slot = max((s for s in _PHOTO_SLOTS if now.strftime("%H:%M") >= s), default=None)
    today_s = now.date().isoformat()
    # 已提醒过/已确认无需提醒的单号直接跳过；报告已OK的单号不再查照片；
    # 其余按 ListToNo 整单样品逐个查照片，任一样品有照片即整单跳过
    pending, seen = [], 0
    for no in sorted(groups):
        if no in _photo_reminded_nos or no in _photo_ok_nos:
            continue
        seen += 1
        samples = groups[no]
        if _report_ok(system, no):
            _photo_ok_nos[no] = today_s  # 报告已OK，永久跳过（报告状态只进不退）
        elif any(_has_photo(system, sid)
                 for sid in _order_sample_ids(system, no, samples)):
            _photo_ok_nos[no] = today_s
        else:
            pending.append((no, samples))
        if seen % 500 == 0:
            print(f"{_DINGTALK_LOG} 制样照片检查进度 {seen} 单...")
    _save_state()  # photo_ok 是事实缓存，不依赖发送结果，先落盘
    if not pending:
        print(f"{_DINGTALK_LOG} 近30天无制样后照片未上传的单子，不发送")
        if slot:
            _last_photo_run = f"{now.date()} {slot}"
            _save_state()
        return
    for i in range(0, len(pending), 50):
        chunk = pending[i:i + 50]
        rows = [f"| {no} | {str(samples[0].get('acceptTime') or '')[:13]} |"
                for no, samples in chunk]
        tail = f"（第{i // 50 + 1}批，共{len(pending)}单）" if len(pending) > 50 else ""
        md = ("### 制样照片未上传提醒\n"
              f"以下单子已勾选制样但样品照片未上传，请及时上传{tail}：\n\n"
              "| 报验编号 | 受理时间 |\n|---|---|\n" + "\n".join(rows))
        ok, data = send_markdown("制样照片未上传提醒", md, cfg,
                                 webhook=ph.get("webhook"), secret=ph.get("secret"))
        print(f"{_DINGTALK_LOG} 制样照片提醒({len(chunk)}单)发送，{'成功' if ok else '失败'}: {data}")
        if not ok:
            return  # 未标记，窗口内自动重试剩余单
        _photo_reminded_nos.update({no: today_s for no, _ in chunk})
        cutoff = (now.date() - datetime.timedelta(days=45)).isoformat()
        _photo_reminded_nos = {k: v for k, v in _photo_reminded_nos.items() if v >= cutoff}
        _photo_ok_nos = {k: v for k, v in _photo_ok_nos.items() if v >= cutoff}
        if slot:
            _last_photo_run = f"{now.date()} {slot}"
        _save_state()


def run_order_remind():
    """16143项目下单提醒：查上一工作日~今天受理、结果未审核的检测单并通知。
    单号提醒过一次即写入状态永不重提；空结果不发；发送失败不标记窗口内重试。"""
    global _last_order_run, _order_reminded_nos
    cfg = _load_cfg()
    orn = cfg.get("order_remind") or {}
    if not (orn.get("webhook") and orn.get("secret")):
        print(f"{_DINGTALK_LOG} order_remind webhook/secret 未配置，跳过16143下单提醒")
        return
    system = _acquire_system(cfg)
    if not system:
        print(f"{_DINGTALK_LOG} 无可用 LIMS 会话，跳过16143下单提醒（不标记，下轮重试）")
        return
    try:
        groups = _fetch_order_audits(system, cfg)
    except Exception as e:
        print(f"{_DINGTALK_LOG} 16143下单提醒查询失败（不标记，下轮重试）: {e}")
        return
    now = datetime.datetime.now()
    slot = max((s for s in _ORDER_SLOTS if now.strftime("%H:%M") >= s), default=None)
    today_s = now.date().isoformat()
    pending = {no: rows for no, rows in groups.items() if no not in _order_reminded_nos}
    if not pending:
        print(f"{_DINGTALK_LOG} 窗口内无新增16143未审核单子，不发送")
        if slot:
            _last_order_run = f"{now.date()} {slot}"
            _save_state()
        return
    lines = []
    for no in sorted(pending):
        items = pending[no]
        sps = [it.get("sampleProject") if isinstance(it.get("sampleProject"), dict) else {}
               for it in items]
        smalls = sorted({str(sp.get("sampleSmallNo") or "").strip() for sp in sps} - {""})
        sp0 = sps[0] if sps else {}
        segs = [f"受理 {_date_md(sp0.get('acceptTime'))}",
                f"完成 {_date_md(sp0.get('requireTime'))}"]
        if len(smalls) != 1:
            segs.insert(0, f"小号 {'、'.join(smalls) or '-'}")
        lines.append(f"- {no + (smalls[0] if len(smalls) == 1 else '')} "
                     f"{sp0.get('sampleName') or ''}（{'，'.join(segs)}）")
    md = (f"新增 **{len(pending)}** 单**16143**，请及时跟进：\n\n"
          + "\n\n".join(lines))
    ok, data = send_markdown("16143项目下单情况提醒", md, cfg,
                             webhook=orn.get("webhook"), secret=orn.get("secret"))
    print(f"{_DINGTALK_LOG} 16143下单提醒({len(pending)}单)发送，{'成功' if ok else '失败'}: {data}")
    if not ok:
        return  # 未标记，窗口内自动重试
    _order_reminded_nos.update({no: today_s for no in pending})
    cutoff = (now.date() - datetime.timedelta(days=45)).isoformat()
    _order_reminded_nos = {k: v for k, v in _order_reminded_nos.items() if v >= cutoff}
    if slot:
        _last_order_run = f"{now.date()} {slot}"
    _save_state()


def run_exceed_remind(dry_run=False):
    """超标周报：查上周（结果审核日期周一~周日）、指定实验室的超标记录
    （自定义查询「项目超标查询」，服务端已过滤）并发周报。
    无超标静默标记完成；发送失败不标记，窗口内自动重试。
    dry_run=True 只打印消息与数值交叉核对分歧，不发送不写状态。"""
    global _last_exceed_notify_date
    cfg = _load_cfg()
    ex = cfg.get("lims_exceed_remind") or {}
    if not dry_run and not (ex.get("webhook") and ex.get("secret")):
        print(f"{_DINGTALK_LOG} lims_exceed_remind webhook/secret 未配置，跳过超标周报")
        return
    orgs = set(ex.get("orgs") or _EXCEED_ORGS_DEFAULT)
    today = datetime.date.today()
    lw_monday = today - datetime.timedelta(days=today.weekday() + 7)
    lw_sunday = lw_monday + datetime.timedelta(days=6)
    period = f"{lw_monday.isoformat()}~{lw_sunday.isoformat()}"

    # 自定义查询「项目超标查询」挂在查询创建者账号名下（2026-12-09 实测：其他账号
    # 查不到该定义，服务端落回固定结果集、所有筛选参数被忽略），必须用 ocr_account
    # （=查询属主 cym）的会话查询。
    acc = cfg.get("ocr_account") or {}
    if not (acc.get("username") and acc.get("password")):
        print(f"{_DINGTALK_LOG} ocr_account 未配置，超标周报取不到查询属主会话，跳过（不标记，下轮重试）")
        return
    system = _acquire_system_for(cfg, acc["username"], acc["password"])
    if not system:
        print(f"{_DINGTALK_LOG} 无法取得 {acc['username']} 的 LIMS 会话，跳过超标周报（不标记，下轮重试）")
        return
    try:
        exceed, disagreements, skipped = _fetch_exceed_records(system, orgs)
    except Exception as e:
        print(f"{_DINGTALK_LOG} 超标周报查询失败（不标记，下轮重试）: {e}")
        return
    if skipped:
        print(f"{_DINGTALK_LOG} 超标周报：{skipped} 行 auditTime 解析失败被跳过")
    for row, reason in disagreements:
        sp = row.get("sampleProject") if isinstance(row.get("sampleProject"), dict) else {}
        print(f"{_DINGTALK_LOG} 超标周报交叉核对分歧: {sp.get('detectionNo')} "
              f"{sp.get('detectionProjectName')} - {reason}")
    if not exceed:
        print(f"{_DINGTALK_LOG} 上周无超标数据，不发送")
        if not dry_run:
            _last_exceed_notify_date = today
            _save_state()
        return
    title, md = _build_exceed_md(exceed, period)
    if dry_run:
        print(f"===== 干跑：{title} =====")
        print(md)
        print(f"===== 干跑结束（未发送、未写状态；交叉核对分歧 {len(disagreements)} 条见上方日志）=====")
        return
    # 分批发送（每批50行，防超钉钉单条 markdown 上限）。
    # 全部批次成功才标记完成；任一批失败不标记，窗口内自动重试时将重发全部批次。
    total = len(exceed)
    batch_cnt = (total + 49) // 50
    for bi, batch in enumerate((exceed[i:i + 50] for i in range(0, total, 50)), 1):
        tag = f"第{bi}/{batch_cnt}批" if batch_cnt > 1 else None
        b_title, b_md = _build_exceed_md(batch, period, total=total, batch_tag=tag)
        ok, data = send_markdown(b_title, b_md, cfg,
                                 webhook=ex.get("webhook"), secret=ex.get("secret"))
        print(f"{_DINGTALK_LOG} 超标周报({len(batch)}条，{tag or '单批'})发送，{'成功' if ok else '失败'}: {data}")
        if not ok:
            return  # 未标记，窗口内自动重试
    _last_exceed_notify_date = today
    _save_state()


def _worker():
    global _last_attempt_dt, _last_excel_attempt_dt, _last_device_attempt_dt
    global _last_inventory_attempt_dt, _last_photo_attempt_dt, _last_order_attempt_dt
    global _last_exceed_attempt_dt
    print(f"{_DINGTALK_LOG} 调度线程已启动")
    while _flag:
        try:
            cfg = _load_cfg()
            now = datetime.datetime.now()
            today = now.date()
            # 活动窗口 [trigger_hour, retry_until_hour]：准点起、截止点止，之后当天不再尝试
            start_h = int(cfg.get("trigger_hour", 15))
            cutoff_h = int(cfg.get("retry_until_hour", 21))
            start = now.replace(hour=start_h, minute=0, second=0, microsecond=0)
            cutoff = now.replace(hour=cutoff_h, minute=0, second=0, microsecond=0)
            retry_min = int(cfg.get("retry_interval_minutes", 5))
            # 触发：工作日、在活动窗口内、当天未完成、距上次尝试≥重试间隔。
            # 既准点发，也能在错过/失败/重启后补发与重试，到截止点当天停止。
            due = (is_workday(today, cfg)
                   and start <= now <= cutoff
                   and _last_run_date != today
                   and (_last_attempt_dt is None
                        or (now - _last_attempt_dt).total_seconds() >= retry_min * 60))
            if due:
                _last_attempt_dt = now
                run_once()
            elif (is_workday(today, cfg) and now > cutoff
                  and _last_run_date != today):
                # 过了截止点仍当天未发送 → 发一次最终警告（每天1条）
                _eod_warning(cutoff_h, cfg)

            # ===== Excel 月度提醒（与 LIMS 提醒独立）：目标日(默认25号，休息日则前一工作日)
            # 的 [hour, cutoff_hour] 窗口内、当天未完成、距上次尝试≥重试间隔 → 触发。
            # 不复用 elif：两条支线可同日各自触发。
            ee = cfg.get("excel_expiry") or {}
            if ee.get("enabled", True):
                e_day = int(ee.get("day", 25))
                e_hour = int(ee.get("hour", 9))
                e_cutoff = int(ee.get("cutoff_hour", 11))
                e_min = int(ee.get("min_days", 30))
                e_max = int(ee.get("max_days", 60))
                target = _excel_target_date(today.year, today.month, e_day, cfg)
                e_start = now.replace(hour=e_hour, minute=0, second=0, microsecond=0)
                e_end = now.replace(hour=e_cutoff, minute=0, second=0, microsecond=0)
                e_due = (today == target
                         and e_start <= now <= e_end
                         and _last_excel_notify_date != today
                         and (_last_excel_attempt_dt is None
                              or (now - _last_excel_attempt_dt).total_seconds() >= retry_min * 60))
                if e_due:
                    _last_excel_attempt_dt = now
                    run_excel_notify(e_min, e_max)

            # ===== 设备使用率月度提醒（默认群，与 LIMS/Excel 支线独立）：
            #   26号后第1个工作日 [9,12) 发提交提醒；
            #   第2个工作日 [17,21) 读 device_usage.csv 查本期缺失并通知。
            du = cfg.get("device_usage") or {}
            if du.get("enabled", True):
                t1 = _nth_workday_after_26(today.year, today.month, 1, cfg)
                t2 = _nth_workday_after_26(today.year, today.month, 2, cfg)
                dev_retry_ok = (_last_device_attempt_dt is None
                                or (now - _last_device_attempt_dt).total_seconds() >= retry_min * 60)
                r_start = now.replace(hour=9, minute=0, second=0, microsecond=0)
                r_end = now.replace(hour=12, minute=0, second=0, microsecond=0)
                c_start = now.replace(hour=17, minute=0, second=0, microsecond=0)
                c_end = now.replace(hour=21, minute=0, second=0, microsecond=0)
                if (today == t1 and r_start <= now <= r_end
                        and _last_device_remind_date != today and dev_retry_ok):
                    _last_device_attempt_dt = now
                    run_device_remind()
                elif (today == t2 and c_start <= now <= c_end
                      and _last_device_check_date != today and dev_retry_ok):
                    _last_device_attempt_dt = now
                    run_device_check()

            # ===== 样品入库提醒（专用机器人，与上述支线独立）：
            #   工作日 9:00 / 15:00 各查一次近30天受理超4小时未入库样品并提醒。
            #   取"最新已到点时段"：错过 9:00 可补发，9:00 完成后 15:00 自然再触发。
            iv = cfg.get("inventory_remind") or {}
            if iv.get("enabled", True):
                slot = max((s for s in _INVENTORY_SLOTS
                            if now.strftime("%H:%M") >= s), default=None)
                iv_retry_ok = (_last_inventory_attempt_dt is None
                               or (now - _last_inventory_attempt_dt).total_seconds()
                               >= retry_min * 60)
                if (slot and is_workday(today, cfg)
                        and _last_inventory_run != f"{today} {slot}"
                        and iv_retry_ok):
                    _last_inventory_attempt_dt = now
                    run_inventory_remind()

            # ===== 制样照片未上传提醒（专用机器人，与上述支线独立）：
            #   工作日 10:00 / 14:00 各查一次近30天勾选制样、受理满2个工作日（含小时）
            #   且全部样品无照片的单子；单号提醒过一次即写入状态永不重提。
            #   取"最新已到点时段"：错过可补发，10:00 完成后 14:00 自然再触发。
            ph = cfg.get("make_sample_photo_remind") or {}
            if ph.get("enabled", True) and ph.get("webhook"):
                p_slot = max((s for s in _PHOTO_SLOTS
                              if now.strftime("%H:%M") >= s), default=None)
                ph_retry_ok = (_last_photo_attempt_dt is None
                               or (now - _last_photo_attempt_dt).total_seconds()
                               >= retry_min * 60)
                if (p_slot and is_workday(today, cfg)
                        and _last_photo_run != f"{today} {p_slot}"
                        and ph_retry_ok):
                    _last_photo_attempt_dt = now
                    run_photo_remind()

            # ===== 16143项目下单提醒（专用机器人，与上述支线独立）：
            #   工作日 16:00 查上一工作日~今天受理、结果未审核的检测单并提醒；
            #   单号提醒过一次即写入状态永不重提。错过 16:00 可补发。
            orn = cfg.get("order_remind") or {}
            if orn.get("enabled", True) and orn.get("webhook"):
                o_slot = max((s for s in _ORDER_SLOTS
                              if now.strftime("%H:%M") >= s), default=None)
                o_retry_ok = (_last_order_attempt_dt is None
                              or (now - _last_order_attempt_dt).total_seconds()
                              >= retry_min * 60)
                if (o_slot and is_workday(today, cfg)
                        and _last_order_run != f"{today} {o_slot}"
                        and o_retry_ok):
                    _last_order_attempt_dt = now
                    run_order_remind()

            # ===== 超标周报（专用机器人，与上述支线独立）：
            #   每周三 [9,11)（周三遇节假日顺延到下一个工作日）查上周结果审核日期
            #   （周一~周日）的超标记录并发周报。enabled 默认 False：格式确认后开启。
            ex = cfg.get("lims_exceed_remind") or {}
            if ex.get("enabled", False):
                ex_wed = today - datetime.timedelta(days=today.weekday() - 2)  # 本周三
                ex_target = ex_wed if is_workday(ex_wed, cfg) else next_workday(ex_wed, cfg)
                ex_retry_ok = (_last_exceed_attempt_dt is None
                               or (now - _last_exceed_attempt_dt).total_seconds()
                               >= retry_min * 60)
                ex_start = now.replace(hour=9, minute=0, second=0, microsecond=0)
                ex_end = now.replace(hour=11, minute=0, second=0, microsecond=0)
                if (today == ex_target and ex_start <= now <= ex_end
                        and _last_exceed_notify_date != today and ex_retry_ok):
                    _last_exceed_attempt_dt = now
                    run_exceed_remind()
        except Exception as e:
            print(f"{_DINGTALK_LOG} 调度异常: {e}")
        time.sleep(60)


def start():
    """启动后台调度线程（幂等）。应由 login_html.__main__ 在服务子进程调用。"""
    global _flag, _thread
    if _flag:
        return
    _load_state()  # 恢复"今天是否已发"，使重启后判重/补发正确
    _flag = True
    _thread = threading.Thread(target=_worker, daemon=True)
    _thread.start()


def _acquire_system_for(cfg, username, password):
    """取【指定账号】的可用会话：内存 → 磁盘该账号 session 文件 → OCR 登录；无则 None。

    与 _acquire_system 的区别：_acquire_system 用任意账号（复用谁是谁）；
    本函数必须是指定账号——超标周报用的自定义查询「项目超标查询」挂在查询创建者
    （ocr_account=cym）名下，其他账号查不到该定义，服务端会落回固定结果集
    （2026-12-09 实测：dr→133 行固定集，cym→28 行正确过滤）。"""
    lh = _get_lh()
    RemoteSystem = lh.RemoteSystem
    # 1) 内存中该账号的存活会话
    for sys_ in list(lh.user_systems.values()):
        if getattr(sys_, "current_user", None) == username:
            try:
                if sys_.verify_session():
                    return sys_
            except Exception:
                continue
    # 2) 磁盘该账号 session 文件
    sess_dir = getattr(lh, "SESSION_DIR", ".")
    sess_file = os.path.join(sess_dir, f"session_{username}.json")
    if os.path.exists(sess_file):
        sys_ = RemoteSystem("dt_" + username)
        sys_.current_user = username
        try:
            if sys_.load_session() and sys_.verify_session():
                print(f"{_DINGTALK_LOG} 复用磁盘会话: {username}")
                return sys_
        except Exception:
            pass
    # 3) OCR 登录
    if username and password:
        try:
            res = lims_auto_login.auto_login(username, password)
            if res:
                print(f"{_DINGTALK_LOG} OCR 登录成功（{res.current_real_name}）")
                return res
        except Exception as e:
            print(f"{_DINGTALK_LOG} OCR 登录异常: {e}")
    return None


# ==================== 手动 / 测试入口 ====================
if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="钉钉标液提醒：手动触发/测试")
    ap.add_argument("--run-now", action="store_true", help="立即执行一次采集+发送")
    ap.add_argument("--run-excel-now", action="store_true", help="立即执行一次 Excel 月度提醒采集+发送")
    ap.add_argument("--run-device-remind", action="store_true", help="立即发送一次设备使用率提交提醒")
    ap.add_argument("--run-device-check", action="store_true", help="立即查 device_usage.csv 本期缺失并通知")
    ap.add_argument("--run-inventory-now", action="store_true", help="立即执行一次样品入库提醒查询+发送")
    ap.add_argument("--run-photo-now", action="store_true", help="立即执行一次制样照片提醒查询+发送")
    ap.add_argument("--run-order-now", action="store_true", help="立即执行一次16143项目下单提醒查询+发送")
    ap.add_argument("--probe-exceed", action="store_true", help="只读探测 pageAuditAll 字段/分布/日期参数语义（不发钉钉不写状态）")
    ap.add_argument("--run-exceed-now", action="store_true", help="超标周报干跑：采集+打印消息与交叉核对分歧，不发送不写状态")
    ap.add_argument("--run-exceed-send", action="store_true", help="超标周报真实发送（webhook/secret 必填；成功后写判重键）")
    ap.add_argument("--selfcheck", action="store_true", help="超标数值交叉核对自检断言")
    ap.add_argument("--test-send", action="store_true", help="发送一条测试消息验证加签通道")
    ap.add_argument("--test-ocr", action="store_true", help="强制走 OCR 登录并验证查询（不发钉钉、不写状态）")
    ap.add_argument("--check-workday", action="store_true", help="打印今天/下一工作日/Excel月度提醒目标日")
    args = ap.parse_args()

    if args.selfcheck:
        _exceed_selftest()
    elif args.check_workday:
        cfg = _load_cfg()
        t = datetime.date.today()
        ee = cfg.get("excel_expiry") or {}
        e_day = int(ee.get("day", 25))
        print(f"今天 {t} is_workday={is_workday(t, cfg)} 下一工作日={next_workday(t, cfg)}")
        print(f"Excel月度提醒目标日(day={e_day})={_excel_target_date(t.year, t.month, e_day, cfg)}")
        print(f"设备使用率 26号后第1个工作日={_nth_workday_after_26(t.year, t.month, 1, cfg)} "
              f"第2个工作日={_nth_workday_after_26(t.year, t.month, 2, cfg)} "
              f"本期={_device_period(t)}")
        ex_mon = t - datetime.timedelta(days=t.weekday())
        ex_wed = ex_mon + datetime.timedelta(days=2)
        ex_target = ex_wed if is_workday(ex_wed, cfg) else next_workday(ex_wed, cfg)
        print(f"超标周报 本周触发日={ex_target}（窗口09:00-11:00）"
              f" 上周审核范围={ex_mon - datetime.timedelta(days=7)}~{ex_mon - datetime.timedelta(days=1)}")
    elif args.test_send:
        ok, data = send_markdown("测试-标液提醒通道", "✅ 钉钉标液提醒通道测试成功。")
        print(f"test-send -> ok={ok} data={data}")
    elif args.test_ocr:
        # 强制走 OCR 登录（跳过内存/磁盘会话），验证 ocr_account 能否登录并查询。
        # 不发钉钉、不写状态，纯诊断。
        cfg = _load_cfg()
        acc = cfg.get("ocr_account") or {}
        if not (acc.get("username") and acc.get("password")):
            print(f"{_DINGTALK_LOG} ocr_account 未配置 username/password，无法测试")
            sys.exit(1)
        t0 = time.time()
        try:
            system = lims_auto_login.auto_login(acc["username"], acc["password"])
        except Exception as e:
            print(f"{_DINGTALK_LOG} OCR 登录异常（检查 ddddocr 是否装好 / LIMS 是否可达）: {e}")
            sys.exit(1)
        print(f"{_DINGTALK_LOG} OCR 登录: {'成功' if system else '失败'}（耗时 {time.time()-t0:.1f}s）")
        if not system:
            print(f"{_DINGTALK_LOG} OCR 登录失败：检查 ddddocr 识别 / ocr_account 账号密码是否正确")
            sys.exit(1)
        try:
            items = _fetch_all(system, "SOLUTION_TYPE_D")
            print(f"{_DINGTALK_LOG} 查询验证: SOLUTION_TYPE_D 返回 {len(items)} 条")
            matches = _collect_expiring(system, cfg)
            print(f"{_DINGTALK_LOG} 即将过期且需通知(全部): {len(matches)} 条")
            for g, g_items in _route_by_group(matches, cfg):
                names = ",".join(g.get("configurators") or [])
                print(f"{_DINGTALK_LOG}   组[{names}] -> {len(g_items)} 条")
            print(f"{_DINGTALK_LOG} OK OCR 登录 + 查询 全链路正常")
        except Exception as e:
            print(f"{_DINGTALK_LOG} 登录成功但查询失败: {e}")
            sys.exit(1)
    elif args.run_now:
        run_once()
    elif args.run_excel_now:
        run_excel_notify()
    elif args.run_device_remind:
        run_device_remind()
    elif args.run_device_check:
        run_device_check()
    elif args.run_inventory_now:
        run_inventory_remind()
    elif args.run_photo_now:
        _load_state()  # 手动跑也要恢复已提醒/有照片缓存，否则全量重查重发
        run_photo_remind()
    elif args.run_order_now:
        _load_state()  # 手动跑也要恢复已提醒单号，否则重复发送
        run_order_remind()
    elif args.probe_exceed:
        probe_exceed()
    elif args.run_exceed_now:
        run_exceed_remind(dry_run=True)
    elif args.run_exceed_send:
        _load_state()  # 手动真发先恢复状态，避免 _save_state 抹掉其他支线的判重键
        run_exceed_remind(dry_run=False)
    else:
        ap.print_help()
