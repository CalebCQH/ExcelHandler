# -*- coding: utf-8 -*-
"""
考勤处理后端（Flask）
--------------------------------
接口：POST /process-all
表单字段（multipart/form-data）：
  - template: 打卡模板（可选，xlsx），可包含以下可选 sheet：
      * "班表"：列【岗位, 星期, 上班时间, 下班时间, 午休开始, 午休结束】（星期：1=周一,...,7=周日；时间格式 "HH:MM"）
      * "请假"：列【工号/姓名, 日期, 类型(事假/病假/产假等), 天数(可为0.5), 医院证明(是/否 可选)】
      * "补卡审批"：列【工号/姓名, 日期, 类型(上班卡/下班卡), 审批(是/否)】
  - liangyi: 量一打卡明细（xlsx）
  - ceniu: 策牛打卡明细（xlsx）
  - roster: 花名册（xlsx）
      需要至少包含：姓名, 工号(可选), 岗位, 入职日期(可选), 离职日期(可选)

输出：Excel（多sheet），包括：
  - 原始_量一 / 原始_策牛 / 规范_打卡 / 统计_迟到 / 统计_缺卡 / 全勤奖 / 说明 （+ 若提供模板，还会把 班表/请假/补卡审批 原样附带）
"""

from __future__ import annotations
import io
from datetime import datetime, date, time, timedelta
from typing import Dict, Optional, Tuple, List, Any

import pandas as pd
from flask import Flask, request, send_file, jsonify
from flask_cors import CORS

# ========== Flask ==========
app = Flask(__name__)
CORS(app)


# ========== 配置与常量 ==========

# 岗位大类
ROLES_500 = {"业务岗", "售后岗"}   # 全勤 500
ROLE_NEW_MEDIA = "新媒体运营岗"     # 作息同业务/售后；全勤奖未单列，按“其他岗位=50”
BASE_AWARD_OTHER = 50

# 中文星期
CN_WEEKDAY = {1:"周一",2:"周二",3:"周三",4:"周四",5:"周五",6:"周六",7:"周日"}

def to_time(s: Any) -> Optional[time]:
    if pd.isna(s):
        return None
    s = str(s).strip()
    for fmt in ("%H:%M", "%H:%M:%S"):
        try:
            return datetime.strptime(s, fmt).time()
        except Exception:
            continue
    # 容错：数字如 900/1300
    if s.isdigit():
        s = s.zfill(4)
        return time(int(s[:2]), int(s[2:]))
    raise ValueError(f"无法解析时间: {s}")

# 默认班次（来源：你的考勤规则）
DEFAULT_SHIFTS = pd.DataFrame([
    # 岗位, 星期(1-7), 上班, 下班, 午休开始, 午休结束
    # 业务/售后/新媒体：周一-周五 9:00-11:30, 13:00-18:00；周日 13:30-18:00
    *[
        ["业务岗", d, to_time("09:00"), to_time("18:00"), to_time("11:30"), to_time("13:00")]
        for d in [1,2,3,4,5]
    ],
    *[
        ["售后岗", d, to_time("09:00"), to_time("18:00"), to_time("11:30"), to_time("13:00")]
        for d in [1,2,3,4,5]
    ],
    *[
        ["新媒体运营岗", d, to_time("09:00"), to_time("18:00"), to_time("11:30"), to_time("13:00")]
        for d in [1,2,3,4,5]
    ],
    ["业务岗", 7, to_time("13:30"), to_time("18:00"), None, None],
    ["售后岗", 7, to_time("13:30"), to_time("18:00"), None, None],
    ["新媒体运营岗", 7, to_time("13:30"), to_time("18:00"), None, None],

    # 其他岗位：周一-周五 9:00-18:00（午休 11:30-13:00），无周日班
    *[
        ["其他", d, to_time("09:00"), to_time("18:00"), to_time("11:30"), to_time("13:00")]
        for d in [1,2,3,4,5]
    ],
], columns=["岗位", "星期", "上班时间", "下班时间", "午休开始", "午休结束"])


# 迟到档位（分钟区间，含边界） -> (阈值次数内扣, 超过阈值扣, 次数阈值)
LATE_RULES = [
    # ≤5 分钟：3次内豁免，>3次 扣50
    ((0, 5), 0, 50, 3),
    # 5-15 分钟：≤5次 扣100，>5次 扣200
    ((5.0001, 15), 100, 200, 5),
    # 15-60 分钟：≤5次 扣200，>5次 扣300（“情节严重”扣500无法程序化识别，保留开关）
    ((15.0001, 60), 200, 300, 5),
    # >60 分钟：≤5次 扣300，>5次 扣500
    ((60.0001, 9999), 300, 500, 5),
]
SEVERE_LATE_TO_500 = False  # 如需把“情节严重”统一按500，改 True

# 忘记打卡 配额
MISSING_ALLOW_QUOTA = 3  # 3 次（审批通过）内不扣全勤


# ========== 工具函数 ==========

def _weekday(dt: date) -> int:
    # Monday=1 ... Sunday=7
    return (dt.weekday() + 1)

def _month_start_end(d: date) -> Tuple[date, date]:
    first = date(d.year, d.month, 1)
    if d.month == 12:
        next_first = date(d.year + 1, 1, 1)
    else:
        next_first = date(d.year, d.month + 1, 1)
    last = next_first - timedelta(days=1)
    return first, last

def _last_scheduled_day_for_role(month: date, role: str, shifts: pd.DataFrame) -> date:
    first, last = _month_start_end(month)
    days = []
    for i in range((last - first).days + 1):
        cur = first + timedelta(days=i)
        w = _weekday(cur)
        rows = shifts[(shifts["岗位"].isin([role, "其他"])) & (shifts["星期"] == w)]
        if len(rows) > 0:
            days.append(cur)
    return max(days) if days else last

def _time_of(day: date, t: Optional[time]) -> Optional[datetime]:
    if t is None:
        return None
    return datetime.combine(day, t)

def _minutes_late(sched_start: Optional[datetime], actual_in: Optional[datetime]) -> float:
    if (sched_start is None) or (actual_in is None):
        return 0.0
    delta = (actual_in - sched_start).total_seconds() / 60.0
    return max(0.0, delta)

def _normalize_name_id(df: pd.DataFrame) -> pd.DataFrame:
    """规范姓名/工号列，兼容不同命名"""
    df = df.copy()
    id_col = None
    for c in ["工号", "员工号", "员工编号", "编号", "员工ID", "ID"]:
        if c in df.columns:
            id_col = c
            break
    name_col = None
    for c in ["姓名", "员工姓名", "名字", "名称", "人员"]:
        if c in df.columns:
            name_col = c
            break
    if id_col is None and name_col is None:
        for c in df.columns:
            if df[c].dtype == "object":
                name_col = c; break
        if name_col is None:
            name_col = df.columns[0]

    df.rename(columns={id_col: "工号", name_col: "姓名"}, inplace=True)
    if "工号" not in df.columns:
        df["工号"] = None
    return df[["工号", "姓名"] + [c for c in df.columns if c not in ("工号", "姓名")]]

def _role_bucket(role: str) -> str:
    if pd.isna(role):
        return "其他"
    r = str(role).strip()
    if r in ROLES_500 or r == ROLE_NEW_MEDIA:
        return r
    return "其他"


# ========== 打卡规范化 ==========

def normalize_punch_excel(df: pd.DataFrame, source_name: str) -> pd.DataFrame:
    """
    兼容不同结构的打卡表，统一到：工号/姓名/打卡时间（精确到秒）/来源
    常见结构：
      - 一列“打卡时间”，多行同一人同一天多条记录
      - 两列“上班卡/下班卡”
      - “日期/时间”分列
    """
    df = _normalize_name_id(df)

    dt_candidates = ["打卡时间", "时间", "DateTime", "打卡日期时间"]
    date_candidates = ["日期", "打卡日期", "Date"]
    time_candidates = ["打卡时间点", "Time", "时刻"]

    def _coalesce_series(names: List[str]) -> Optional[pd.Series]:
        for n in names:
            if n in df.columns:
                return df[n]
        return None

    dt_series = _coalesce_series(dt_candidates)
    if dt_series is not None:
        s = pd.to_datetime(dt_series, errors="coerce")
        out = df[["工号", "姓名"]].copy()
        out["打卡时间"] = s
    else:
        d = _coalesce_series(date_candidates)
        t = _coalesce_series(time_candidates)
        if d is not None and t is not None:
            d = pd.to_datetime(d, errors="coerce").dt.date
            tt = []
            for x in t:
                if pd.isna(x):
                    tt.append(None); continue
                try:
                    tt.append(pd.to_datetime(str(x)).time())
                except Exception:
                    try:
                        tt.append(to_time(str(x)))
                    except Exception:
                        tt.append(None)
            out = df[["工号", "姓名"]].copy()
            out["打卡时间"] = [datetime.combine(dd, tt[i]) if (pd.notna(dd) and tt[i]) else pd.NaT
                               for i, dd in enumerate(d)]
        else:
            in_series = None
            for c in ["上班卡", "上班时间", "签到时间"]:
                if c in df.columns: in_series = df[c]; break
            out_series = None
            for c in ["下班卡", "下班时间", "签退时间"]:
                if c in df.columns: out_series = df[c]; break

            if in_series is None and out_series is None:
                # 兜底：找任何含“时”或 time 的列
                cand = [c for c in df.columns if ("时" in c) or ("time" in c.lower())]
                if not cand:
                    raise ValueError(f"{source_name} 未找到可用的时间列")
                s2 = pd.to_datetime(df[cand[0]], errors="coerce")
                out = df[["工号", "姓名"]].copy()
                out["打卡时间"] = s2
            else:
                base = df[["工号", "姓名"]].copy()
                rows = []
                if in_series is not None:
                    si = pd.to_datetime(in_series, errors="coerce")
                    tmp = base.copy(); tmp["打卡时间"] = si
                    rows.append(tmp)
                if out_series is not None:
                    so = pd.to_datetime(out_series, errors="coerce")
                    tmp = base.copy(); tmp["打卡时间"] = so
                    rows.append(tmp)
                out = pd.concat(rows, ignore_index=True)

    out = out.dropna(subset=["打卡时间"])
    out["来源"] = source_name
    out = out[out["打卡时间"] >= pd.Timestamp("2000-01-01")]
    return out


def fold_daily_first_last(punch: pd.DataFrame) -> pd.DataFrame:
    """
    将多条打卡记录折叠为“日级”：最早为上班卡，最晚为下班卡
    输出列：工号, 姓名, 日期, 上班卡, 下班卡
    """
    if len(punch) == 0:
        return punch
    punch = punch.copy()
    punch["日期"] = punch["打卡时间"].dt.date
    agg = punch.groupby(["工号", "姓名", "日期"])["打卡时间"].agg(["min", "max"]).reset_index()
    agg.rename(columns={"min": "上班卡", "max": "下班卡"}, inplace=True)
    return agg


# ========== 班表/请假/审批（模板） ==========

def load_shifts_from_template(template_file) -> pd.DataFrame:
    """从模板的“班表”sheet 读取班次定义；否则返回默认 DEFAULT_SHIFTS"""
    if template_file is None:
        return DEFAULT_SHIFTS.copy()
    try:
        xls = pd.ExcelFile(template_file)
        if "班表" not in xls.sheet_names:
            return DEFAULT_SHIFTS.copy()
        shifts = pd.read_excel(xls, sheet_name="班表")
        ren = {
            "岗位":"岗位","星期":"星期",
            "上班":"上班时间","上班时间":"上班时间",
            "下班":"下班时间","下班时间":"下班时间",
            "午休开始":"午休开始","午休结束":"午休结束"
        }
        shifts.rename(columns=ren, inplace=True)
        need = ["岗位","星期","上班时间","下班时间"]
        for c in need:
            if c not in shifts.columns:
                return DEFAULT_SHIFTS.copy()
        shifts["岗位"] = shifts["岗位"].astype(str).str.strip()
        shifts["星期"] = shifts["星期"].astype(int)
        for c in ["上班时间","下班时间","午休开始","午休结束"]:
            if c in shifts.columns:
                shifts[c] = shifts[c].apply(lambda x: to_time(x) if pd.notna(x) else None)
            else:
                shifts[c] = None
        return shifts[["岗位","星期","上班时间","下班时间","午休开始","午休结束"]]
    except Exception:
        return DEFAULT_SHIFTS.copy()

def read_optional_sheet(template_file, sheet_name: str) -> pd.DataFrame:
    if template_file is None:
        return pd.DataFrame()
    try:
        xls = pd.ExcelFile(template_file)
        if sheet_name in xls.sheet_names:
            return pd.read_excel(xls, sheet_name=sheet_name)
        return pd.DataFrame()
    except Exception:
        return pd.DataFrame()


# ========== 统计与规则计算 ==========

def build_schedule_map(shifts: pd.DataFrame) -> Dict[Tuple[str,int], Tuple[Optional[time],Optional[time],Optional[time],Optional[time]]]:
    """(岗位, 星期) -> (上班时间, 下班时间, 午休开始, 午休结束)"""
    mp: Dict[Tuple[str,int], Tuple[Optional[time],Optional[time],Optional[time],Optional[time]]] = {}
    for _, row in shifts.iterrows():
        mp[(row["岗位"], int(row["星期"]))] = (row["上班时间"], row["下班时间"], row["午休开始"], row["午休结束"])
    return mp

def get_sched_for(role: str, weekday: int, mp: dict):
    if (role, weekday) in mp:
        return mp[(role, weekday)]
    if ("其他", weekday) in mp:
        return mp[("其他", weekday)]
    return (None, None, None, None)

def compute_late_categories(minutes: float) -> str:
    if minutes <= 5:
        return "≤5"
    if minutes <= 15:
        return "5-15"
    if minutes <= 60:
        return "15-60"
    return ">60"

def count_business_days_of_role(month_anchor: date, role: str, shifts: pd.DataFrame) -> int:
    first, last = _month_start_end(month_anchor)
    mp = build_schedule_map(shifts)
    cnt = 0
    for i in range((last - first).days + 1):
        cur = first + timedelta(days=i)
        w = _weekday(cur)
        sched = get_sched_for(role, w, mp)
        if sched[0] is not None and sched[1] is not None:
            cnt += 1
    return cnt

def compute_award_for_person(
    person: dict,
    month_anchor: date,
    late_counts: Dict[str,int],
    missing_in: int,
    missing_out: int,
    approved_missing_in: int,
    approved_missing_out: int,
    leave_days: Dict[str, float],
    shifts: pd.DataFrame,
) -> Dict[str, any]:
    """
    计算单人全勤奖（严格按你的规则）
    """
    name = person.get("姓名")
    emp_id = person.get("工号")
    role_raw = person.get("岗位")
    role = _role_bucket(role_raw)

    # 基准全勤
    base = 500 if role in ROLES_500 else BASE_AWARD_OTHER

    # 入/离职信息
    join_date = person.get("入职日期")
    leave_date = person.get("离职日期")
    if pd.notna(join_date):
        try: join_date = pd.to_datetime(join_date).date()
        except Exception: join_date = None
    else:
        join_date = None
    if pd.notna(leave_date):
        try: leave_date = pd.to_datetime(leave_date).date()
        except Exception: leave_date = None
    else:
        leave_date = None

    award_base = base
    award_notes = []
    anchor_first, anchor_last = _month_start_end(month_anchor)

    # 入职当月
    if join_date and (join_date.year == month_anchor.year and join_date.month == month_anchor.month):
        if role in ROLES_500:
            if join_date.day == 1:
                award_base = 500
                award_notes.append("入职当月（1日入职，业务/售后）：基准500")
            else:
                # 300 按在岗天数比例折算（缺严格“实际出勤天数”口径，这里采用保守：当月在岗日占比）
                award_base = 300
                days_in_month = (anchor_last - anchor_first).days + 1
                in_days = (anchor_last - max(anchor_first, join_date)).days + 1
                ratio = max(0.0, min(1.0, in_days / days_in_month))
                award_base = round(award_base * ratio, 2)
                award_notes.append(f"入职当月（非1日，业务/售后）：300 按在岗天数比例{ratio:.2f}折算")
        else:
            award_base = 0
            award_notes.append("入职当月（其他岗位）：无全勤奖")

    # 离职当月
    if leave_date and (leave_date.year == month_anchor.year and leave_date.month == month_anchor.month):
        if role in ROLES_500:
            last_work = _last_scheduled_day_for_role(month_anchor, role, shifts)
            if leave_date == last_work:
                award_notes.append("离职当月（最后工作日离职）：规则同上")
            else:
                award_base = 0
                award_notes.append("离职当月（非最后工作日离职）：无全勤奖")
        else:
            award_base = 0
            award_notes.append("离职当月（非业务/售后）：无全勤奖")

    # 迟到扣款（分档计算）
    late_deduct = 0
    late_detail = {}
    # ≤5 分钟单列处理
    le5_cnt = late_counts.get("≤5", 0)
    if le5_cnt <= 3:
        late_detail["≤5"] = {"次数": le5_cnt, "扣款": 0}
    else:
        late_detail["≤5"] = {"次数": le5_cnt, "扣款": 50}
        late_deduct += 50

    # 其他三档
    for key, within_deduct, over_deduct, thr in [
        ("5-15", 100, 200, 5),
        ("15-60", 200, 300, 5),
        (">60", 300, 500, 5),
    ]:
        cnt = int(late_counts.get(key, 0))
        dd = within_deduct if cnt <= thr else over_deduct
        # “情节严重=500”无法从数据自动识别，如需要可额外开关
        if key == ">60" and SEVERE_LATE_TO_500 and cnt > 0:
            dd = max(dd, 500)
        late_detail[key] = {"次数": cnt, "扣款": dd}
        late_deduct += dd

    # 请假规则
    personal_days = float(leave_days.get("事假", 0.0))
    sick_days = float(leave_days.get("病假", 0.0))
    # 事假
    if role in ROLES_500:
        if personal_days > 0:
            if personal_days <= 1.0:
                award_notes.append("事假≤1天：扣200")
                late_deduct += 200
            else:
                award_notes.append("事假>1天：无全勤奖")
                award_base = 0
    else:
        if personal_days > 0:
            award_notes.append("其他岗位有事假：无全勤奖")
            award_base = 0
    # 病假
    if sick_days > 2.0:
        award_notes.append("病假>2天：无全勤奖")
        award_base = 0
    elif sick_days > 0:
        award_notes.append("病假≤2天：不扣全勤")

    # 忘记打卡（缺卡）
    total_missing = int(missing_in + missing_out)
    approved_total = min(MISSING_ALLOW_QUOTA, int(approved_missing_in + approved_missing_out))
    over_quota = max(0, total_missing - approved_total)

    # 超过3次后：上班卡缺失 => 无全勤；下班卡缺失 => 有审批可以豁免
    if over_quota > 0:
        # 尽量用审批额度优先覆盖“下班卡”，剩余算到“上班卡”
        remain_approve_for_out = min(approved_total, approved_missing_out)
        eff_missing_out = max(0, missing_out - remain_approve_for_out)
        eff_missing_in = max(0, total_missing - approved_total - eff_missing_out)
        if eff_missing_in > 0:
            award_notes.append("忘记打卡超过3次后出现上班卡缺失：无全勤奖")
            award_base = 0
        else:
            award_notes.append("忘记打卡超过3次仅下班卡缺失（审批通过）：不扣全勤")

    final_award = max(0, round(award_base - late_deduct, 2))
    return {
        "姓名": name,
        "工号": emp_id,
        "岗位": role_raw,
        "月份": month_anchor.strftime("%Y-%m"),
        "基准全勤": base,
        "发放基数(入离职修正后)": round(award_base, 2),
        "迟到扣款": round(late_deduct, 2),
        "最终发放": final_award,
        "迟到明细": late_detail,
        "备注": "；".join(award_notes)
    }


# ========== 主处理流程 ==========

@app.route("/ping")
def ping():
    return "ok", 200

@app.route("/process-all", methods=["POST"])
def process_all():
    try:
        template_file = request.files.get("template")   # 可选
        liangyi_file  = request.files.get("liangyi")
        ceniu_file    = request.files.get("ceniu")
        roster_file   = request.files.get("roster")

        if not (liangyi_file and ceniu_file and roster_file):
            return jsonify({"message": "缺少必要文件：需要 liangyi、ceniu、roster（template 可选）"}), 400

        # 读取原始
        df_liangyi_raw = pd.read_excel(liangyi_file)
        df_ceniu_raw   = pd.read_excel(ceniu_file)
        df_roster_raw  = pd.read_excel(roster_file)

        # 规范花名册
        roster = _normalize_name_id(df_roster_raw).copy()
        if "岗位" not in roster.columns:
            for alt in ["职位", "职务", "岗位名称", "岗位类别", "部门"]:
                if alt in roster.columns:
                    roster.rename(columns={alt: "岗位"}, inplace=True)
                    break
        # 兼容入离职列
        alias_pairs = [
            (["入职时间","入职","到岗日期","入职日期"], "入职日期"),
            (["离职时间","离职","离职日期"], "离职日期"),
        ]
        for alts, std in alias_pairs:
            if std not in roster.columns:
                for a in alts:
                    if a in roster.columns:
                        roster.rename(columns={a: std}, inplace=True)
                        break
        if "岗位" not in roster.columns: roster["岗位"] = "其他"
        if "入职日期" not in roster.columns: roster["入职日期"] = pd.NaT
        if "离职日期" not in roster.columns: roster["离职日期"] = pd.NaT

        # 打卡规范化与合并
        norm_liangyi = normalize_punch_excel(df_liangyi_raw, "量一")
        norm_ceniu   = normalize_punch_excel(df_ceniu_raw, "策牛")
        punch_all = pd.concat([norm_liangyi, norm_ceniu], ignore_index=True).sort_values("打卡时间")
        if punch_all.empty:
            return jsonify({"message":"打卡记录为空"}), 400

        # 折叠为日级
        punch_day = fold_daily_first_last(punch_all)

        # 模板读取：班表/请假/审批
        shifts = load_shifts_from_template(template_file)
        leave_df = read_optional_sheet(template_file, "请假")
        approve_df = read_optional_sheet(template_file, "补卡审批")

        # 审批映射（人-日-类型）
        approve_map = {}
        if not approve_df.empty:
            a = _normalize_name_id(approve_df).copy()
            # 标准列
            if "审批" not in a.columns:
                for c in ["审批结果","审批通过","是否审批","是否通过","通过"]:
                    if c in a.columns: a.rename(columns={c:"审批"}, inplace=True); break
            if "类型" not in a.columns:
                for c in ["缺卡类型","类别"]:
                    if c in a.columns: a.rename(columns={c:"类型"}, inplace=True); break
            if "日期" in a.columns and "类型" in a.columns:
                a["日期"] = pd.to_datetime(a["日期"], errors="coerce").dt.date
                for _, r in a.iterrows():
                    key = (str(r.get("工号") or ""), str(r.get("姓名") or ""), r["日期"])
                    typ = str(r.get("类型") or "").strip()
                    passed = str(r.get("审批") or "").strip() in ("是","通过","Y","y","1","True","true")
                    if key not in approve_map:
                        approve_map[key] = {"上班卡": False, "下班卡": False}
                    if typ in ("上班卡","上班"):
                        approve_map[key]["上班卡"] = approve_map[key]["上班卡"] or passed
                    elif typ in ("下班卡","下班"):
                        approve_map[key]["下班卡"] = approve_map[key]["下班卡"] or passed

        # 请假映射（人 -> 各类型天数）
        leave_map = {}
        if not leave_df.empty:
            l = _normalize_name_id(leave_df).copy()
            if "类型" not in l.columns:
                for c in ["请假类型","类别"]:
                    if c in l.columns: l.rename(columns={c:"类型"}, inplace=True); break
            if "日期" in l.columns:
                l["日期"] = pd.to_datetime(l["日期"], errors="coerce").dt.date
            if "天数" not in l.columns:
                # 若无“天数”，按 1 天累计
                l["天数"] = 1.0
            for _, r in l.iterrows():
                key = (str(r.get("工号") or ""), str(r.get("姓名") or ""))
                typ = str(r.get("类型") or "").strip()
                days = float(r.get("天数") or 0)
                if key not in leave_map:
                    leave_map[key] = {}
                leave_map[key][typ] = leave_map[key].get(typ, 0.0) + days

        # 目标月份（以打卡数据为准：众数月）
        month_anchor = punch_all["打卡时间"].dt.to_period("M").mode()[0].to_timestamp().date()

        # 班表字典
        shift_map = build_schedule_map(shifts)

        # 逐人逐日：迟到/缺卡
        daily_rows = []
        for _, r in punch_day.iterrows():
            emp_id = r.get("工号")
            name = r.get("姓名")
            day: date = r.get("日期")

            role_row = roster[(roster["工号"] == emp_id) | (roster["姓名"] == name)]
            role = role_row.iloc[0].get("岗位") if not role_row.empty else "其他"

            role_bucket = _role_bucket(role)
            w = _weekday(day)
            sched_start, sched_end, lunch_s, lunch_e = get_sched_for(role_bucket, w, shift_map)

            in_ts = r.get("上班卡"); out_ts = r.get("下班卡")
            late_min = _minutes_late(_time_of(day, sched_start), in_ts)
            cate = compute_late_categories(late_min) if sched_start else "不计"

            missing_in = int(pd.isna(in_ts) and sched_start is not None)
            missing_out = int(pd.isna(out_ts) and sched_end is not None)

            key = (str(emp_id or ""), str(name or ""), day)
            appr_in = int(approve_map.get(key, {}).get("上班卡", False))
            appr_out = int(approve_map.get(key, {}).get("下班卡", False))

            daily_rows.append({
                "工号": emp_id,
                "姓名": name,
                "日期": day,
                "岗位": role,
                "星期": CN_WEEKDAY[w],
                "应上班": 1 if (sched_start and sched_end) else 0,
                "上班卡": in_ts,
                "下班卡": out_ts,
                "迟到分钟": round(late_min, 1) if sched_start else 0.0,
                "迟到档位": cate,
                "缺上班卡": missing_in,
                "缺下班卡": missing_out,
                "缺上班卡_审批": appr_in,
                "缺下班卡_审批": appr_out,
            })

        daily_df = pd.DataFrame(daily_rows)

        # 汇总迟到
        def _sum(g, cond):
            return int((g[cond]).sum())

        late_sum = []
        for (emp_id, name), g in daily_df.groupby(["工号","姓名"]):
            late_sum.append({
                "工号": emp_id, "姓名": name,
                "≤5": _sum(g, g["迟到档位"] == "≤5"),
                "5-15": _sum(g, g["迟到档位"] == "5-15"),
                "15-60": _sum(g, g["迟到档位"] == "15-60"),
                ">60": _sum(g, g["迟到档位"] == ">60"),
            })
        late_df = pd.DataFrame(late_sum)

        # 汇总缺卡
        miss_sum = []
        for (emp_id, name), g in daily_df.groupby(["工号","姓名"]):
            miss_sum.append({
                "工号": emp_id, "姓名": name,
                "缺上班卡": int(g["缺上班卡"].sum()),
                "缺下班卡": int(g["缺下班卡"].sum()),
                "缺上班卡_审批": int(g["缺上班卡_审批"].sum()),
                "缺下班卡_审批": int(g["缺下班卡_审批"].sum()),
            })
        miss_df = pd.DataFrame(miss_sum)

        # 花名册基础字段
        base_cols = ["工号","姓名","岗位","入职日期","离职日期"]
        base = roster[base_cols].drop_duplicates(subset=["工号","姓名"])

        # 计算全勤奖
        awards = []
        merged = base.merge(late_df, on=["工号","姓名"], how="left").merge(miss_df, on=["工号","姓名"], how="left")
        merged.fillna({"≤5":0,"5-15":0,"15-60":0,">60":0,"缺上班卡":0,"缺下班卡":0,"缺上班卡_审批":0,"缺下班卡_审批":0}, inplace=True)

        for _, r in merged.iterrows():
            person = {
                "工号": r["工号"],
                "姓名": r["姓名"],
                "岗位": r.get("岗位"),
                "入职日期": r.get("入职日期"),
                "离职日期": r.get("离职日期"),
            }
            late_counts = {"≤5": int(r["≤5"]), "5-15": int(r["5-15"]),
                           "15-60": int(r["15-60"]), ">60": int(r[">60"])}
            res = compute_award_for_person(
                person=person,
                month_anchor=month_anchor,
                late_counts=late_counts,
                missing_in=int(r["缺上班卡"]),
                missing_out=int(r["缺下班卡"]),
                approved_missing_in=int(r["缺上班卡_审批"]),
                approved_missing_out=int(r["缺下班卡_审批"]),
                leave_days=leave_map.get((str(r["工号"] or ""), str(r["姓名"] or "")), {}),
                shifts=shifts,
            )
            awards.append(res)

        award_df = pd.DataFrame(awards)

        # 输出 Excel
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            # 原始/规范/统计
            df_liangyi_raw.to_excel(writer, sheet_name="原始_量一", index=False)
            df_ceniu_raw.to_excel(writer, sheet_name="原始_策牛", index=False)
            punch_all.to_excel(writer, sheet_name="规范_打卡", index=False)
            daily_df.to_excel(writer, sheet_name="日明细", index=False)
            late_df.to_excel(writer, sheet_name="统计_迟到", index=False)
            miss_df.to_excel(writer, sheet_name="统计_缺卡", index=False)
            award_df.to_excel(writer, sheet_name="全勤奖", index=False)

            # 将模板里的 sheet 原样放入，便于核对（若有）
            if template_file:
                try:
                    template_file.stream.seek(0)
                    xls_t = pd.ExcelFile(template_file)
                    for sn in ["班表","请假","补卡审批"]:
                        if sn in xls_t.sheet_names:
                            pd.read_excel(xls_t, sheet_name=sn).to_excel(writer, sheet_name=f"模板_{sn}", index=False)
                except Exception:
                    pass

            # 说明
            explain_rows = [
                ["月份", month_anchor.strftime("%Y-%m")],
                ["迟到扣款规则", "≤5 分钟：3次内豁免，>3次扣50；5-15：≤5扣100，>5扣200；15-60：≤5扣200，>5扣300；>60：≤5扣300，>5扣500"],
                ["忘记打卡", "3次内（审批通过）不扣全勤；超过3次：出现上班卡缺失 => 当月无全勤；仅下班卡缺失且审批通过 => 不扣"],
                ["全勤基准", "业务/售后=500；其他=50（含新媒体）"],
                ["入职当月（业务/售后）", "1日入职=500；非1日=300 按在岗天数比例折算；其他岗位入职当月无全勤"],
                ["离职当月（业务/售后）", "当月最后一个工作日离职 => 规则同上；否则无全勤奖；其他岗位离职当月无全勤"],
                ["模板可选", "若提供“班表/请假/补卡审批”三张表，将覆盖默认班表并用于请假与审批豁免"],
                ["打卡规范化", "量一/策牛各自兼容多格式，合并后按“人-日”取最早为上班卡、最晚为下班卡"],
                ["字段说明", "日明细：迟到档位=≤5/5-15/15-60/>60；统计_缺卡中 *_审批 仅统计审批=是的数量"],
            ]
            pd.DataFrame(explain_rows, columns=["项", "说明"]).to_excel(writer, sheet_name="说明", index=False)

        output.seek(0)
        filename = f"考勤报表_{month_anchor.strftime('%Y-%m')}.xlsx"
        return send_file(
            output,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=filename,
        )

    except Exception as e:
        return jsonify({"message": f"服务器处理异常：{e}"}), 500


if __name__ == "__main__":
    # 生产环境请使用 gunicorn/uwsgi；开发调试可直接运行
    app.run(host="0.0.0.0", port=12345, debug=False)
