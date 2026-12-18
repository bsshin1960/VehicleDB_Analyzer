"""차종별 전동화 시뮬레이션 엑셀 자동 생성 모듈 (템플릿 복사·값 교체 방식).

실행 중인 DBC 차종에 따라 원본 템플릿 엑셀을 그대로 열어(복사)
서식·열 너비·행 높이·글꼴·테두리·조건부 서식(3D맵 히트맵)·차트·눈금선 숨김·
틀 고정·인쇄 방향/여백/영역·수식을 100% 보존한 채 입력 데이터 셀 값만 교체한다.

지원 차종 및 템플릿 매핑:
  - 믹서트럭     : 엑셀출력_믹서트럭.xlsx
  - 사다리차     : 엑셀출력_사다리차.xlsx
  - 집게차고소차 : 엑셀출력_집게차고소차.xlsx (또는 엑셀출력_ 집게차고소차.xlsx)
  - 지게차       : 엑셀출력_지게차.xlsx

CSV에 필수 컬럼이 부족해 계산할 수 없는 경우 오류로 중단하지 않고 해당 시트에
"계산할 수 있는 ?? 값이 없어 출력하지 못했습니다." 안내 메시지를 기록한다.
"""
from __future__ import annotations

import os
import re
import sys
from typing import Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd


VEHICLE_TEMPLATES: dict[str, dict] = {
    "mixer": {
        "label": "믹서트럭",
        "filenames": ("엑셀출력_믹서트럭.xlsx",),
    },
    "ladder": {
        "label": "사다리차",
        "filenames": ("엑셀출력_사다리차.xlsx", "엑셀출력샘플_사다리차.xlsx"),
    },
    "grapple_aerial": {
        "label": "집게차고소차",
        "filenames": ("엑셀출력_집게차고소차.xlsx", "엑셀출력_ 집게차고소차.xlsx"),
    },
    "forklift": {
        "label": "지게차",
        "filenames": ("엑셀출력_지게차.xlsx",),
    },
}


def _norm_key(name: str) -> str:
    return re.sub(r"[^0-9a-zA-Z가-힣]", "", str(name or "")).lower()


def _find_col(cols: list[str], exact_candidates: tuple[str, ...], substr_candidates: tuple[str, ...]) -> Optional[str]:
    """CSV 컬럼 목록에서 정확 일치 -> 정규화 일치 -> 부분 일치 순으로 검색."""
    col_set = {c.strip(): c for c in cols}
    for cand in exact_candidates:
        if cand in col_set:
            return col_set[cand]
    norm_map = {_norm_key(c): c for c in cols}
    for cand in exact_candidates:
        nk = _norm_key(cand)
        if nk and nk in norm_map:
            return norm_map[nk]
    for cand in substr_candidates:
        nk = _norm_key(cand)
        if not nk:
            continue
        for k, orig in norm_map.items():
            if nk in k:
                return orig
    return None


def _match_vehicle_from_text(text: str) -> Optional[str]:
    t = str(text or "").lower()
    if not t:
        return None
    if "믹서" in t or "mixer" in t or "mix360" in t or "mix270" in t:
        return "mixer"
    if "사다리" in t or "ladder" in t:
        return "ladder"
    if "집게" in t or "고소" in t or "grapple" in t or "aerial" in t:
        return "grapple_aerial"
    if "지게" in t or "forklift" in t:
        return "forklift"
    return None


def detect_vehicle_type(dbc_hint: str = "", csv_paths: list[str] | None = None) -> tuple[str, str]:
    """DBC 폴더/파일명(1순위) -> CSV 경로/파일명(2순위) -> CSV 컬럼(3순위)으로 차종 판별."""
    # 1순위: DBC 힌트(폴더명·파일명)
    v = _match_vehicle_from_text(dbc_hint)
    if v:
        return v, VEHICLE_TEMPLATES[v]["label"]

    # 2순위: CSV 파일명 및 상위 폴더명
    for p in (csv_paths or []):
        v = _match_vehicle_from_text(p)
        if v:
            return v, VEHICLE_TEMPLATES[v]["label"]

    # 3순위: 첫 번째 CSV의 헤더 컬럼으로 보조 추론
    for p in (csv_paths or []):
        if p and os.path.isfile(p):
            try:
                cols = [str(c).strip() for c in pd.read_csv(p, nrows=0, encoding="utf-8-sig").columns]
                if _find_col(cols, ("HSG충전토크[Nm]", "HSG회전수[rpm]"), ("hsg", "mcu2_mt_tq_rt_h")):
                    return "mixer", VEHICLE_TEMPLATES["mixer"]["label"]
                if _find_col(cols, ("펌프압력1[bar]",), ("pressureload1", "펌프압력")):
                    return "ladder", VEHICLE_TEMPLATES["ladder"]["label"]
            except Exception:
                pass
            break

    return "", ""


def _default_search_roots(extra_roots: list[str] | None = None) -> list[str]:
    roots: list[str] = []
    if extra_roots:
        roots.extend(extra_roots)
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        roots.extend([exe_dir, os.path.dirname(exe_dir), os.path.join(exe_dir, "VehicleDB_Analyzer")])
    here = os.path.dirname(os.path.abspath(__file__))
    roots.extend([here, os.path.dirname(here), os.getcwd()])
    seen: set[str] = set()
    uniq: list[str] = []
    for r in roots:
        if r and os.path.isdir(r):
            ap = os.path.abspath(r)
            if ap not in seen:
                seen.add(ap)
                uniq.append(ap)
    return uniq


def find_template_xlsx(vehicle_key: str, search_roots: list[str] | None = None) -> Optional[str]:
    """차종 키에 해당하는 템플릿 엑셀 경로를 탐색한다."""
    info = VEHICLE_TEMPLATES.get(vehicle_key)
    if not info:
        return None
    for root in _default_search_roots(search_roots):
        for fname in info["filenames"]:
            cand = os.path.join(root, fname)
            if os.path.isfile(cand):
                return cand
    return None


def _read_csv_safe(csv_path: str) -> pd.DataFrame:
    try:
        return pd.read_csv(csv_path, encoding="utf-8-sig", low_memory=False)
    except UnicodeDecodeError:
        return pd.read_csv(csv_path, encoding="cp949", low_memory=False)


def _update_chart_row_range(ws, last_row: int) -> None:
    """템플릿 시트 내 기존 차트의 시리즈 참조 행 끝($6:$10 등)을 실측 데이터 행 수에 맞게 갱신."""
    end_r = max(6, int(last_row))
    pat = re.compile(r"\$6:(\$[A-Z]+)\$\d+")
    for ch in getattr(ws, "_charts", []):
        for s in getattr(ch, "series", []):
            if getattr(s, "val", None) and getattr(s.val, "numRef", None) and s.val.numRef.f:
                s.val.numRef.f = pat.sub(rf"$6:\g<1>${end_r}", s.val.numRef.f)
                s.val.numRef.numCache = None
            if getattr(s, "cat", None):
                if getattr(s.cat, "strRef", None) and s.cat.strRef.f:
                    s.cat.strRef.f = pat.sub(rf"$6:\g<1>${end_r}", s.cat.strRef.f)
                    s.cat.strRef.strCache = None
                elif getattr(s.cat, "numRef", None) and s.cat.numRef.f:
                    s.cat.numRef.f = pat.sub(rf"$6:\g<1>${end_r}", s.cat.numRef.f)
                    s.cat.numRef.numCache = None


def _write_missing_notice_on_sheet(ws, msg: str, row: int = 3, max_col: int = 10) -> None:
    """템플릿 서식을 깨지 않고 상단 안내 행(기본 3행)에 누락 메시지를 표기한다."""
    # 이미 병합된 셀과 겹치지 않도록 3행 단일 셀 또는 빈 행에 기록
    warn_fill = PatternFill("solid", fgColor="FEF2F2")
    warn_font = Font(name="Malgun Gothic", size=10, bold=True, color="B91C1C")
    cell = ws.cell(row, 1, f"⚠  {msg}")
    cell.font = warn_font
    cell.fill = warn_fill
    cell.alignment = Alignment(horizontal="left", vertical="center")
    for ci in range(2, max_col + 1):
        ws.cell(row, ci).fill = warn_fill
    ws.row_dimensions[row].height = 24


# =============================================================================
# 1. 사다리차 CSV 지표 추출 및 템플릿 채우기
# =============================================================================
def extract_ev_metrics_from_csv(csv_path: str) -> dict:
    """사다리차 CSV 1개에서 전동화 시뮬레이션 지표를 추출한다."""
    label = os.path.splitext(os.path.basename(csv_path))[0]
    try:
        df = _read_csv_safe(csv_path)
    except Exception as exc:
        return {
            "ok": False,
            "label": label,
            "csv_path": csv_path,
            "missing_fields": ["CSV 파일 읽기"],
            "missing_msg": f"계산할 수 있는 CSV 데이터({exc}) 값이 없어 출력하지 못했습니다.",
        }

    cols = list(df.columns)
    time_col = _find_col(cols, ("Time_s", "Time", "time_s", "시간(초)"), ("time_s", "timestamp", "time"))
    state_col = _find_col(
        cols,
        ("Main State", "Power State", "Debug_Mix360V_r2::PTO_DBGd695h::Ve_MainState"),
        ("mainstate", "ve_mainstate", "powerstate", "ve_pto_powerstate"),
    )
    rpm_col = _find_col(
        cols,
        ("모터속도[rpm]", "Woosu_MCU_r2_20260624::MCU2_to_VCU::mcu2_MT_Speed_Rt[rpm]"),
        ("mcu2_mt_speed_rt", "motorspeed", "모터속도", "motrpm", "motorrpm"),
    )
    press_col = _find_col(
        cols,
        ("펌프압력1[bar]", "펌프압력2[bar]", "Debug_Mix360V_r2::PTO_DBGd695h::VfSigP_bar_PressureLoad1_A72"),
        ("pressureload1", "pressureload2", "펌프압력", "oilpress", "유압"),
    )
    power_col = _find_col(cols, ("전력[W]", "전력(W)"), ("전력", "power"))
    energy_col = _find_col(cols, ("전력량[Wh]", "전력량(Wh)"), ("전력량", "energy"))
    volt_col = _find_col(
        cols,
        ("배터리전압[V]", "TorresHybird_ECAN_r8::BMS1::BMS_Volt[V]"),
        ("bms_volt", "battvolt", "packvolt", "bms_packvolt", "dcbusvolt"),
    )
    curr_col = _find_col(
        cols,
        ("배터리전류[A]", "TorresHybird_ECAN_r8::BMS1::BMS_Current[A]"),
        ("bms_current", "battcurr", "packcurr", "bms_packcurr", "dcbuscurr"),
    )
    speed_col = _find_col(
        cols,
        ("차속[Km/h]", "j1939::CCVS1::WheelBasedVehicleSpeed[km/h]"),
        ("wheelbasedvehiclespeed", "vehiclespeed", "vehspd"),
    )
    fuel_col = _find_col(
        cols,
        ("연료소모율[L/h]", "j1939::LFE1::EngFuelRate[L/h]"),
        ("engfuelrate", "fuelrate"),
    )

    missing: list[str] = []
    if not time_col:
        missing.append("시간(Time_s)")
    if not state_col:
        missing.append("운전상태(Main State)")
    if not rpm_col:
        missing.append("모터속도[rpm]")
    if not press_col:
        missing.append("오일압력(펌프압력1[bar])")
    has_power_src = bool(power_col or (volt_col and curr_col))
    has_energy_src = bool(energy_col or power_col or (volt_col and curr_col))
    if not (has_power_src and has_energy_src):
        missing.append("전력/전력량(배터리전압[V]·배터리전류[A])")

    if missing:
        return {
            "ok": False,
            "label": label,
            "csv_path": csv_path,
            "missing_fields": missing,
            "missing_msg": f"계산할 수 있는 {', '.join(missing)} 값이 없어 출력하지 못했습니다.",
        }

    t_s = pd.to_numeric(df[time_col], errors="coerce").ffill().fillna(0.0)
    dt_s = t_s.diff().fillna(0.0).clip(lower=0.0)
    dt_h = dt_s / 3600.0
    total_sec = float(dt_s.sum())
    if total_sec <= 0.0:
        return {
            "ok": False,
            "label": label,
            "csv_path": csv_path,
            "missing_fields": ["유효한 시간 구간(Time_s)"],
            "missing_msg": "계산할 수 있는 유효한 시간 구간(Time_s) 값이 없어 출력하지 못했습니다.",
        }

    state_ser = pd.to_numeric(df[state_col], errors="coerce").ffill().fillna(0).round().astype(int)
    rpm_ser = pd.to_numeric(df[rpm_col], errors="coerce").ffill().fillna(0.0).abs()
    press_ser = pd.to_numeric(df[press_col], errors="coerce").ffill().fillna(0.0).clip(lower=0.0)

    if power_col:
        power_w = pd.to_numeric(df[power_col], errors="coerce").ffill().fillna(0.0)
    else:
        v_ser = pd.to_numeric(df[volt_col], errors="coerce").ffill().fillna(0.0)
        i_ser = pd.to_numeric(df[curr_col], errors="coerce").ffill().fillna(0.0)
        power_w = v_ser * i_ser

    if energy_col:
        e_ser = pd.to_numeric(df[energy_col], errors="coerce").dropna()
        energy_wh = float(e_ser.iloc[-1] - e_ser.iloc[0]) if len(e_ser) >= 2 else (float(e_ser.iloc[-1]) if len(e_ser) == 1 else 0.0)
    else:
        energy_wh = float((power_w * dt_h).sum())

    energy_kwh = round(abs(energy_wh) / 1000.0, 4)
    power_kw = power_w.abs() / 1000.0

    if speed_col:
        spd_ser = pd.to_numeric(df[speed_col], errors="coerce").ffill().fillna(0.0).clip(lower=0.0)
        distance_km = round(float((spd_ser * dt_h).sum()), 3)
    else:
        distance_km = 0.0

    if fuel_col:
        fuel_ser = pd.to_numeric(df[fuel_col], errors="coerce").ffill().fillna(0.0).clip(lower=0.0)
        drive_fuel_l = round(float((fuel_ser * dt_h).sum()), 4)
    else:
        drive_fuel_l = 0.0

    idle_mask = state_ser.isin([0, 1])
    trans_mask = state_ser.isin([2, 4])
    work_mask = state_ser == 3
    active_mask = state_ser.isin([2, 3, 4])

    def _state_stats(mask: pd.Series) -> dict:
        sec = float(dt_s[mask].sum())
        if mask.any():
            avg_rpm = float(rpm_ser[mask].mean())
            avg_bar = float(press_ser[mask].mean())
            avg_kw = float(power_kw[mask].mean())
        else:
            avg_rpm = avg_bar = avg_kw = 0.0
        return {
            "min": round(sec / 60.0, 2),
            "ratio": round(sec / total_sec, 4) if total_sec > 0 else 0.0,
            "rpm": round(avg_rpm, 1),
            "bar": round(avg_bar, 1),
            "kw": round(avg_kw, 2),
        }

    idle_st = _state_stats(idle_mask)
    trans_st = _state_stats(trans_mask)
    work_st = _state_stats(work_mask)
    total_st = {
        "min": round(total_sec / 60.0, 2),
        "ratio": 1.0,
        "rpm": round(float(rpm_ser.mean()), 1),
        "bar": round(float(press_ser.mean()), 1),
        "kw": round(float(power_kw.mean()), 2),
    }

    work_hr = round(float(dt_s[active_mask].sum()) / 3600.0, 4)
    idle_hr = round(float(dt_s[idle_mask].sum()) / 3600.0, 4)
    total_hr = round(total_sec / 3600.0, 4)

    if active_mask.any():
        work_avg_rpm = round(float(rpm_ser[active_mask].mean()), 1)
        work_avg_bar = round(float(press_ser[active_mask].mean()), 1)
    else:
        work_avg_rpm = round(float(rpm_ser.mean()), 1)
        work_avg_bar = round(float(press_ser.mean()), 1)

    return {
        "ok": True,
        "label": label,
        "csv_path": csv_path,
        "missing_fields": [],
        "missing_msg": "",
        "distance_km": distance_km,
        "total_hr": total_hr,
        "drive_fuel_l": drive_fuel_l,
        "work_hr": work_hr,
        "idle_hr": idle_hr,
        "work_avg_rpm": work_avg_rpm,
        "work_avg_bar": work_avg_bar,
        "energy_kwh": energy_kwh,
        "profile": {
            "idle": idle_st,
            "trans": trans_st,
            "work": work_st,
            "total": total_st,
        },
    }


def _fill_ladder_template(template_path: str, csv_paths: list[str], out_xlsx: str) -> dict:
    """엑셀출력_사다리차.xlsx 템플릿을 그대로 복사해 실측 CSV 입력값만 교체한다."""
    metrics_list = [extract_ev_metrics_from_csv(p) for p in csv_paths if p and os.path.isfile(p)]
    valid_items = [m for m in metrics_list if m.get("ok")]
    invalid_items = [m for m in metrics_list if not m.get("ok")]

    wb = openpyxl.load_workbook(template_path)
    ws1 = wb["1_시뮬레이션_요약"]
    ws2 = wb["2_기준모델_Base_Data"]
    ws3 = wb["3_3D맵_연료소모율"]
    ws4 = wb["4_전동화_연료절감_계산"]

    # 기존 예시 입력값(B6:J55)만 비움 (셀 서식/수식/인쇄설정 100% 보존)
    for r in range(6, 56):
        for ci in range(2, 11):
            ws4.cell(r, ci).value = None

    if not valid_items:
        all_missing: list[str] = []
        for inv in invalid_items:
            for f in inv.get("missing_fields") or []:
                if f not in all_missing:
                    all_missing.append(f)
        if not all_missing:
            all_missing = ["CSV 데이터"]
        msg = f"계산할 수 있는 {', '.join(all_missing)} 값이 없어 출력하지 못했습니다."
        for ws_t, mcol in ((ws1, 10), (ws2, 12), (ws3, 21), (ws4, 12)):
            _write_missing_notice_on_sheet(ws_t, msg, row=3, max_col=mcol)
        wb.save(out_xlsx)
        return {
            "xlsx_path": out_xlsx,
            "ok": False,
            "vehicle_type": "사다리차",
            "template_path": template_path,
            "valid_count": 0,
            "invalid_count": len(invalid_items),
            "missing_count": len(invalid_items),
            "missing_msg": msg,
            "message": msg,
        }

    src_preview = valid_items[0]["label"] + (f" 외 {len(valid_items) - 1}건" if len(valid_items) > 1 else "")
    ws1["A2"].value = (
        f"기준 데이터: {src_preview} (총 {len(valid_items)}건 실측 CSV 자동 반영)  |  "
        f"로직: 실작업 3D맵 보간 + 무부하 대기 공회전 제거 분리 합산"
    )

    # 시트 2: 표 A(B6:F9) 실측 프로파일 업데이트
    if len(valid_items) == 1:
        prof = valid_items[0]["profile"]
    else:
        tot_min = sum(m["profile"]["total"]["min"] for m in valid_items) or 1.0
        prof = {}
        for key in ("idle", "trans", "work", "total"):
            s_min = sum(m["profile"][key]["min"] for m in valid_items)
            w_denom = s_min if s_min > 0 else 1.0
            prof[key] = {
                "min": round(s_min, 2),
                "ratio": round(s_min / tot_min, 4) if key != "total" else 1.0,
                "rpm": round(sum(m["profile"][key]["rpm"] * m["profile"][key]["min"] for m in valid_items) / w_denom, 1),
                "bar": round(sum(m["profile"][key]["bar"] * m["profile"][key]["min"] for m in valid_items) / w_denom, 1),
                "kw": round(sum(m["profile"][key]["kw"] * m["profile"][key]["min"] for m in valid_items) / w_denom, 2),
            }

    ws2["A4"].value = f"A. 실측 CSV 기준 운전 프로파일 ({src_preview})"
    for offset, key in enumerate(("idle", "trans", "work", "total")):
        r = 6 + offset
        st = prof[key]
        ws2.cell(r, 2).value = st["min"]
        ws2.cell(r, 3).value = st["ratio"]
        ws2.cell(r, 4).value = st["rpm"]
        ws2.cell(r, 5).value = st["bar"]
        ws2.cell(r, 6).value = st["kw"]

    # 시트 4: 실측 CSV 데이터 입력 (최대 50건, B6:J55)
    max_rows = 50
    for idx, m in enumerate(valid_items[:max_rows]):
        r = 6 + idx
        ws4.cell(r, 2).value = m["label"]
        ws4.cell(r, 3).value = m["distance_km"]
        ws4.cell(r, 4).value = m["total_hr"]
        ws4.cell(r, 5).value = m["drive_fuel_l"]
        ws4.cell(r, 6).value = m["work_hr"]
        ws4.cell(r, 7).value = m["idle_hr"]
        ws4.cell(r, 8).value = m["work_avg_rpm"]
        ws4.cell(r, 9).value = m["work_avg_bar"]
        ws4.cell(r, 10).value = m["energy_kwh"]

    # 일부 누락 CSV가 섞여 있으면 하단(58행~)에 안내 기록
    if invalid_items:
        warn_fill = PatternFill("solid", fgColor="FEF2F2")
        ws4.cell(58, 1, f"※ 데이터 누락으로 제외된 CSV 목록 ({len(invalid_items)}건)").font = Font(
            name="Malgun Gothic", size=9.5, bold=True, color="B91C1C"
        )
        ws4.cell(58, 1).fill = warn_fill
        for inv_i, inv in enumerate(invalid_items, start=1):
            rr = 58 + inv_i
            c = ws4.cell(rr, 1, f"- {inv['label']}: {inv['missing_msg']}")
            c.font = Font(name="Malgun Gothic", size=9, color="991B1B")
            c.fill = warn_fill

    _update_chart_row_range(ws1, 5 + min(len(valid_items), max_rows))
    wb.save(out_xlsx)
    return {
        "xlsx_path": out_xlsx,
        "ok": True,
        "vehicle_type": "사다리차",
        "template_path": template_path,
        "valid_count": len(valid_items),
        "invalid_count": len(invalid_items),
        "missing_count": len(invalid_items),
        "missing_msg": "",
        "message": "",
    }


# =============================================================================
# 2. 믹서트럭 CSV 지표 추출 및 템플릿 채우기
# =============================================================================
def extract_mixer_metrics_from_csv(csv_path: str) -> dict:
    """믹서트럭 CSV 1개에서 전동화 연비개선 지표를 추출한다."""
    label = os.path.splitext(os.path.basename(csv_path))[0]
    try:
        df = _read_csv_safe(csv_path)
    except Exception as exc:
        return {
            "ok": False,
            "label": label,
            "csv_path": csv_path,
            "missing_fields": ["CSV 파일 읽기"],
            "missing_msg": f"계산할 수 있는 CSV 데이터({exc}) 값이 없어 출력하지 못했습니다.",
        }

    cols = list(df.columns)
    time_col = _find_col(cols, ("Time_s", "Time", "time_s", "시간(초)"), ("time_s", "timestamp", "time"))
    speed_col = _find_col(
        cols,
        ("차속[Km/h]", "j1939::CCVS1::WheelBasedVehicleSpeed[km/h]"),
        ("wheelbasedvehiclespeed", "vehiclespeed", "차속", "vehspd"),
    )
    eng_rpm_col = _find_col(
        cols,
        ("엔진속도[rpm]", "j1939::EEC1::EngSpeed[rpm]"),
        ("engspeed", "엔진속도", "엔진회전수", "engrpm"),
    )
    fuel_col = _find_col(
        cols,
        ("연료소모율[L/h]", "j1939::LFE1::EngFuelRate[L/h]"),
        ("engfuelrate", "연료소모율", "fuelrate"),
    )
    mot_rpm_col = _find_col(
        cols,
        ("모터속도[rpm]", "Woosu_MCU_r2_20260624::MCU2_to_VCU::mcu2_MT_Speed_Rt[rpm]"),
        ("mcu2_mt_speed_rt", "모터속도", "motorspeed", "drumrpm"),
    )
    hsg_tq_col = _find_col(
        cols,
        ("HSG충전토크[Nm]", "Woosu_MCU_r2_20260624::MCU2_to_VCU_H::mcu2_MT_Tq_Rt_H[N.m]"),
        ("mcu2_mt_tq_rt_h", "hsg충전토크", "hsgtq", "hsgtorque"),
    )

    missing: list[str] = []
    if not time_col:
        missing.append("시간(Time_s)")
    if not eng_rpm_col:
        missing.append("엔진속도[rpm]")
    if not fuel_col:
        missing.append("연료소모율[L/h]")
    if not mot_rpm_col:
        missing.append("모터속도[rpm]")

    if missing:
        return {
            "ok": False,
            "label": label,
            "csv_path": csv_path,
            "missing_fields": missing,
            "missing_msg": f"계산할 수 있는 {', '.join(missing)} 값이 없어 출력하지 못했습니다.",
        }

    t_s = pd.to_numeric(df[time_col], errors="coerce").ffill().fillna(0.0)
    dt_s = t_s.diff().fillna(0.0).clip(lower=0.0)
    dt_h = dt_s / 3600.0
    total_sec = float(dt_s.sum())
    if total_sec <= 0.0:
        return {
            "ok": False,
            "label": label,
            "csv_path": csv_path,
            "missing_fields": ["유효한 시간 구간(Time_s)"],
            "missing_msg": "계산할 수 있는 유효한 시간 구간(Time_s) 값이 없어 출력하지 못했습니다.",
        }

    eng_rpm = pd.to_numeric(df[eng_rpm_col], errors="coerce").ffill().fillna(0.0).clip(lower=0.0)
    fuel_lph = pd.to_numeric(df[fuel_col], errors="coerce").ffill().fillna(0.0).clip(lower=0.0)
    mot_rpm_raw = pd.to_numeric(df[mot_rpm_col], errors="coerce").ffill().fillna(0.0)
    mot_abs = mot_rpm_raw.abs()
    mot_valid = (mot_abs >= 50.0) & (mot_abs < 20000.0)

    if speed_col:
        spd_kph = pd.to_numeric(df[speed_col], errors="coerce").ffill().fillna(0.0).clip(lower=0.0)
        distance_km = round(float((spd_kph * dt_h).sum()), 2)
    else:
        distance_km = 0.0

    # 엔진ON (주행·가동): 300 RPM 이상 / 엔진스톱: 300 RPM 미만
    eng_on = eng_rpm >= 300.0
    eng_off = ~eng_on

    drive_hr = round(float(dt_h[eng_on].sum()), 4)
    drive_fuel_l = round(float((fuel_lph[eng_on] * dt_h[eng_on]).sum()), 3)

    # 엔진스톱 4개 공정 분류 (인입대기 / 대기교반 / 혼합토출 / 세척)
    stop_wait_hr = round(float(dt_h[eng_off & (~mot_valid)].sum()), 4)
    stop_agit_hr = round(float(dt_h[eng_off & mot_valid & (mot_abs < 1200.0)].sum()), 4)
    stop_wash_mask = eng_off & mot_valid & ((mot_rpm_raw <= -1200.0) | (mot_abs >= 2200.0))
    stop_disch_mask = eng_off & mot_valid & (mot_abs >= 1200.0) & (~stop_wash_mask)
    stop_disch_hr = round(float(dt_h[stop_disch_mask].sum()), 4)
    stop_wash_hr = round(float(dt_h[stop_wash_mask].sum()), 4)

    # 전체 드럼회전 시간 (주행 + 비주행)
    drum_total_hr = round(float(dt_h[mot_valid].sum()), 4)

    # HSG 평균부하 (Nm)
    if hsg_tq_col:
        hsg_tq = pd.to_numeric(df[hsg_tq_col], errors="coerce").ffill().fillna(0.0).abs()
        hsg_active = eng_on & (hsg_tq >= 0.5) & (hsg_tq < 500.0)
        if hsg_active.any():
            hsg_avg_nm = round(float(hsg_tq[hsg_active].mean()), 2)
        elif eng_on.any():
            hsg_avg_nm = round(float(hsg_tq[eng_on].mean()), 2)
        else:
            hsg_avg_nm = 0.0
    else:
        hsg_avg_nm = 0.0

    return {
        "ok": True,
        "label": label,
        "csv_path": csv_path,
        "missing_fields": [],
        "missing_msg": "",
        "distance_km": distance_km,
        "drive_hr": drive_hr,
        "drive_fuel_l": drive_fuel_l,
        "stop_wait_hr": stop_wait_hr,
        "stop_agit_hr": stop_agit_hr,
        "stop_disch_hr": stop_disch_hr,
        "stop_wash_hr": stop_wash_hr,
        "drum_total_hr": drum_total_hr,
        "hsg_avg_nm": hsg_avg_nm,
    }


def _fill_mixer_template(template_path: str, csv_paths: list[str], out_xlsx: str, dbc_hint: str = "") -> dict:
    """엑셀출력_믹서트럭.xlsx 템플릿을 그대로 복사해 실측 CSV 입력값만 교체한다."""
    metrics_list = [extract_mixer_metrics_from_csv(p) for p in csv_paths if p and os.path.isfile(p)]
    valid_items = [m for m in metrics_list if m.get("ok")]
    invalid_items = [m for m in metrics_list if not m.get("ok")]

    wb = openpyxl.load_workbook(template_path)
    ws1 = wb["1_시뮬레이션_요약"]
    ws2 = wb["2_당사표준_연비기준표"]
    ws3 = wb["3_전동화_연비개선_계산"]

    # 기존 예시 입력값(B6:K50)만 비움 (서식/수식/인쇄설정 100% 보존)
    for r in range(6, 51):
        for ci in range(2, 12):
            ws3.cell(r, ci).value = None

    if not valid_items:
        all_missing: list[str] = []
        for inv in invalid_items:
            for f in inv.get("missing_fields") or []:
                if f not in all_missing:
                    all_missing.append(f)
        if not all_missing:
            all_missing = ["CSV 데이터"]
        msg = f"계산할 수 있는 {', '.join(all_missing)} 값이 없어 출력하지 못했습니다."
        for ws_t, mcol in ((ws1, 10), (ws2, 5), (ws3, 12)):
            _write_missing_notice_on_sheet(ws_t, msg, row=3, max_col=mcol)
        wb.save(out_xlsx)
        return {
            "xlsx_path": out_xlsx,
            "ok": False,
            "vehicle_type": "믹서트럭",
            "template_path": template_path,
            "valid_count": 0,
            "invalid_count": len(invalid_items),
            "missing_count": len(invalid_items),
            "missing_msg": msg,
            "message": msg,
        }

    src_preview = valid_items[0]["label"] + (f" 외 {len(valid_items) - 1}건" if len(valid_items) > 1 else "")
    ws1["A2"].value = (
        f"기준 데이터: {src_preview} (총 {len(valid_items)}건 실측 CSV 자동 반영)  |  "
        f"당사 표준 확정 기준: 대기교반 2.168 L/h · (5) 전체 드럼구동 0.850 L/h"
    )
    if "270" in str(dbc_hint):
        ws1["C13"].value = "270V"
    elif "360" in str(dbc_hint):
        ws1["C13"].value = "360V"

    # 시트 3: 실측 CSV 데이터 입력 (최대 45건, B6:K50)
    max_rows = 45
    for idx, m in enumerate(valid_items[:max_rows]):
        r = 6 + idx
        ws3.cell(r, 2).value = m["label"]
        ws3.cell(r, 3).value = m["distance_km"]
        ws3.cell(r, 4).value = m["drive_hr"]
        ws3.cell(r, 5).value = m["drive_fuel_l"]
        ws3.cell(r, 6).value = m["stop_wait_hr"]
        ws3.cell(r, 7).value = m["stop_agit_hr"]
        ws3.cell(r, 8).value = m["stop_disch_hr"]
        ws3.cell(r, 9).value = m["stop_wash_hr"]
        ws3.cell(r, 10).value = m["drum_total_hr"]
        ws3.cell(r, 11).value = m["hsg_avg_nm"]

    if invalid_items:
        warn_fill = PatternFill("solid", fgColor="FEF2F2")
        ws3.cell(53, 1, f"※ 데이터 누락으로 제외된 CSV 목록 ({len(invalid_items)}건)").font = Font(
            name="Malgun Gothic", size=9.5, bold=True, color="B91C1C"
        )
        ws3.cell(53, 1).fill = warn_fill
        for inv_i, inv in enumerate(invalid_items, start=1):
            rr = 53 + inv_i
            c = ws3.cell(rr, 1, f"- {inv['label']}: {inv['missing_msg']}")
            c.font = Font(name="Malgun Gothic", size=9, color="991B1B")
            c.fill = warn_fill

    _update_chart_row_range(ws1, 5 + min(len(valid_items), max_rows))
    wb.save(out_xlsx)
    return {
        "xlsx_path": out_xlsx,
        "ok": True,
        "vehicle_type": "믹서트럭",
        "template_path": template_path,
        "valid_count": len(valid_items),
        "invalid_count": len(invalid_items),
        "missing_count": len(invalid_items),
        "missing_msg": "",
        "message": "",
    }


# =============================================================================
# 3. 통합 진입점
# =============================================================================
def generate_ev_simulation_excel(
    csv_paths: list[str],
    out_xlsx: str,
    dbc_hint: str = "",
    search_roots: list[str] | None = None,
) -> dict:
    """실행 DBC/경로에서 차종을 판별해 해당 템플릿을 복사·값 교체하여 저장한다."""
    vehicle_key, vehicle_label = detect_vehicle_type(dbc_hint=dbc_hint, csv_paths=csv_paths)
    if not vehicle_key:
        msg = "실행 중인 DBC에서 지원 차종(믹서/사다리차/집게차고소차/지게차)을 판별할 수 없어 추가 시뮬레이션 엑셀 생성을 건너뛰었습니다."
        return {
            "xlsx_path": None,
            "ok": False,
            "skipped": True,
            "vehicle_type": "",
            "valid_count": 0,
            "invalid_count": 0,
            "missing_count": 0,
            "missing_msg": msg,
            "message": msg,
        }

    template_path = find_template_xlsx(vehicle_key, search_roots=search_roots)
    if not template_path:
        expected = " / ".join(VEHICLE_TEMPLATES[vehicle_key]["filenames"])
        msg = f"{vehicle_label} 템플릿 파일({expected})을 찾을 수 없어 추가 시뮬레이션 엑셀 생성을 건너뛰었습니다."
        return {
            "xlsx_path": None,
            "ok": False,
            "skipped": True,
            "vehicle_type": vehicle_label,
            "valid_count": 0,
            "invalid_count": 0,
            "missing_count": 0,
            "missing_msg": msg,
            "message": msg,
        }

    if vehicle_key == "ladder":
        return _fill_ladder_template(template_path, csv_paths, out_xlsx)
    if vehicle_key == "mixer":
        return _fill_mixer_template(template_path, csv_paths, out_xlsx, dbc_hint=dbc_hint)

    # 추후 집게차고소차 / 지게차 템플릿 확정 시 전용 매핑 추가
    msg = f"{vehicle_label} 템플릿({os.path.basename(template_path)})의 세부 입력 매핑은 추후 확장 예정입니다."
    return {
        "xlsx_path": None,
        "ok": False,
        "skipped": True,
        "vehicle_type": vehicle_label,
        "template_path": template_path,
        "valid_count": 0,
        "invalid_count": 0,
        "missing_count": 0,
        "missing_msg": msg,
        "message": msg,
    }
