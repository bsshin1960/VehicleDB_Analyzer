"""전동화(e-PTO) 연료절감·운영비·CO₂ 시뮬레이션 4시트 엑셀 생성 모듈.

'엑셀출력샘플_사다리차.xlsx'와 동일한 4개 시트 구성:
  1. 1_시뮬레이션_요약      (파라미터 + KPI 12종 + 비교 막대 차트 2개)
  2. 2_기준모델_Base_Data   (CSV 실측 운전 상태 프로파일 + D6GB 3D 회귀계수)
  3. 3_3D맵_연료소모율       (압력 20~220 bar × 펌프 RPM 600~1500 보간 맵)
  4. 4_전동화_연료절감_계산  (CSV별 실측 입력 + 2D 쌍선형 보간 역산 + 합계행)

CSV에 필수 컬럼이 부족해 계산할 수 없는 경우 오류로 중단하지 않고 해당 시트에
"계산할 수 있는 ?? 값이 없어 출력하지 못했습니다." 안내 메시지를 기록한다.
"""
from __future__ import annotations

import os
import re
from typing import Optional

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

# 5톤 디젤엔진(D6GB, 63~64cc 유압펌프) 실측 기준 표본 9건 (샘플 내장)
_D6GB_BASE_SAMPLES: list[tuple] = [
    (1, "2026-03-11 (2차, D6GB)", 4.24, 0.96, 929.2, 114.2, 99.7, 10.5, 2.65, 2.55),
    (2, "2026-03-09 (1차, D6GB)", 1.32, 0.17, 785.5, 67.0, 58.5, 5.0, 1.62, 0.28),
    (3, "2026-03-09 (2차, D6GB)", 2.45, 0.78, 811.3, 100.9, 88.1, 7.5, 1.92, 1.50),
    (4, "2026-03-09 (3차, D6GB)", 1.38, 0.43, 900.5, 118.1, 103.1, 9.7, 2.20, 0.93),
    (5, "2026-03-04 (2차, D6GB)", 1.86, 0.14, 1130.4, 147.1, 128.4, 16.5, 4.30, 0.61),
    (6, "2026-03-04 (3차, D6GB)", 6.05, 1.61, 868.6, 103.3, 90.2, 8.3, 2.13, 3.43),
    (7, "2026-03-03 (1차, D6GB)", 3.02, 0.48, 864.0, 111.3, 97.1, 9.0, 2.14, 1.04),
    (8, "2026-03-03 (3차, D6GB)", 0.86, 0.64, 793.3, 117.0, 102.1, 8.5, 2.47, 1.58),
    (9, "2026-03-03 (5차, D6GB)", 3.88, 0.90, 886.2, 101.7, 88.8, 8.7, 2.14, 1.93),
]


def _extract_basename(col: str) -> str:
    s = str(col).strip()
    if "::" in s:
        s = s.rsplit("::", 1)[-1].strip()
    s = re.sub(r"\[[^\]]*\]$", "", s).strip()
    s = re.sub(r"\.\d+$", "", s).strip()
    return s


def _find_col(columns: list[str], exact_keys: tuple[str, ...], base_keys: tuple[str, ...]) -> Optional[str]:
    lower_map = {str(c).strip().lower(): c for c in columns}
    for k in exact_keys:
        if k.lower() in lower_map:
            return lower_map[k.lower()]
    base_map: dict[str, str] = {}
    for c in columns:
        b = _extract_basename(c).lower()
        if b and b not in base_map:
            base_map[b] = c
    for k in base_keys:
        if k.lower() in base_map:
            return base_map[k.lower()]
    return None


def _read_csv_safe(csv_path: str) -> pd.DataFrame:
    for enc in ("utf-8-sig", "utf-8", "cp949", "euc-kr"):
        try:
            return pd.read_csv(csv_path, encoding=enc, low_memory=False)
        except Exception:
            continue
    return pd.read_csv(csv_path, low_memory=False)


def extract_ev_metrics_from_csv(csv_path: str) -> dict:
    """단일 CSV에서 전동화 시뮬레이션 4개 시트에 필요한 실측 지표를 추출한다."""
    label = os.path.splitext(os.path.basename(csv_path))[0]
    df = _read_csv_safe(csv_path)
    cols = list(df.columns)

    time_col = _find_col(cols, ("Time_s", "time_s", "Time", "시간"), ("time_s", "time"))
    if time_col is None and cols:
        for c in cols:
            if "time" in str(c).lower() or "시간" in str(c):
                time_col = c
                break

    state_col = _find_col(
        cols,
        ("Main State", "Power State", "Debug_Mix360V_r2::PTO_DBGd695h::Ve_MainState"),
        ("ve_mainstate", "ve_pto_powerstate", "mainstate", "powerstate"),
    )
    rpm_col = _find_col(
        cols,
        ("모터속도[rpm]", "Woosu_MCU_r2_20260624::MCU2_to_VCU::mcu2_MT_Speed_Rt[rpm]"),
        ("mcu2_mt_speed_rt", "motspeed", "motorspeed", "vf_canin_motspeed"),
    )
    press_col = _find_col(
        cols,
        ("펌프압력1[bar]", "펌프압력2[bar]", "Debug_Mix360V_r2::PTO_DBGd695h::VfSigP_bar_PressureLoad1_A72"),
        ("vfsigp_bar_pressureload1_a72", "vfsigp_bar_pressureload2_a75", "pressureload1", "oilpressure"),
    )
    power_col = _find_col(cols, ("전력[W]", "전력(W)"), ("전력", "power"))
    energy_col = _find_col(cols, ("전력량[Wh]", "전력량(Wh)"), ("전력량", "energy"))
    volt_col = _find_col(
        cols,
        ("배터리전압[V]", "TorresHybird_ECAN_r8::BMS1::BMS_Volt[V]"),
        ("bms_volt", "battvolt", "packvolt", "bms_packvolt", "dcbusvolt", "vf_canin_dcvolt"),
    )
    curr_col = _find_col(
        cols,
        ("배터리전류[A]", "TorresHybird_ECAN_r8::BMS1::BMS_Current[A]"),
        ("bms_current", "battcurr", "packcurr", "bms_packcurr", "dcbuscurr", "vf_canin_dccurr"),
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

    # 방전 전류가 음수로 기록되는 차량 로그의 경우 소비전력량을 양수(kWh)로 정규화
    energy_kwh = round(abs(energy_wh) / 1000.0, 4)
    power_kw = power_w.abs() / 1000.0

    # 주행거리(km) 및 실측 주행연료량(L) (선택 항목: 정차 로깅 등 없으면 0)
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
            avg_rpm = 0.0
            avg_bar = 0.0
            avg_kw = 0.0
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


def _apply_print_setup(
    ws,
    *,
    orientation: str = "landscape",
    paper_size: int = 9,
    scale: int | None = None,
    fit_to_page: bool = True,
    fit_to_width: int = 1,
    fit_to_height: int = 1,
    left: float = 0.0,
    right: float = 0.0,
    top: float = 0.0,
    bottom: float = 0.0,
    header: float = 0.0,
    footer: float = 0.0,
    h_center: bool = True,
    v_center: bool = False,
    print_area: str | None = None,
    zoom_scale: int | None = None,
) -> None:
    """엑셀출력샘플_사다리차.xlsx와 동일한 보기(눈금선 숨김)·인쇄 방향·여백·맞춤 설정 적용."""
    sv = ws.views.sheetView[0]
    sv.showGridLines = False
    if zoom_scale is not None:
        sv.zoomScale = zoom_scale

    ws.page_setup.orientation = orientation
    ws.page_setup.paperSize = paper_size
    if scale is not None:
        ws.page_setup.scale = scale
    ws.sheet_properties.pageSetUpPr.fitToPage = fit_to_page
    if fit_to_page:
        ws.page_setup.fitToWidth = fit_to_width
        ws.page_setup.fitToHeight = fit_to_height

    ws.page_margins.left = left
    ws.page_margins.right = right
    ws.page_margins.top = top
    ws.page_margins.bottom = bottom
    ws.page_margins.header = header
    ws.page_margins.footer = footer

    ws.print_options.horizontalCentered = h_center
    ws.print_options.verticalCentered = v_center
    if print_area:
        ws.print_area = print_area


def _write_missing_banner(ws, title: str, msg: str, max_col: int = 10) -> None:
    """필수 데이터 누락 시 해당 시트에 한글 안내 메시지를 명확히 기록한다."""
    _apply_print_setup(ws, orientation="landscape", paper_size=9, h_center=True, v_center=True)
    navy_fill = PatternFill("solid", fgColor="1C2541")
    warn_fill = PatternFill("solid", fgColor="FEF2F2")
    title_f = Font(name="Malgun Gothic", size=13, bold=True, color="FFFFFF")
    warn_f = Font(name="Malgun Gothic", size=11, bold=True, color="B91C1C")
    thin_red = Side(border_style="medium", color="DC2626")
    bdr_red = Border(left=thin_red, right=thin_red, top=thin_red, bottom=thin_red)

    end_col = get_column_letter(max_col)
    ws.merge_cells(f"A1:{end_col}1")
    ws["A1"] = title
    ws["A1"].font = title_f
    ws["A1"].fill = navy_fill
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells(f"A4:{end_col}6")
    ws["A4"] = f"⚠  {msg}"
    ws["A4"].font = warn_f
    ws["A4"].fill = warn_fill
    ws["A4"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in range(4, 7):
        ws.row_dimensions[r].height = 24
        for c in range(1, max_col + 1):
            ws.cell(r, c).border = bdr_red
            ws.cell(r, c).fill = warn_fill
    for c in range(1, max_col + 1):
        ws.column_dimensions[get_column_letter(c)].width = 16


def generate_ev_simulation_excel(csv_paths: list[str], out_xlsx: str) -> dict:
    """CSV 파일 목록으로부터 '엑셀출력샘플_사다리차.xlsx'와 동일한 4개 시트 엑셀을 생성한다."""
    metrics_list = [extract_ev_metrics_from_csv(p) for p in csv_paths if p and os.path.isfile(p)]
    valid_items = [m for m in metrics_list if m.get("ok")]
    invalid_items = [m for m in metrics_list if not m.get("ok")]

    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "1_시뮬레이션_요약"
    ws2 = wb.create_sheet("2_기준모델_Base_Data")
    ws3 = wb.create_sheet("3_3D맵_연료소모율")
    ws4 = wb.create_sheet("4_전동화_연료절감_계산")

    # 유효한 CSV 데이터가 1건도 없으면 4개 시트 모두에 누락 메시지 출력
    if not valid_items:
        all_missing: list[str] = []
        for inv in invalid_items:
            for f in inv.get("missing_fields") or []:
                if f not in all_missing:
                    all_missing.append(f)
        if not all_missing:
            all_missing = ["CSV 데이터"]
        msg = f"계산할 수 있는 {', '.join(all_missing)} 값이 없어 출력하지 못했습니다."
        _write_missing_banner(ws1, "전동화(e-PTO) 연료소모 · 운영비 · CO₂ 절감 시뮬레이션 대시보드", msg, 10)
        _write_missing_banner(ws2, "기준 운전 프로파일 및 디젤(D6GB) 3D 회귀 모델 Base Data", msg, 12)
        _write_missing_banner(ws3, "실작업 엔진 연료소모율 3D 맵 테이블 (단위: L/h)", msg, 12)
        _write_missing_banner(ws4, "전동화(e-PTO) 로깅 데이터 기반 연료절감 · 운영비 · CO₂ 계산", msg, 12)
        wb.save(out_xlsx)
        return {
            "xlsx_path": out_xlsx,
            "ok": False,
            "valid_count": 0,
            "invalid_count": len(invalid_items),
            "missing_count": len(invalid_items),
            "missing_msg": msg,
            "message": msg,
        }

    # 공통 스타일
    navy_fill = PatternFill("solid", fgColor="1C2541")
    sub_fill = PatternFill("solid", fgColor="2B4C7E")
    head_fill = PatternFill("solid", fgColor="334155")
    input_fill = PatternFill("solid", fgColor="DBEAFE")
    kpi_fill = PatternFill("solid", fgColor="ECFDF5")
    soft_fill = PatternFill("solid", fgColor="F8FAFC")
    total_fill = PatternFill("solid", fgColor="E2E8F0")

    f_title = Font(name="Malgun Gothic", size=13, bold=True, color="FFFFFF")
    f_sub = Font(name="Malgun Gothic", size=9.5, italic=True, color="475569")
    f_sec = Font(name="Malgun Gothic", size=10.5, bold=True, color="FFFFFF")
    f_th = Font(name="Malgun Gothic", size=9.5, bold=True, color="FFFFFF")
    f_bold = Font(name="Malgun Gothic", size=9.5, bold=True, color="0F172A")
    f_body = Font(name="Malgun Gothic", size=9.5, color="1E293B")
    f_blue = Font(name="Malgun Gothic", size=9.5, bold=True, color="1D4ED8")
    f_green = Font(name="Malgun Gothic", size=10, bold=True, color="047857")

    thin = Side(border_style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    # =========================================================================
    # 시트 1: 1_시뮬레이션_요약
    # =========================================================================
    ws1.views.sheetView[0].showGridLines = False
    ws1.merge_cells("A1:J1")
    ws1["A1"] = "전동화(e-PTO) 연료소모 · 운영비 · CO₂ 절감 시뮬레이션 대시보드"
    ws1["A1"].font = f_title
    ws1["A1"].fill = navy_fill
    ws1["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws1.row_dimensions[1].height = 33.95

    ws1.merge_cells("A2:J2")
    src_preview = valid_items[0]["label"] + (f" 외 {len(valid_items) - 1}건" if len(valid_items) > 1 else "")
    ws1["A2"] = f"기준 데이터: {src_preview} (총 {len(valid_items)}건 실측 CSV 자동 반영)"
    ws1["A2"].font = f_sub
    ws1.row_dimensions[2].height = 20.1

    ws1.merge_cells("A4:D4")
    ws1["A4"] = "1. 전동화 사양 및 기준 파라미터 (파란색 셀 수정 가능)"
    ws1["A4"].font = f_sec
    ws1["A4"].fill = sub_fill
    ws1["A4"].alignment = Alignment(horizontal="left", vertical="center")

    ws1.merge_cells("F4:J4")
    ws1["F4"] = "2. 시뮬레이션 핵심 성과 요약 (시트 4 자동 연동)"
    ws1["F4"].font = f_sec
    ws1["F4"].fill = sub_fill
    ws1["F4"].alignment = Alignment(horizontal="left", vertical="center")
    ws1.row_dimensions[4].height = 24

    left_params = [
        ("대상 차량 / 구동모터", "전동화(e-PTO) 특장차", "@", True),
        ("유압펌프 사양", "Rexroth Fixed 64 cc/rev", "@", True),
        ("모터→펌프 감속비 (2:1 = 0.50)", 0.5, "0.00", True),
        ("탑재 배터리 총 용량 (kWh)", 30.0, "#,##0.0", True),
        ("배터리 실사용 가용률 (%)", 0.85, "0.0%", True),
        ("배터리 가용 에너지 (kWh, 자동)", "=C8*C9", "#,##0.0", False),
        ("엔진 공회전 연료소모율 (D6GB, L/h)", 2.0, "0.00", True),
        ("적용 경유 단가 (원/L)", 1600, "#,##0", True),
        ("적용 전기 충전단가 (원/kWh)", 200, "#,##0", True),
        ("완속 충전기 충전효율 (%)", 0.90, "0.0%", True),
        ("연간 예상 가동일수 (일/년)", 250, "#,##0", True),
        ("1일 평균 작업시간 (hr/일)", 4.0, "0.0", True),
    ]
    right_kpis = [
        ("분석 로깅 건수 (건)", "=COUNT('4_전동화_연료절감_계산'!K6:K55)", "#,##0", False),
        ("누적 무부하 대기 비중 (%)", "='4_전동화_연료절감_계산'!L56", "0.0%", False),
        ("누적 추정 절감 연료량 (실작업+대기, L)", "='4_전동화_연료절감_계산'!Q56", "#,##0.00", False),
        ("★ 작업 1시간당 평균 절감 연료율 (L/h)", "='4_전동화_연료절감_계산'!R56", "#,##0.00", True),
        ("★ 전체 운행 기준 평균 연료절감율 (%)", "='4_전동화_연료절감_계산'!S56", "0.0%", True),
        ("작업 1시간당 평균 소비전력 (kWh/h)", "=IF('4_전동화_연료절감_계산'!K56=0,0,'4_전동화_연료절감_계산'!J56/'4_전동화_연료절감_계산'!K56)", "#,##0.00", False),
        ("1회 완충 시 예상 연속 작업시간 (hr)", "=IF(I10=0,0,C10/I10)", "#,##0.00", False),
        ("작업 1시간당 순 운영비 절감액 (원/h)", "=IF('4_전동화_연료절감_계산'!K56=0,0,'4_전동화_연료절감_계산'!V56/'4_전동화_연료절감_계산'!K56)", "#,##0", False),
        ("작업 에너지 비용 절감율 (%)", "=IF('4_전동화_연료절감_계산'!T56=0,0,'4_전동화_연료절감_계산'!V56/'4_전동화_연료절감_계산'!T56)", "0.0%", False),
        ("연간 예상 경유 절감량 (L/년)", "=I8*C15*C16", "#,##0.0", False),
        ("★ 연간 예상 순 운영비 절감액 (원/년)", "=I12*C15*C16", "#,##0", True),
        ("연간 예상 CO₂ 순감축량 (tCO₂/년)", "=(I8*2.58-(I10/C14)*0.459)*C15*C16/1000", "#,##0.00", False),
    ]

    for idx in range(12):
        r = 5 + idx
        ws1.row_dimensions[r].height = 20.1
        l_lbl, l_val, l_fmt, l_inp = left_params[idx]
        ws1.merge_cells(f"A{r}:B{r}")
        ws1.merge_cells(f"C{r}:D{r}")
        ws1[f"A{r}"] = l_lbl
        ws1[f"A{r}"].font = f_bold
        ws1[f"A{r}"].fill = soft_fill
        ws1[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center")
        ws1[f"C{r}"] = l_val
        ws1[f"C{r}"].font = f_blue if l_inp else f_bold
        ws1[f"C{r}"].fill = input_fill if l_inp else kpi_fill
        ws1[f"C{r}"].number_format = l_fmt
        ws1[f"C{r}"].alignment = Alignment(horizontal="right" if l_fmt != "@" else "center", vertical="center")
        for c in range(1, 5):
            ws1.cell(r, c).border = bdr

        r_lbl, r_val, r_fmt, r_hl = right_kpis[idx]
        ws1.merge_cells(f"F{r}:H{r}")
        ws1.merge_cells(f"I{r}:J{r}")
        ws1[f"F{r}"] = r_lbl
        ws1[f"F{r}"].font = f_green if r_hl else f_bold
        ws1[f"F{r}"].fill = kpi_fill if r_hl else soft_fill
        ws1[f"F{r}"].alignment = Alignment(horizontal="left", vertical="center")
        ws1[f"I{r}"] = r_val
        ws1[f"I{r}"].font = f_green if r_hl else f_bold
        ws1[f"I{r}"].fill = kpi_fill if r_hl else PatternFill("solid", fgColor="FFFFFF")
        ws1[f"I{r}"].number_format = r_fmt
        ws1[f"I{r}"].alignment = Alignment(horizontal="right", vertical="center")
        for c in range(6, 11):
            ws1.cell(r, c).border = bdr

    ws1.merge_cells("A18:J18")
    ws1["A18"] = "3. 전동화 시뮬레이션 산출 로직 및 사용 가이드"
    ws1["A18"].font = f_sec
    ws1["A18"].fill = sub_fill
    ws1.row_dimensions[18].height = 21.95

    guides = [
        "① [구간 분리 입력] 무부하 대기(State 0, 1)와 실작업(State 2~4)을 분리하여 실측 CSV에서 자동 계산합니다.",
        "② [엔진 등가 연료 역산] 총 절감 연료량(L) = [실작업 시간 × 3D맵(펌프RPM, 유압) 보간 연료율] + [무부하 대기시간 × 공회전 연료율].",
        "③ [주행 포함/제외 모두 지원] 정차 작업만 로깅한 경우 '실측 주행연료량(E열)'은 0으로 자동 입력됩니다.",
        "④ [최종 절감율 & 순절감액] 전체 연료절감율(%) = 총 절감연료 / (실측 주행연료 + 총 절감연료), 순 운영비 절감액 = 유류비 절감액 - 전기 충전비.",
    ]
    for gi, gtxt in enumerate(guides, start=19):
        ws1.merge_cells(f"A{gi}:J{gi}")
        ws1[f"A{gi}"] = gtxt
        ws1[f"A{gi}"].font = f_body
        ws1.row_dimensions[gi].height = 18.95

    for col_l, w in (
        ("A", 20.625), ("B", 20.625), ("C", 20.625), ("D", 20.625),
        ("E", 3.0),
        ("F", 15.625), ("G", 15.625), ("H", 15.625), ("I", 15.625), ("J", 15.625),
        ("K", 1.375),
    ):
        ws1.column_dimensions[col_l].width = w

    _apply_print_setup(
        ws1,
        orientation="landscape",
        paper_size=9,
        scale=75,
        fit_to_page=True,
        fit_to_width=1,
        fit_to_height=1,
        left=0.0,
        right=0.0,
        top=0.0,
        bottom=0.0,
        header=0.0,
        footer=0.0,
        h_center=True,
        v_center=True,
        print_area="A1:K40",
    )

    # =========================================================================
    # 시트 2: 2_기준모델_Base_Data
    # =========================================================================
    ws2.views.sheetView[0].showGridLines = False
    ws2.merge_cells("A1:L1")
    ws2["A1"] = "전동화 기준 운전 프로파일(실측 CSV 자동 산출) 및 5톤 디젤(D6GB) 3D 회귀 Base Data"
    ws2["A1"].font = f_title
    ws2["A1"].fill = navy_fill
    ws2.row_dimensions[1].height = 30.0

    ws2.merge_cells("A2:L2")
    ws2["A2"] = "※ 표 A는 선택된 CSV 실측 데이터를 상태별(무부하 대기 / 가·감속 과도 / 본 작업)로 자동 집계한 프로파일이며, 표 B·C는 5톤 디젤(D6GB) 3D맵 회귀 기준입니다."
    ws2["A2"].font = f_sub
    ws2.row_dimensions[2].height = 20.1

    ws2.merge_cells("A4:F4")
    ws2["A4"] = f"A. 실측 CSV 기준 운전 프로파일 ({src_preview})"
    ws2["A4"].font = f_sec
    ws2["A4"].fill = sub_fill
    ws2.merge_cells("H4:L4")
    ws2["H4"] = "B. 5톤 디젤(D6GB) 3D 맵 다중선형 회귀계수 (자동 연동)"
    ws2["H4"].font = f_sec
    ws2["H4"].fill = sub_fill
    ws2.row_dimensions[4].height = 21.95
    ws2.row_dimensions[5].height = 21.95

    # 표 A: 여러 CSV일 경우 첫 번째 유효 CSV 또는 합산 프로파일 계산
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

    prof_headers = ["운전 상태", "소요시간(분)", "점유율(%)", "평균모터RPM", "평균유압(bar)", "배터리출력(kW)"]
    for ci, h in enumerate(prof_headers, start=1):
        cell = ws2.cell(5, ci, h)
        cell.font = f_th
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = bdr

    prof_rows = [
        ("무부하 대기 (State 0, 1)", prof["idle"]),
        ("가·감속 과도 (State 2, 4)", prof["trans"]),
        ("본 작업 (State 3)", prof["work"]),
        ("합계 / 평균 (모터 e-PTO)", prof["total"]),
    ]
    for offset, (st_name, st_d) in enumerate(prof_rows):
        r = 6 + offset
        is_tot = offset == 3
        vals = [st_name, st_d["min"], st_d["ratio"], st_d["rpm"], st_d["bar"], st_d["kw"]]
        fmts = ["@", "#,##0.00", "0.0%", "#,##0.0", "#,##0.0", "#,##0.00"]
        for ci, (v, fmt) in enumerate(zip(vals, fmts), start=1):
            c = ws2.cell(r, ci, v)
            c.font = f_bold if (ci == 1 or is_tot) else f_body
            c.fill = total_fill if is_tot else PatternFill("solid", fgColor="FFFFFF")
            c.number_format = fmt
            c.alignment = Alignment(horizontal="left" if ci == 1 else "right", vertical="center")
            c.border = bdr
        ws2.row_dimensions[r].height = 20.1

    # 표 B: 회귀계수
    reg_rows = [
        ("RPM 계수 c1 (L/h per RPM)", "=INDEX(LINEST(I13:I21,E13:F21),1,2)", "0.000000"),
        ("압력 계수 c2 (L/h per bar)", "=INDEX(LINEST(I13:I21,E13:F21),1,1)", "0.000000"),
        ("절편 c0 (L/h)", "=INDEX(LINEST(I13:I21,E13:F21),1,3)", "0.0000"),
        ("1차 선형(RPM) 결정계수 R²", "=RSQ(I13:I36,E13:E36)", "0.0000"),
        ("확보 엔진 표본 수 (건)", "=COUNT(I13:I36)", "#,##0"),
    ]
    for offset, (rlbl, rform, rfmt) in enumerate(reg_rows):
        r = 5 + offset
        ws2.merge_cells(f"H{r}:J{r}")
        ws2.merge_cells(f"K{r}:L{r}")
        ws2[f"H{r}"] = rlbl
        ws2[f"H{r}"].font = f_bold
        ws2[f"H{r}"].fill = soft_fill
        ws2[f"K{r}"] = rform
        ws2[f"K{r}"].font = f_bold
        ws2[f"K{r}"].fill = kpi_fill
        ws2[f"K{r}"].number_format = rfmt
        ws2[f"K{r}"].alignment = Alignment(horizontal="right", vertical="center")
        for ci in range(8, 13):
            ws2.cell(r, ci).border = bdr

    # 표 C: D6GB 실측 표본 9건 + 확장 행
    ws2.merge_cells("A11:L11")
    ws2["A11"] = "C. 5톤 디젤엔진(D6GB, 63~64cc 유압펌프) 실측 작업 연료소모 Base Data"
    ws2["A11"].font = f_sec
    ws2["A11"].fill = sub_fill
    ws2.row_dimensions[11].height = 21.95

    c_headers = [
        "No.", "측정 일자 / 차수", "총 가동시간\n(hr)", "작업시간\n(hr)", "평균 펌프회전수\n(RPM)",
        "평균 오일압력\n(bar)", "작업 평균부하\n(Nm)", "작업 평균출력\n(kW)", "작업 연료소모율\n(L/h)",
        "작업 총연료량\n(L)", "예측 연료소모율\n[3D모델] (L/h)", "오차\n(L/h)",
    ]
    for ci, h in enumerate(c_headers, start=1):
        cell = ws2.cell(12, ci, h)
        cell.font = f_th
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = bdr
    ws2.row_dimensions[12].height = 30

    for idx, sample in enumerate(_D6GB_BASE_SAMPLES):
        r = 13 + idx
        ws2.row_dimensions[r].height = 20.1
        for ci, val in enumerate(sample, start=1):
            c = ws2.cell(r, ci, val)
            c.font = f_body
            c.alignment = Alignment(horizontal="center" if ci <= 2 else "right", vertical="center")
            c.border = bdr
        ck = ws2.cell(r, 11, f"=MAX(1,$K$5*E{r}+$K$6*F{r}+$K$7)")
        ck.number_format = "0.00"
        ck.font = f_body
        ck.border = bdr
        cl = ws2.cell(r, 12, f"=K{r}-I{r}")
        cl.number_format = "0.00"
        cl.font = f_body
        cl.border = bdr

    for r in range(22, 37):
        ws2.row_dimensions[r].height = 18.95
    ws2.row_dimensions[37].height = 7.5

    for col_i, w in enumerate((19.375, 22.0, 12.0, 11.0, 14.0, 14.0, 13.0, 13.0, 14.0, 13.0, 15.0, 11.0, 1.625), start=1):
        ws2.column_dimensions[get_column_letter(col_i)].width = w

    ws2.freeze_panes = "C22"
    _apply_print_setup(
        ws2,
        orientation="landscape",
        paper_size=9,
        scale=77,
        fit_to_page=True,
        fit_to_width=1,
        fit_to_height=1,
        left=0.0,
        right=0.0,
        top=0.0,
        bottom=0.0,
        header=0.0,
        footer=0.5118110236220472,
        h_center=True,
        v_center=True,
        print_area="A1:M37",
    )

    # =========================================================================
    # 시트 3: 3_3D맵_연료소모율 (압력 20~220 bar × 펌프 RPM 600~1500, 3색 히트맵)
    # =========================================================================
    ws3.views.sheetView[0].showGridLines = False
    ws3.freeze_panes = "C6"

    s3_sub_fill = PatternFill("solid", fgColor="435B82")
    s3_rpm_fill = PatternFill("solid", fgColor="2B3A67")
    s3_bar_fill = PatternFill("solid", fgColor="5E789E")
    f_s3_sec = Font(name="Malgun Gothic", size=10, bold=True, color="FFFFFF")
    f_s3_hdr = Font(name="Malgun Gothic", size=9, bold=True, color="FFFFFF")
    f_s3_val = Font(name="Malgun Gothic", size=9, color="1E293B")
    white_side = Side(border_style="thin", color="FFFFFF")
    s3_hdr_bdr = Border(left=white_side, right=white_side, top=white_side, bottom=white_side)
    s3_val_bdr = Border(
        left=Side(border_style="thin", color="E2E8F0"),
        right=Side(border_style="thin", color="E2E8F0"),
        top=Side(border_style="thin", color="E2E8F0"),
        bottom=Side(border_style="thin", color="E2E8F0"),
    )

    ws3.merge_cells("A1:U1")
    ws3["A1"] = "5톤 사다리차 실작업 엔진 연료소모율 3D 맵 테이블 (단위: L/h) — 2D 이중선형보간 기준표"
    ws3["A1"].font = f_title
    ws3["A1"].fill = navy_fill
    ws3["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws3.row_dimensions[1].height = 30.0

    ws3.merge_cells("A2:U2")
    ws3["A2"] = (
        "※ '2_기준모델_Base_Data'의 다중회귀식(최소 하한 = 시트 1 공회전 연료율)으로 자동 생성됩니다. "
        "추후 사다리차 엔진 실측 3D 등고선 수치를 C6:U26에 직접 덮어쓰면 시트 4에 즉시 반영됩니다."
    )
    ws3["A2"].font = f_sub
    ws3["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws3.row_dimensions[2].height = 20.1

    ws3.merge_cells("C4:U4")
    ws3["C4"] = "유압 펌프 회전수 (Pump RPM = 모터 RPM × 감속비 0.5) →"
    ws3["C4"].font = f_s3_sec
    ws3["C4"].fill = s3_sub_fill
    ws3["C4"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[4].height = 21.95

    ws3["B5"] = "오일압력(bar) \\ RPM"
    ws3["B5"].font = f_s3_hdr
    ws3["B5"].fill = s3_rpm_fill
    ws3["B5"].alignment = Alignment(horizontal="center", vertical="center")
    ws3["B5"].border = s3_hdr_bdr
    ws3.row_dimensions[5].height = 24.0

    rpms = list(range(600, 1550, 50))  # 19개 (C~U)
    for j, rpm_val in enumerate(rpms):
        col_idx = 3 + j
        c = ws3.cell(5, col_idx, rpm_val)
        c.font = f_s3_hdr
        c.fill = s3_rpm_fill
        c.number_format = "#,##0"
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = s3_hdr_bdr
        ws3.column_dimensions[get_column_letter(col_idx)].width = 8.0

    pressures = list(range(20, 230, 10))  # 21개 (R6~R26)
    for i, bar_val in enumerate(pressures):
        r = 6 + i
        ws3.row_dimensions[r].height = 18.95
        cb = ws3.cell(r, 2, bar_val)
        cb.font = f_s3_hdr
        cb.fill = s3_bar_fill
        cb.number_format = "#,##0"
        cb.alignment = Alignment(horizontal="center", vertical="center")
        cb.border = s3_hdr_bdr
        for j in range(len(rpms)):
            col_idx = 3 + j
            col_l = get_column_letter(col_idx)
            cell = ws3.cell(
                r,
                col_idx,
                f"=MAX('1_시뮬레이션_요약'!$C$11, '2_기준모델_Base_Data'!$K$5*{col_l}$5 + '2_기준모델_Base_Data'!$K$6*$B{r} + '2_기준모델_Base_Data'!$K$7)",
            )
            cell.font = f_s3_val
            cell.number_format = "0.00"
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.border = s3_val_bdr

    # 3색 그라데이션 조건부 서식 (녹색 -> 노랑 -> 빨강 히트맵)
    ws3.conditional_formatting.add(
        "C6:U26",
        ColorScaleRule(
            start_type="min",
            start_color="63BE7B",
            mid_type="percentile",
            mid_value=50,
            mid_color="FFEB84",
            end_type="max",
            end_color="F8696B",
        ),
    )

    ws3.column_dimensions["A"].width = 0.875
    ws3.column_dimensions["B"].width = 18.0

    _apply_print_setup(
        ws3,
        orientation="landscape",
        paper_size=9,
        scale=78,
        fit_to_page=True,
        fit_to_width=1,
        fit_to_height=1,
        left=0.0,
        right=0.0,
        top=0.3937007874015748,
        bottom=0.0,
        header=0.0,
        footer=0.0,
        h_center=True,
        v_center=False,
        print_area="A1:U30",
    )

    # =========================================================================
    # 시트 4: 4_전동화_연료절감_계산 (최대 50건 + 56행 합계)
    # =========================================================================
    ws4.views.sheetView[0].showGridLines = False
    ws4.merge_cells("A1:V1")
    ws4["A1"] = "전동화(e-PTO) 로깅 데이터 기반 연료절감 · 운영비 · CO₂ 자동 계산"
    ws4["A1"].font = f_title
    ws4["A1"].fill = navy_fill
    ws4.row_dimensions[1].height = 30.0

    ws4.merge_cells("A2:V2")
    ws4["A2"] = "※ 파란색 입력칸(A~J열)에 CSV 실측 데이터가 자동 입력되며, K~V열(엔진 등가 연료 역산·절감율·운영비)은 3D맵 2D 보간 수식으로 자동 계산됩니다."
    ws4["A2"].font = f_sub
    ws4.row_dimensions[2].height = 20.1

    ws4.merge_cells("A4:J4")
    ws4["A4"] = "전동화 로깅 데이터 입력 (실측 CSV 자동 입력)"
    ws4["A4"].font = f_sec
    ws4["A4"].fill = sub_fill
    ws4.merge_cells("K4:V4")
    ws4["K4"] = "엔진 등가 연료소모량 역산 · 절감율 · 운영비 자동 계산 (수식 영역)"
    ws4["K4"].font = f_sec
    ws4["K4"].fill = PatternFill("solid", fgColor="047857")
    ws4.merge_cells("X4:AA4")
    ws4["X4"] = "2D 보간 보조열"
    ws4["X4"].font = f_sec
    ws4["X4"].fill = head_fill
    ws4.row_dimensions[4].height = 21.95

    s4_headers = [
        (1, "No."), (2, "운행 일자 / 작업 현장"), (3, "총 주행거리\n(km)"), (4, "총 가동시간\n(hr)"),
        (5, "실측 주행연료량\n[모터조건] (L)"), (6, "실작업 시간\n[State 2~4] (hr)"),
        (7, "무부하 대기시간\n[State 0~1] (hr)"), (8, "실작업 평균\n모터RPM"),
        (9, "실작업 평균\n오일압력 (bar)"), (10, "실측 소비전력량\n(kWh)"),
        (11, "총 작업시간\n(hr)"), (12, "무부하 대기\n비중 (%)"), (13, "환산 펌프\n회전수 (RPM)"),
        (14, "실작업 추정\n연료율 (L/h)"), (15, "실작업 절감\n연료량 (L)"), (16, "대기 공회전\n절감연료 (L)"),
        (17, "총 절감\n연료량 (L)"), (18, "시간당 절감\n연료율 (L/h)"), (19, "전체 운행\n연료절감율 (%)"),
        (20, "유류비\n절감액 (원)"), (21, "전기 충전비\n(원)"), (22, "순 운영비\n절감액 (원)"),
        (24, "압력행\n(r_idx)"), (25, "RPM열\n(c_idx)"), (26, "압력비\n(fy)"), (27, "RPM비\n(fx)"),
    ]
    for ci, h in s4_headers:
        c = ws4.cell(5, ci, h)
        c.font = f_th
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = bdr
    ws4.row_dimensions[5].height = 36.0

    max_rows = 50
    for idx in range(max_rows):
        r = 6 + idx
        ws4.row_dimensions[r].height = 21.0
        ws4.cell(r, 1, idx + 1).alignment = Alignment(horizontal="center", vertical="center")
        ws4.cell(r, 1).font = f_body
        ws4.cell(r, 1).border = bdr

        if idx < len(valid_items):
            m = valid_items[idx]
            inp_vals = [
                (2, m["label"], "@"),
                (3, m["distance_km"], "#,##0.0"),
                (4, m["total_hr"], "0.000"),
                (5, m["drive_fuel_l"], "#,##0.00"),
                (6, m["work_hr"], "0.0000"),
                (7, m["idle_hr"], "0.0000"),
                (8, m["work_avg_rpm"], "#,##0.0"),
                (9, m["work_avg_bar"], "#,##0.0"),
                (10, m["energy_kwh"], "#,##0.00"),
            ]
            for ci, val, fmt in inp_vals:
                c = ws4.cell(r, ci, val)
                c.font = f_blue
                c.fill = input_fill
                c.number_format = fmt
                c.alignment = Alignment(horizontal="left" if ci == 2 else "right", vertical="center")
                c.border = bdr
        else:
            for ci in range(2, 11):
                c = ws4.cell(r, ci, None)
                c.fill = input_fill
                c.border = bdr

        formulas = [
            (11, f'=IF(AND(F{r}="",G{r}=""),"",N(F{r})+N(G{r}))', "0.000"),
            (12, f'=IF(OR(K{r}="",K{r}=0),"",N(G{r})/K{r})', "0.0%"),
            (13, f'=IF(H{r}="","",H{r}*\'1_시뮬레이션_요약\'!$C$7)', "#,##0.0"),
            (14, (
                f'=IF(OR(X{r}="",Y{r}=""),"",'
                f'INDEX(\'3_3D맵_연료소모율\'!$C$6:$U$26,X{r},Y{r})*(1-AA{r})*(1-Z{r})'
                f'+INDEX(\'3_3D맵_연료소모율\'!$C$6:$U$26,X{r},Y{r}+1)*AA{r}*(1-Z{r})'
                f'+INDEX(\'3_3D맵_연료소모율\'!$C$6:$U$26,X{r}+1,Y{r})*(1-AA{r})*Z{r}'
                f'+INDEX(\'3_3D맵_연료소모율\'!$C$6:$U$26,X{r}+1,Y{r}+1)*AA{r}*Z{r})'
            ), "0.00"),
            (15, f'=IF(OR(N{r}="",F{r}=""),"",N{r}*F{r})', "0.00"),
            (16, f'=IF(G{r}="","",G{r}*\'1_시뮬레이션_요약\'!$C$11)', "0.00"),
            (17, f'=IF(AND(O{r}="",P{r}=""),"",N(O{r})+N(P{r}))', "0.00"),
            (18, f'=IF(OR(K{r}="",K{r}=0),"",Q{r}/K{r})', "0.00"),
            (19, f'=IF(OR(Q{r}="",(N(E{r})+Q{r})=0),"",Q{r}/(N(E{r})+Q{r}))', "0.0%"),
            (20, f'=IF(Q{r}="","",Q{r}*\'1_시뮬레이션_요약\'!$C$12)', "#,##0"),
            (21, f'=IF(J{r}="","",(J{r}/\'1_시뮬레이션_요약\'!$C$14)*\'1_시뮬레이션_요약\'!$C$13)', "#,##0"),
            (22, f'=IF(T{r}="","",T{r}-N(U{r}))', "#,##0"),
            (24, f'=IF(I{r}="","",MATCH(MIN(219.99,MAX(20,I{r})),\'3_3D맵_연료소모율\'!$B$6:$B$26,1))', "0"),
            (25, f'=IF(M{r}="","",MATCH(MIN(1499.99,MAX(600,M{r})),\'3_3D맵_연료소모율\'!$C$5:$U$5,1))', "0"),
            (26, f'=IF(X{r}="","",(MIN(220,MAX(20,I{r}))-INDEX(\'3_3D맵_연료소모율\'!$B$6:$B$26,X{r}))/10)', "0.00"),
            (27, f'=IF(Y{r}="","",(MIN(1500,MAX(600,M{r}))-INDEX(\'3_3D맵_연료소모율\'!$C$5:$U$5,Y{r}))/50)', "0.00"),
        ]
        for ci, form, fmt in formulas:
            c = ws4.cell(r, ci, form)
            c.font = f_body
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.border = bdr

    # 56행 합계 / 평균 행
    ws4.merge_cells("A56:B56")
    ws4["A56"] = "총계 / 전체 평균"
    ws4["A56"].font = f_bold
    ws4["A56"].fill = total_fill
    ws4["A56"].alignment = Alignment(horizontal="center", vertical="center")
    ws4.cell(56, 1).border = bdr
    ws4.cell(56, 2).border = bdr

    sum_formulas = [
        (3, "=SUM(C6:C55)", "#,##0.0"),
        (4, "=SUM(D6:D55)", "0.000"),
        (5, "=SUM(E6:E55)", "#,##0.00"),
        (6, "=SUM(F6:F55)", "0.000"),
        (7, "=SUM(G6:G55)", "0.000"),
        (8, '=IF(COUNT(H6:H55)=0,"",AVERAGE(H6:H55))', "#,##0.0"),
        (9, '=IF(COUNT(I6:I55)=0,"",AVERAGE(I6:I55))', "#,##0.0"),
        (10, "=SUM(J6:J55)", "#,##0.00"),
        (11, "=SUM(K6:K55)", "0.000"),
        (12, '=IF(K56=0,"",G56/K56)', "0.0%"),
        (13, '=IF(COUNT(M6:M55)=0,"",AVERAGE(M6:M55))', "#,##0.0"),
        (14, '=IF(COUNT(N6:N55)=0,"",AVERAGE(N6:N55))', "0.00"),
        (15, "=SUM(O6:O55)", "0.00"),
        (16, "=SUM(P6:P55)", "0.00"),
        (17, "=SUM(Q6:Q55)", "0.00"),
        (18, '=IF(K56=0,"",Q56/K56)', "0.00"),
        (19, '=IF((E56+Q56)=0,"",Q56/(E56+Q56))', "0.0%"),
        (20, "=SUM(T6:T55)", "#,##0"),
        (21, "=SUM(U6:U55)", "#,##0"),
        (22, "=SUM(V6:V55)", "#,##0"),
    ]
    for ci, form, fmt in sum_formulas:
        c = ws4.cell(56, ci, form)
        c.font = f_bold
        c.fill = total_fill
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.border = bdr
    ws4.row_dimensions[56].height = 24.95
    ws4.row_dimensions[57].height = 10.5

    # 일부 CSV에서 필수 컬럼 누락이 발생한 경우 하단(58행~)에 누락 안내 표기
    if invalid_items:
        warn_fill = PatternFill("solid", fgColor="FEF2F2")
        warn_font = Font(name="Malgun Gothic", size=9.5, bold=True, color="B91C1C")
        note_r = 58
        ws4.merge_cells(start_row=note_r, start_column=1, end_row=note_r, end_column=12)
        c_h = ws4.cell(note_r, 1, f"※ 데이터 누락으로 제외된 CSV 목록 ({len(invalid_items)}건)")
        c_h.font = warn_font
        c_h.fill = warn_fill
        c_h.alignment = Alignment(horizontal="left", vertical="center")
        ws4.row_dimensions[note_r].height = 22
        for inv_i, inv in enumerate(invalid_items, start=1):
            rr = note_r + inv_i
            ws4.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=12)
            c_m = ws4.cell(rr, 1, f"- {inv['label']}: {inv['missing_msg']}")
            c_m.font = Font(name="Malgun Gothic", size=9, color="991B1B")
            c_m.fill = warn_fill
            c_m.alignment = Alignment(horizontal="left", vertical="center")
            ws4.row_dimensions[rr].height = 20

    for ci, w in (
        (1, 5.0), (2, 34.75), (3, 10.0), (4, 10.0), (5, 12.0),
        (6, 11.0), (7, 11.0), (8, 11.0), (9, 11.0), (10, 11.0),
        (11, 10.0), (12, 10.0),
        (13, 11.0), (14, 11.0), (15, 11.0), (16, 11.0), (17, 11.0), (18, 11.0),
        (19, 12.0), (20, 12.0), (21, 11.0), (22, 12.0),
        (23, 2.0), (24, 7.0), (25, 7.0), (26, 7.0), (27, 7.0), (28, 1.375),
    ):
        ws4.column_dimensions[get_column_letter(ci)].width = w

    ws4.freeze_panes = "C6"
    s4_last_print_row = (58 + len(invalid_items)) if invalid_items else 56
    _apply_print_setup(
        ws4,
        orientation="landscape",
        paper_size=9,
        scale=45,
        fit_to_page=True,
        fit_to_width=1,
        fit_to_height=1,
        left=0.0,
        right=0.0,
        top=0.3937007874015748,
        bottom=0.0,
        header=0.0,
        footer=0.0,
        h_center=True,
        v_center=False,
        print_area=f"A1:AA{s4_last_print_row}",
        zoom_scale=85,
    )

    # =========================================================================
    # 시트 1 하단 비교 막대 차트 2개 (시트 4 데이터 연동)
    # =========================================================================
    last_row = 5 + min(len(valid_items), max_rows)
    cats = Reference(ws4, min_col=2, min_row=6, max_row=last_row)

    ch1 = BarChart()
    ch1.type = "col"
    ch1.grouping = "clustered"
    ch1.title = "실작업 vs 대기 공회전 절감 연료량 (L)"
    ch1.y_axis.title = "연료량 (L)"
    ch1.width = 16
    ch1.height = 8.5
    data1 = Reference(ws4, min_col=15, max_col=16, min_row=5, max_row=last_row)
    ch1.add_data(data1, titles_from_data=True)
    ch1.set_categories(cats)
    ws1.add_chart(ch1, "A24")

    ch2 = BarChart()
    ch2.type = "col"
    ch2.grouping = "clustered"
    ch2.title = "유류비 절감액 vs 전기 충전비 (원)"
    ch2.y_axis.title = "금액 (원)"
    ch2.width = 16
    ch2.height = 8.5
    data2 = Reference(ws4, min_col=20, max_col=21, min_row=5, max_row=last_row)
    ch2.add_data(data2, titles_from_data=True)
    ch2.set_categories(cats)
    ws1.add_chart(ch2, "F24")

    wb.save(out_xlsx)
    return {
        "xlsx_path": out_xlsx,
        "ok": True,
        "valid_count": len(valid_items),
        "invalid_count": len(invalid_items),
        "missing_count": len(invalid_items),
        "missing_msg": "",
        "message": "",
    }
