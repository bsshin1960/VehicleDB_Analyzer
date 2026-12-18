#!/usr/bin/env python3
"""
차량 평가 BLF → CSV · 선택 항목 엑셀(.xlsx) · 그래프 분석기 (PyQt6 V0.5)
- BLF 파일 불러오기 / 드래그 앤 드롭 -> DBC 자동 매칭 -> 동일 폴더·동일 이름 .csv 저장
- CSV 파일에서 원하는 차량 데이터(시그널)를 검색·선택 -> 클릭 한 번으로 동일 이름 .xlsx 생성 + 엑셀 차트 & 앱 내 그래프 표시
"""

import os
import re
import sys
import json
import math
import glob
import shutil
import struct
import tempfile
from datetime import datetime
from collections import Counter

import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.chart.title import Title
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import (
    CharacterProperties,
    Font as DrawingFont,
    Paragraph,
    ParagraphProperties,
    RegularTextRun,
)
from openpyxl.utils import get_column_letter

try:
    from ev_sim_excel import generate_ev_simulation_excel
except Exception:
    generate_ev_simulation_excel = None

try:
    import can
    import cantools
    HAS_CAN_LIBS = True
except ImportError:
    can = None
    cantools = None
    HAS_CAN_LIBS = False

class _PurePythonVSBFlags:
    """ICS-VSBIO 미설치 환경에서도 동작하도록 VSBFlags.h 상수를 내장한 순수 Python 플래그 모음."""

    NETID_DEVICE = 0
    NETID_HSCAN = 1
    NETID_MSCAN = 2
    NETID_SWCAN = 3
    NETID_LSFTCAN = 4
    NETID_HSCAN2 = 42
    NETID_HSCAN3 = 44
    NETID_HSCAN4 = 61
    NETID_HSCAN5 = 62
    NETID_SWCAN2 = 68
    NETID_HSCAN6 = 96
    NETID_HSCAN7 = 97
    NETID_LSFTCAN2 = 99

    SPY_PROTOCOL_CUSTOM = 0
    SPY_PROTOCOL_CAN = 1
    SPY_PROTOCOL_GMLAN = 2
    SPY_PROTOCOL_J1939 = 15
    SPY_PROTOCOL_CANFD = 30

    SPY_STATUS_GLOBAL_ERR = 0x01
    SPY_STATUS_TX_MSG = 0x02
    SPY_STATUS_XTD_FRAME = 0x04
    SPY_STATUS_REMOTE_FRAME = 0x08
    SPY_STATUS_AUDIO_COMMENT = 0x400000
    SPY_STATUS_GPS_DATA = 0x800000
    SPY_STATUS_TEXT_COMMENT = 0x2000000
    SPY_STATUS_CANFD = 0x20000000

    SPY_STATUS2_ERROR_FRAME = 0x20000

    SPY_STATUS3_CANFD_ESI = 0x01
    SPY_STATUS3_CANFD_IDE = 0x02
    SPY_STATUS3_CANFD_RTR = 0x04
    SPY_STATUS3_CANFD_FDF = 0x08
    SPY_STATUS3_CANFD_BRS = 0x10

    HARDWARE_TIMESTAMP_ID_NONE = 0
    HARDWARE_TIMESTAMP_ID_NEOVI = 4
    HARDWARE_TIMESTAMP_ID_NEOv6_VCAN = 6
    HARDWARE_TIMESTAMP_ID_DOUBLE_SEC = 7
    HARDWARE_TIMESTAMP_ID_NEORED_10US = 8
    HARDWARE_TIMESTAMP_ID_NEORED_25NS = 9
    HARDWARE_TIMESTAMP_ID_NEORED_10NS = 10

    ICS_EPOCH_OFFSET = 1167609600000000000


_VSB_RECORD_STRUCT = struct.Struct("<6I10BhI8s2IIB3s")
_VSB_U32_STRUCT = struct.Struct("<I")
_VSB_II_STRUCT = struct.Struct("<II")
_VSB_DOUBLE_STRUCT = struct.Struct("<d")


class _PurePythonVSBMessageBuffer:
    """icsSpyMessageVSB 64바이트 구조체 및 추가 페이로드 버퍼."""

    __slots__ = (
        "StatusBitField",
        "StatusBitField2",
        "TimeHardware",
        "TimeHardware2",
        "TimeSystem",
        "TimeSystem2",
        "TimeStampHardwareID",
        "TimeStampSystemID",
        "NetworkID",
        "NodeID",
        "Protocol",
        "MessagePieceID",
        "ExtraDataPtrEnabled",
        "NumberBytesHeader",
        "NumberBytesData",
        "NetworkID2",
        "DescriptionID",
        "ArbIDOrHeader",
        "Data",
        "StatusBitField3",
        "StatusBitField4",
        "ExtraDataPtr",
        "MiscData",
        "Reserved",
        "_edp_data",
        "_raw_record",
    )

    def __init__(self, _capacity: int = 64):
        self.StatusBitField = 0
        self.StatusBitField2 = 0
        self.TimeHardware = 0
        self.TimeHardware2 = 0
        self.TimeSystem = 0
        self.TimeSystem2 = 0
        self.TimeStampHardwareID = 0
        self.TimeStampSystemID = 0
        self.NetworkID = 0
        self.NodeID = 0
        self.Protocol = 0
        self.MessagePieceID = 0
        self.ExtraDataPtrEnabled = 0
        self.NumberBytesHeader = 0
        self.NumberBytesData = 0
        self.NetworkID2 = 0
        self.DescriptionID = 0
        self.ArbIDOrHeader = 0
        self.Data = b"\x00" * 8
        self.StatusBitField3 = 0
        self.StatusBitField4 = 0
        self.ExtraDataPtr = 0
        self.MiscData = 0
        self.Reserved = b"\x00" * 3
        self._edp_data = b""
        self._raw_record = b"\x00" * 64

    def populate_from_bytes(self, hdr64: bytes, edp_data: bytes = b"", raw_record: bytes | None = None):
        (
            self.StatusBitField,
            self.StatusBitField2,
            self.TimeHardware,
            self.TimeHardware2,
            self.TimeSystem,
            self.TimeSystem2,
            self.TimeStampHardwareID,
            self.TimeStampSystemID,
            self.NetworkID,
            self.NodeID,
            self.Protocol,
            self.MessagePieceID,
            self.ExtraDataPtrEnabled,
            self.NumberBytesHeader,
            self.NumberBytesData,
            self.NetworkID2,
            self.DescriptionID,
            self.ArbIDOrHeader,
            self.Data,
            self.StatusBitField3,
            self.StatusBitField4,
            self.ExtraDataPtr,
            self.MiscData,
            self.Reserved,
        ) = _VSB_RECORD_STRUCT.unpack_from(hdr64, 0)
        self._edp_data = edp_data
        self._raw_record = raw_record if raw_record is not None else (hdr64 + edp_data if edp_data else hdr64)


class _PurePythonVSBReader:
    """VSB 포맷(0x101 / 0x102 / 0x103 / 0x104)을 순수 Python으로 읽는 리더."""

    def __init__(self, filepath: str):
        self.filepath = filepath
        self.fh = None
        self.file_size = 0
        self.version = 0
        self.msg_start_pos = 0
        self.current_msg_pos = 0
        self.edp_start_pos = 0
        self.current_edp_pos = 0
        self.current_edp_idx = 1
        self.error_msg = ""
        self._closed = False
        self._init_error = False

        try:
            self.fh = open(filepath, "rb", buffering=1024 * 1024)
            self.fh.seek(0, os.SEEK_END)
            self.file_size = self.fh.tell()
            self.fh.seek(0, os.SEEK_SET)

            magic = self.fh.read(6)
            ver_bytes = self.fh.read(4)
            if len(magic) != 6 or magic != b"icsbin" or len(ver_bytes) != 4:
                self.error_msg = f"{os.path.basename(filepath)}: Invalid vsb file"
                self._init_error = True
                self.close()
                return

            (self.version,) = _VSB_U32_STRUCT.unpack(ver_bytes)
            if self.version == 0x101:
                self._init_101()
            elif self.version == 0x102:
                self._init_102()
            elif self.version == 0x103:
                self._init_103()
            elif self.version == 0x104:
                self._init_104()
            else:
                self.error_msg = f"{os.path.basename(filepath)}: Invalid version (0x{self.version:X})"
                self._init_error = True
                self.close()
        except Exception as exc:
            self.error_msg = f"{os.path.basename(filepath)}: {exc}"
            self._init_error = True
            self.close()

    def _init_101(self):
        raw = self.fh.read(4)
        if len(raw) == 4:
            (vs3_size,) = _VSB_U32_STRUCT.unpack(raw)
            if vs3_size > 0:
                self.fh.seek(vs3_size, os.SEEK_CUR)
        self.msg_start_pos = self.current_msg_pos = self.fh.tell()

    def _init_102(self):
        self.current_edp_idx = 1
        loc_before = self.fh.tell()
        raw = self.fh.read(4)
        if len(raw) == 4:
            (edp_size,) = _VSB_U32_STRUCT.unpack(raw)
            if edp_size >= 12:
                tag = self.fh.read(12)
                if tag == b"EDP_SECTION\x00":
                    self.edp_start_pos = self.current_edp_pos = self.fh.tell()
                    self.fh.seek(edp_size - 12, os.SEEK_CUR)
                    self.msg_start_pos = self.current_msg_pos = self.fh.tell()
                    return
            self.fh.seek(loc_before, os.SEEK_SET)
        self.msg_start_pos = self.current_msg_pos = self.fh.tell()

    def _init_103(self):
        self._init_102()
        raw = self.fh.read(4)
        comment_len = _VSB_U32_STRUCT.unpack(raw)[0] if len(raw) == 4 else 0
        if comment_len > 0:
            self.fh.seek(comment_len * 2, os.SEEK_CUR)
        self.fh.seek(16, os.SEEK_CUR)
        self.msg_start_pos = self.current_msg_pos = self.fh.tell()

    def _init_104(self):
        self.msg_start_pos = self.current_msg_pos = self.fh.tell()

    def _get_edp(self, requested_edp: int) -> bytes:
        self.fh.seek(self.current_edp_pos, os.SEEK_SET)
        if requested_edp < self.current_edp_idx:
            self.fh.seek(self.edp_start_pos, os.SEEK_SET)
            self.current_edp_pos = self.edp_start_pos
            self.current_edp_idx = 1
        while requested_edp > self.current_edp_idx:
            sz_raw = self.fh.read(4)
            if len(sz_raw) != 4:
                raise EOFError("VSB EDP 섹션을 읽는 중 예기치 않은 파일 끝에 도달했습니다.")
            (sz,) = _VSB_U32_STRUCT.unpack(sz_raw)
            self.fh.seek(sz, os.SEEK_CUR)
            self.current_edp_pos = self.fh.tell()
            self.current_edp_idx += 1

        sz_raw = self.fh.read(4)
        if len(sz_raw) != 4:
            raise EOFError("VSB EDP 크기를 읽을 수 없습니다.")
        (edp_size,) = _VSB_U32_STRUCT.unpack(sz_raw)
        if edp_size < 0 or self.current_edp_pos + 4 + edp_size > self.file_size:
            raise ValueError("VSB 페이로드 크기가 파일 크기를 초과합니다.")
        edp_data = self.fh.read(edp_size)
        if len(edp_data) != edp_size:
            raise EOFError("VSB EDP 데이터를 끝까지 읽을 수 없습니다.")
        self.current_edp_pos += 4 + edp_size
        self.current_edp_idx += 1
        self.fh.seek(self.current_msg_pos, os.SEEK_SET)
        return edp_data

    def read_next(self, buf: _PurePythonVSBMessageBuffer) -> tuple[int, int]:
        if self._init_error or self.fh is None:
            return _PurePythonVSBIO.eError, 64
        # 0x103 트레일러(VSBSpyMsgTime = 24B) 및 EOF 처리 (VSBIO.cpp 기준)
        if self.current_msg_pos + 24 >= self.file_size:
            self.close()
            return _PurePythonVSBIO.eEndOfFile, 64

        hdr64 = self.fh.read(64)
        if len(hdr64) < 64:
            self.close()
            return _PurePythonVSBIO.eEndOfFile, 64
        self.current_msg_pos += 64

        edp_enabled = hdr64[30]
        (edp_val,) = _VSB_U32_STRUCT.unpack_from(hdr64, 56)
        edp_data = b""
        raw_hdr = hdr64

        if self.version == 0x101:
            hw_id = hdr64[24] ^ 0x80
            if hw_id & 0x80:
                hw_id = _PurePythonVSBFlags.HARDWARE_TIMESTAMP_ID_DOUBLE_SEC
            raw_hdr = hdr64[:24] + bytes((hw_id,)) + hdr64[25:30] + b"\x00" + hdr64[31:56] + b"\x00\x00\x00\x00" + hdr64[60:64]
            buf.populate_from_bytes(raw_hdr, b"", raw_hdr)
            return _PurePythonVSBIO.eSuccess, 64

        if self.version in (0x102, 0x103):
            if edp_enabled and edp_val:
                try:
                    edp_data = self._get_edp(edp_val)
                except ValueError as exc:
                    self.error_msg = str(exc)
                    return _PurePythonVSBIO.eInvalidPayloadSize, 64
                except Exception as exc:
                    self.error_msg = str(exc)
                    return _PurePythonVSBIO.eError, 64
                raw_hdr = hdr64[:56] + _VSB_U32_STRUCT.pack(len(edp_data)) + hdr64[60:64]
            else:
                raw_hdr = hdr64[:30] + b"\x00" + hdr64[31:56] + b"\x00\x00\x00\x00" + hdr64[60:64]

            if self.version == 0x103:
                hw_id = raw_hdr[24] ^ 0x80
                if hw_id & 0x80:
                    hw_id = _PurePythonVSBFlags.HARDWARE_TIMESTAMP_ID_DOUBLE_SEC
                raw_hdr = raw_hdr[:24] + bytes((hw_id,)) + raw_hdr[25:]

            raw_rec = raw_hdr + edp_data if edp_data else raw_hdr
            buf.populate_from_bytes(raw_hdr, edp_data, raw_rec)
            return _PurePythonVSBIO.eSuccess, len(raw_rec)

        # 0x104
        if edp_enabled and edp_val:
            if self.current_msg_pos + edp_val > self.file_size:
                self.error_msg = "VSB 페이로드 크기가 파일 크기를 초과합니다."
                return _PurePythonVSBIO.eInvalidPayloadSize, 64 + edp_val
            edp_data = self.fh.read(edp_val)
            if len(edp_data) != edp_val:
                self.error_msg = "VSB 추가 페이로드를 읽는 중 파일이 손상되었습니다."
                return _PurePythonVSBIO.eError, 64 + edp_val
            self.current_msg_pos += edp_val
            raw_rec = hdr64 + edp_data
            buf.populate_from_bytes(hdr64, edp_data, raw_rec)
            return _PurePythonVSBIO.eSuccess, len(raw_rec)

        if edp_enabled or edp_val:
            raw_hdr = hdr64[:30] + b"\x00" + hdr64[31:56] + b"\x00\x00\x00\x00" + hdr64[60:64]
        buf.populate_from_bytes(raw_hdr, b"", raw_hdr)
        return _PurePythonVSBIO.eSuccess, 64

    def get_progress(self) -> int:
        denom = self.file_size - self.msg_start_pos
        if denom <= 0:
            return 100
        return max(0, min(100, int(((self.current_msg_pos - self.msg_start_pos) / denom) * 100)))

    def close(self):
        if not self._closed and self.fh is not None:
            try:
                self.fh.close()
            except Exception:
                pass
        self.fh = None
        self._closed = True


class _PurePythonVSBWriter:
    """VSB 0x104 포맷을 순수 Python으로 쓰는 라이터."""

    def __init__(self, filepath: str):
        self.filepath = filepath
        self.fh = open(filepath, "wb", buffering=1024 * 1024)
        self.fh.write(b"icsbin" + _VSB_U32_STRUCT.pack(0x104))

    def write_message(self, buf: _PurePythonVSBMessageBuffer, _size: int) -> bool:
        self.fh.write(buf._raw_record)
        return True

    def close(self):
        if self.fh is not None:
            try:
                self.fh.flush()
                self.fh.close()
            finally:
                self.fh = None


class _PurePythonVSBIO:
    """ICS_VSBIO.VSBIOInterface와 호환되는 순수 Python VSB 엔진."""

    eSuccess = 0
    eEndOfFile = 1
    eError = 2
    eBufferTooSmall = 3
    eInvalidPayloadSize = 4

    @staticmethod
    def ReadVSBW(filename: str):
        reader = _PurePythonVSBReader(filename)
        if reader._init_error:
            return None
        return reader

    @staticmethod
    def ReadNextMessage(handle: _PurePythonVSBReader, buf: _PurePythonVSBMessageBuffer, _buf_size: int) -> tuple[int, int]:
        return handle.read_next(buf)

    @staticmethod
    def GetErrorMessage(handle: _PurePythonVSBReader) -> str:
        return handle.error_msg if handle is not None else ""

    @staticmethod
    def GetProgress(handle: _PurePythonVSBReader) -> int:
        return handle.get_progress() if handle is not None else 0

    @staticmethod
    def ReadClose(handle: _PurePythonVSBReader):
        if handle is not None:
            handle.close()

    @staticmethod
    def WriteVSBW(filename: str):
        try:
            return _PurePythonVSBWriter(filename)
        except Exception:
            return None

    @staticmethod
    def WriteMessage(handle: _PurePythonVSBWriter, buf: _PurePythonVSBMessageBuffer, size: int) -> bool:
        return handle.write_message(buf, size)

    @staticmethod
    def WriteClose(handle: _PurePythonVSBWriter):
        if handle is not None:
            handle.close()

    @staticmethod
    def VSBIOMalloc(n_bytes: int) -> _PurePythonVSBMessageBuffer:
        return _PurePythonVSBMessageBuffer(n_bytes)

    @staticmethod
    def VSBIOFree(_buf):
        pass

    @staticmethod
    def GetMsgTime(buf: _PurePythonVSBMessageBuffer) -> float:
        hw_id = buf.TimeStampHardwareID
        time_type = -1 if (hw_id & 0x80) else (hw_id & 0x7F)
        if time_type == _PurePythonVSBFlags.HARDWARE_TIMESTAMP_ID_NEORED_10NS:
            return buf.TimeHardware2 * 429.4967296 + buf.TimeHardware * 0.000000010
        if time_type == _PurePythonVSBFlags.HARDWARE_TIMESTAMP_ID_NEORED_25NS:
            return buf.TimeHardware2 * 107.3741824 + buf.TimeHardware * 0.000000025
        if time_type == _PurePythonVSBFlags.HARDWARE_TIMESTAMP_ID_NEORED_10US:
            return buf.TimeHardware2 * 42949.67296 + buf.TimeHardware * 0.00001
        if time_type == _PurePythonVSBFlags.HARDWARE_TIMESTAMP_ID_NEOv6_VCAN:
            return buf.TimeHardware2 * 0.065536 + buf.TimeHardware * 0.000001
        if time_type == _PurePythonVSBFlags.HARDWARE_TIMESTAMP_ID_NEOVI:
            return buf.TimeHardware2 * 0.1048576 + buf.TimeHardware * 0.0000016
        if time_type == _PurePythonVSBFlags.HARDWARE_TIMESTAMP_ID_DOUBLE_SEC:
            return _VSB_DOUBLE_STRUCT.unpack(_VSB_II_STRUCT.pack(buf.TimeHardware, buf.TimeHardware2))[0]
        return float(buf.TimeSystem) / 1000.0

    @staticmethod
    def GetByteFromData(buf: _PurePythonVSBMessageBuffer, idx: int) -> int:
        if 0 <= idx < 8:
            return buf.Data[idx]
        if buf._edp_data and 0 <= idx < len(buf._edp_data):
            return buf._edp_data[idx]
        return 0

    @staticmethod
    def GetPayloadBytes(buf: _PurePythonVSBMessageBuffer, data_len: int) -> bytes:
        if data_len <= 0:
            return b""
        edp = buf._edp_data
        if edp:
            if len(edp) >= data_len:
                return edp[:data_len]
            if data_len > 8 and len(edp) >= data_len - 8:
                return bytes(buf.Data[:8]) + edp[: data_len - 8]
        raw = bytes(buf.Data[: min(8, data_len)])
        if len(raw) < data_len:
            raw += b"\x00" * (data_len - len(raw))
        return raw


try:
    from ICS_VSBIO import VSBIOInterface as _vsbio
    from ICS_VSBIO import VSBIOFlags as _vsbflags
    HAS_VSB_LIB = True
    VSB_BACKEND_NAME = "ICS-VSBIO"
except ImportError:
    _vsbio = _PurePythonVSBIO()
    _vsbflags = _PurePythonVSBFlags()
    HAS_VSB_LIB = True
    VSB_BACKEND_NAME = "내장 VSB 엔진(Pure Python)"

from PyQt6.QtCore import Qt, QThread, QTimer, pyqtSignal
from PyQt6.QtGui import QFont, QColor, QDragEnterEvent, QDropEvent
from PyQt6.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QGridLayout,
    QLayout,
    QGroupBox,
    QLabel,
    QLineEdit,
    QPushButton,
    QRadioButton,
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QListWidget,
    QListWidgetItem,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QHeaderView,
    QPlainTextEdit,
    QProgressBar,
    QSplitter,
    QScrollArea,
    QSpinBox,
    QDoubleSpinBox,
    QFileDialog,
    QDialog,
    QInputDialog,
    QMessageBox,
    QFrame,
    QSizePolicy,
)

import matplotlib
matplotlib.use("QtAgg")
matplotlib.rcParams["font.family"] = ["Malgun Gothic", "NanumGothic", "DejaVu Sans"]
matplotlib.rcParams["axes.unicode_minus"] = False
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg
from matplotlib.figure import Figure


# 알려진 차량 CAN 시그널 메타데이터: (간략 한글명, 엑셀 숫자서식, 소수점 자릿수, 기본 색상 Hex)
KNOWN_SIGNALS = {
    # 핵심 주행·엔진
    "EngSpeed": ("엔진(RPM)", "0.0", 1, "1D4ED8"),
    "WheelBasedVehicleSpeed": ("차량속도(KPH)", "0.00", 2, "059669"),
    "EngFuelRate": ("연료소모율(L/h)", "0.00", 2, "DC2626"),
    "Vf_CANin_MotSpeed": ("모터속도(RPM)", "0.0", 1, "D97706"),
    "AccelPedalPos1": ("가속페달(%)", "0.0", 1, "7C3AED"),
    "AccelPedalPos2": ("가속페달2(%)", "0.0", 1, "7C3AED"),
    "AccelPedal1LowIdleSwitch": ("가속페달공회전스위치", "0", 0, "64748B"),
    "AccelPedalKickdownSwitch": ("킥다운스위치", "0", 0, "64748B"),
    "ActualEngPercentTorque": ("엔진토크(%)", "0.0", 1, "0891B2"),
    "DriversDemandEngPercentTorque": ("운전자요구토크(%)", "0.0", 1, "0284C7"),
    "EngDemandPercentTorque": ("엔진요구토크(%)", "0.0", 1, "0369A1"),
    "NominalFrictionPercentTorque": ("엔진마찰토크(%)", "0.0", 1, "64748B"),
    "EngPercentLoadAtCurrentSpeed": ("엔진부하율(%)", "0.0", 1, "2563EB"),
    "EngTorqueMode": ("엔진토크모드", "0", 0, "475569"),
    "EngStarterMode": ("시동모터상태", "0", 0, "475569"),
    "EngSpeedAtIdlePoint1": ("공회전기준RPM", "0.0", 1, "1D4ED8"),
    "EngReferenceTorque": ("엔진기준토크(Nm)", "0.0", 1, "0891B2"),
    # 연비·연료
    "EngInstantaneousFuelEconomy": ("순간연비(km/L)", "0.00", 2, "16A34A"),
    "EngInstFuelEcon": ("순간연비(km/L)", "0.00", 2, "16A34A"),
    "EngAverageFuelEconomy": ("평균연비(km/L)", "0.00", 2, "15803D"),
    "EngAvgFuelEconomy": ("평균연비(km/L)", "0.00", 2, "15803D"),
    "EngTotalFuelUsed": ("누적연료사용량(L)", "0.00", 2, "B91C1C"),
    "EngTripFuel": ("트립연료사용량(L)", "0.00", 2, "DC2626"),
    "FuelLevel1": ("연료잔량(%)", "0.0", 1, "CA8A04"),
    "FuelLevel": ("연료잔량(%)", "0.0", 1, "CA8A04"),
    "EngFuelTemp1": ("연료온도(°C)", "0.0", 1, "EA580C"),
    "EngFuelDeliveryPress": ("연료공급압력(kPa)", "0.0", 1, "0891B2"),
    "EngFuelRail1Press": ("연료레일압력(MPa)", "0.00", 2, "0891B2"),
    # 엔진 온도·압력·흡배기
    "EngCoolantTemp": ("냉각수온도(°C)", "0.0", 1, "EA580C"),
    "EngCoolantPress": ("냉각수압력(kPa)", "0.0", 1, "0284C7"),
    "EngCoolantLevel": ("냉각수레벨(%)", "0.0", 1, "0284C7"),
    "EngOilTemp1": ("엔진오일온도(°C)", "0.0", 1, "C2410C"),
    "EngOilPress": ("엔진오일압력(kPa)", "0.0", 1, "D97706"),
    "EngOilLevel": ("엔진오일레벨(%)", "0.0", 1, "D97706"),
    "EngIntakeManifold1Press": ("흡기매니폴드압력(kPa)", "0.0", 1, "0891B2"),
    "EngIntakeManifold1Temp": ("흡기매니폴드온도(°C)", "0.0", 1, "EA580C"),
    "EngBoostPress": ("부스트압력(kPa)", "0.0", 1, "0891B2"),
    "EngAirIntakePress": ("공기흡입압력(kPa)", "0.0", 1, "0284C7"),
    "EngAirIntakeTemp": ("공기흡입온도(°C)", "0.0", 1, "F97316"),
    "EngExhaustGasTemp": ("배기가스온도(°C)", "0.0", 1, "DC2626"),
    "EngExhaustTemp": ("배기가스온도(°C)", "0.0", 1, "DC2626"),
    "EngIntercoolerTemp": ("인터쿨러온도(°C)", "0.0", 1, "EA580C"),
    "EngThrottlePos": ("스로틀개도(%)", "0.0", 1, "7C3AED"),
    "EngThrottleValve1Pos": ("스로틀개도(%)", "0.0", 1, "7C3AED"),
    "EngEGR1ValvePos": ("EGR밸브개도(%)", "0.0", 1, "6D28D9"),
    "EngEGRMassFlowRate": ("EGR유량(kg/h)", "0.00", 2, "6D28D9"),
    "EngTurbocharger1Speed": ("터보회전수(RPM)", "0.0", 1, "2563EB"),
    "BarometricPress": ("대기압(kPa)", "0.0", 1, "475569"),
    "AmbientAirTemp": ("외기온도(°C)", "0.0", 1, "0D9488"),
    "EngTotalHoursOfOperation": ("엔진누적가동시간(h)", "0.00", 2, "475569"),
    "HighResolutionTotalVehicleDistance": ("누적주행거리(km)", "0.00", 2, "059669"),
    "TotalVehicleDistance": ("누적주행거리(km)", "0.00", 2, "059669"),
    "TripDistance": ("트립주행거리(km)", "0.00", 2, "10B981"),
    # 변속기·구동계
    "TransSelectedGear": ("선택기어단", "0", 0, "4F46E5"),
    "SelectedGear": ("선택기어단", "0", 0, "4F46E5"),
    "TransCurrentGear": ("현재기어단", "0", 0, "4338CA"),
    "CurrentGear": ("현재기어단", "0", 0, "4338CA"),
    "TransOutputShaftSpeed": ("변속기출력축속도(RPM)", "0.0", 1, "1D4ED8"),
    "TransInputShaftSpeed": ("변속기입력축속도(RPM)", "0.0", 1, "2563EB"),
    "TransActualGearRatio": ("실제기어비", "0.00", 2, "4F46E5"),
    "TransOilTemp": ("변속기오일온도(°C)", "0.0", 1, "EA580C"),
    "TransOilTemp1": ("변속기오일온도(°C)", "0.0", 1, "EA580C"),
    "TransTorqueConverterLockupEngaged": ("토크컨버터락업", "0", 0, "64748B"),
    "TransShiftInProcess": ("변속진행상태", "0", 0, "64748B"),
    "ClutchSwitch": ("클러치스위치", "0", 0, "64748B"),
    # 제동·조향·주행제어
    "BrakeSwitch": ("브레이크스위치", "0", 0, "DC2626"),
    "BrakePedalPos": ("브레이크페달(%)", "0.0", 1, "DC2626"),
    "ParkingBrakeSwitch": ("주차브레이크스위치", "0", 0, "B91C1C"),
    "CruiseCtrlActive": ("크루즈작동상태", "0", 0, "059669"),
    "CruiseCtrlSetSpeed": ("크루즈설정속도(KPH)", "0.0", 1, "059669"),
    "FrontAxleSpeed": ("전축차속(KPH)", "0.00", 2, "059669"),
    "ABSActive": ("ABS작동상태", "0", 0, "DC2626"),
    "EBSBrakeSwitch": ("EBS브레이크스위치", "0", 0, "DC2626"),
    "SteeringWheelAngle": ("조향각(deg)", "0.0", 1, "0891B2"),
    "SteerWheelAngle": ("조향각(deg)", "0.0", 1, "0891B2"),
    "YawRate": ("요레이트(deg/s)", "0.00", 2, "7C3AED"),
    "LateralAccel": ("횡가속도(m/s²)", "0.00", 2, "7C3AED"),
    "LongitudinalAccel": ("종가속도(m/s²)", "0.00", 2, "0891B2"),
    "ActualRetarderPercentTorque": ("리타더토크(%)", "0.0", 1, "D97706"),
    "RetarderTorqueMode": ("리타더모드", "0", 0, "64748B"),
    # 모터·인버터·배터리·하이브리드/EV
    "Vf_CANin_MotTrq": ("모터토크(Nm)", "0.0", 1, "D97706"),
    "Vf_CANin_MotTorque": ("모터토크(Nm)", "0.0", 1, "D97706"),
    "MotTorque": ("모터토크(Nm)", "0.0", 1, "D97706"),
    "MotorTorque": ("모터토크(Nm)", "0.0", 1, "D97706"),
    "MotSpeed": ("모터속도(RPM)", "0.0", 1, "D97706"),
    "MotorSpeed": ("모터속도(RPM)", "0.0", 1, "D97706"),
    "Vf_CANout_MotTrqCmd": ("모터토크지령(Nm)", "0.0", 1, "B45309"),
    "MotTrqCmd": ("모터토크지령(Nm)", "0.0", 1, "B45309"),
    "Vf_CANin_MotTemp": ("모터온도(°C)", "0.0", 1, "EA580C"),
    "MotTemp": ("모터온도(°C)", "0.0", 1, "EA580C"),
    "MotorTemp": ("모터온도(°C)", "0.0", 1, "EA580C"),
    "Vf_CANin_InvTemp": ("인버터온도(°C)", "0.0", 1, "DC2626"),
    "InvTemp": ("인버터온도(°C)", "0.0", 1, "DC2626"),
    "InverterTemp": ("인버터온도(°C)", "0.0", 1, "DC2626"),
    "Vf_CANin_DCVolt": ("DC링크전압(V)", "0.0", 1, "2563EB"),
    "DCBusVolt": ("DC링크전압(V)", "0.0", 1, "2563EB"),
    "Vf_CANin_DCCurr": ("DC링크전류(A)", "0.0", 1, "7C3AED"),
    "DCBusCurr": ("DC링크전류(A)", "0.0", 1, "7C3AED"),
    "BatteryPotential": ("배터리전압(V)", "0.00", 2, "0284C7"),
    "BatteryPotentialPowerInput1": ("배터리전압(V)", "0.00", 2, "0284C7"),
    "KeyswitchBatteryPotential": ("키스위치전압(V)", "0.00", 2, "0284C7"),
    "SOC": ("배터리SOC(%)", "0.0", 1, "059669"),
    "BattSOC": ("배터리SOC(%)", "0.0", 1, "059669"),
    "BMS_SOC": ("배터리SOC(%)", "0.0", 1, "059669"),
    "HvBattSOC": ("고전압배터리SOC(%)", "0.0", 1, "059669"),
    "SOH": ("배터리SOH(%)", "0.0", 1, "0D9488"),
    "BattSOH": ("배터리SOH(%)", "0.0", 1, "0D9488"),
    "BMS_SOH": ("배터리SOH(%)", "0.0", 1, "0D9488"),
    "PackVolt": ("배터리팩전압(V)", "0.0", 1, "2563EB"),
    "BattVolt": ("배터리전압(V)", "0.0", 1, "2563EB"),
    "BMS_PackVolt": ("배터리팩전압(V)", "0.0", 1, "2563EB"),
    "PackCurr": ("배터리팩전류(A)", "0.0", 1, "DC2626"),
    "BattCurr": ("배터리전류(A)", "0.0", 1, "DC2626"),
    "BMS_PackCurr": ("배터리팩전류(A)", "0.0", 1, "DC2626"),
    "전력[W]": ("전력(W)", "0.0", 1, "EA580C"),
    "전력량[Wh]": ("전력량(Wh)", "0.00", 2, "0D9488"),
    "BattTemp": ("배터리온도(°C)", "0.0", 1, "EA580C"),
    "BatteryTemp": ("배터리온도(°C)", "0.0", 1, "EA580C"),
    "CellTempMax": ("셀최고온도(°C)", "0.0", 1, "DC2626"),
    "CellTempMin": ("셀최저온도(°C)", "0.0", 1, "0284C7"),
    "CellVoltMax": ("셀최고전압(V)", "0.000", 3, "2563EB"),
    "CellVoltMin": ("셀최저전압(V)", "0.000", 3, "0891B2"),
    # 후처리 (SCR/DPF/DEF/NOx)
    "Aftertreatment1DieselExhaustFluidTankLevel": ("요소수레벨(%)", "0.0", 1, "0284C7"),
    "DEFTankLevel": ("요소수레벨(%)", "0.0", 1, "0284C7"),
    "Aftertreatment1DieselExhaustFluidTankTemp": ("요소수온도(°C)", "0.0", 1, "0891B2"),
    "Aftertreatment1DPFSootLoadPercent": ("DPF매연부하(%)", "0.0", 1, "475569"),
    "DPFSootLoad": ("DPF매연부하(%)", "0.0", 1, "475569"),
    "Aftertreatment1OutletNOx": ("후처리출구NOx(ppm)", "0.0", 1, "7C3AED"),
    "Aftertreatment1IntakeNOx": ("후처리입구NOx(ppm)", "0.0", 1, "6D28D9"),
}

_KNOWN_SIGNALS_LOWER = {k.lower(): v for k, v in KNOWN_SIGNALS.items()}

# 차량/CAN 영문 약어 -> 간략 한글 자동 번역 사전
_TOKEN_KO_MAP = {
    # 주요 장치/부품
    "eng": "엔진", "engine": "엔진",
    "mot": "모터", "motor": "모터",
    "inv": "인버터", "inverter": "인버터",
    "batt": "배터리", "bat": "배터리", "battery": "배터리",
    "cell": "셀", "pack": "팩", "mod": "모듈", "module": "모듈",
    "veh": "차량", "vehicle": "차량",
    "whl": "휠", "wheel": "휠", "wheelbased": "휠기반",
    "axle": "차축",
    "trans": "변속기", "transmission": "변속기", "tcu": "변속기",
    "gear": "기어", "clutch": "클러치", "shaft": "축", "converter": "컨버터",
    "brk": "브레이크", "brake": "브레이크",
    "accel": "가속", "acc": "가속", "decel": "감속",
    "pedal": "페달", "pdl": "페달",
    "steer": "조향", "steering": "조향", "str": "조향",
    "fuel": "연료", "oil": "오일", "coolant": "냉각수", "cool": "냉각", "water": "냉각수",
    "air": "공기", "intake": "흡기", "intk": "흡기", "exh": "배기", "exhaust": "배기",
    "gas": "가스", "manifold": "매니폴드", "mnfld": "매니폴드",
    "turbo": "터보", "turbocharger": "터보", "boost": "부스트",
    "intercooler": "인터쿨러", "ic": "인터쿨러",
    "throttle": "스로틀", "throt": "스로틀",
    "valve": "밸브", "vlv": "밸브", "pump": "펌프", "pmp": "펌프", "fan": "팬",
    "retarder": "리타더", "ret": "리타더",
    "cruise": "크루즈", "ctrl": "제어", "control": "제어",
    "idle": "공회전", "start": "시동", "starter": "시동모터",
    "park": "주차", "parking": "주차", "kickdown": "킥다운",
    "door": "도어", "lamp": "램프", "light": "라이트", "key": "키", "keyswitch": "키스위치",
    "heater": "히터", "htr": "히터", "hvac": "공조", "airco": "에어컨", "comp": "컴프레서",
    "pto": "PTO", "dpf": "DPF", "scr": "SCR", "egr": "EGR", "def": "요소수", "urea": "요소수",
    "aftertreatment": "후처리", "diesel": "디젤", "fluid": "액",
    "nox": "NOx", "soot": "매연", "ash": "재", "cat": "촉매", "catalyst": "촉매",
    "tank": "탱크", "rail": "레일", "inj": "인젝터", "injector": "인젝터", "ign": "점화",
    "alt": "발전기", "gen": "발전기", "generator": "발전기",
    "mcu": "MCU", "bms": "BMS", "vcu": "VCU", "ecu": "ECU", "ebs": "EBS", "abs": "ABS",
    "tcs": "TCS", "esc": "ESC", "vdc": "차체제어", "hcu": "HCU", "obc": "OBC", "ldc": "LDC",
    "hv": "고전압", "lv": "저전압", "dc": "DC", "igbt": "IGBT",
    "stator": "고정자", "rotor": "회전자", "phase": "상", "bus": "버스", "link": "링크",
    "relay": "릴레이", "rly": "릴레이", "contactor": "컨택터", "precharge": "프리차지",
    "isol": "절연", "insulation": "절연", "leak": "누설",
    "chg": "충전", "charge": "충전", "charger": "충전기",
    "dischg": "방전", "discharge": "방전", "regen": "회생제동",
    "driver": "운전자", "drivers": "운전자", "drv": "주행", "drive": "구동",
    "front": "전", "frt": "전", "rear": "후", "rr": "후",
    "left": "좌", "lt": "좌", "right": "우", "rt": "우",
    "inlet": "입구", "outlet": "출구", "in": "입구", "out": "출구",
    "amb": "외기", "ambient": "외기", "baro": "대기", "barometric": "대기",
    "cab": "실내", "cabin": "실내", "hyd": "유압", "pneum": "공압",
    "susp": "서스펜션", "tire": "타이어", "body": "차체", "chassis": "섀시",
    # 물리량·상태·수식어
    "speed": "속도", "spd": "속도", "vel": "속도", "rpm": "RPM",
    "torque": "토크", "trq": "토크", "power": "출력", "pwr": "출력",
    "temp": "온도", "tmp": "온도", "temperature": "온도",
    "press": "압력", "prs": "압력", "pressure": "압력",
    "volt": "전압", "voltage": "전압", "vlt": "전압", "potential": "전압",
    "curr": "전류", "amp": "전류",
    "flow": "유량", "mass": "질량", "rate": "율", "level": "레벨", "lvl": "레벨",
    "pos": "위치", "position": "위치", "angle": "각도", "ang": "각도",
    "dist": "거리", "distance": "거리", "odo": "주행거리", "odometer": "주행거리",
    "time": "시간", "timer": "타이머", "hours": "시간", "hrs": "시간", "operation": "가동",
    "count": "카운트", "cnt": "카운트", "counter": "카운터",
    "ratio": "비", "percent": "비율", "pct": "비율",
    "eff": "효율", "efficiency": "효율", "econ": "연비", "economy": "연비",
    "used": "사용량", "usage": "사용량", "cons": "소모량", "delivery": "공급",
    "load": "부하", "weight": "중량", "slope": "경사", "grade": "경사",
    "demand": "요구", "dmd": "요구", "req": "요구", "request": "요구",
    "cmd": "지령", "command": "지령", "ref": "기준", "reference": "기준",
    "target": "목표", "tgt": "목표", "des": "목표", "desired": "목표", "set": "설정",
    "act": "실제", "actual": "실제", "fb": "피드백", "meas": "측정", "est": "추정",
    "max": "최대", "high": "고", "hi": "고", "upper": "상한",
    "min": "최소", "low": "저", "lo": "저", "lower": "하한",
    "avg": "평균", "average": "평균", "mean": "평균",
    "diff": "차", "delta": "차", "lim": "제한", "limit": "제한",
    "cap": "용량", "capacity": "용량", "soc": "SOC", "soh": "SOH",
    "mode": "모드", "state": "상태", "stat": "상태", "sts": "상태", "status": "상태",
    "switch": "스위치", "sw": "스위치", "flag": "플래그", "flg": "플래그",
    "enable": "허용", "en": "허용", "active": "작동", "actv": "작동",
    "ready": "준비", "rdy": "준비", "engaged": "체결", "process": "진행",
    "fault": "고장", "flt": "고장", "err": "오류", "error": "오류",
    "warn": "경고", "warning": "경고", "alarm": "경보",
    "over": "과", "under": "저", "short": "단락", "open": "개방", "ok": "정상",
    "lock": "잠금", "lockup": "락업", "shift": "변속",
    "selected": "선택", "sel": "선택",
    "total": "누적", "tot": "누적", "trip": "트립",
    "inst": "순간", "instantaneous": "순간", "resolution": "고해상도",
    "friction": "마찰", "nominal": "공칭", "raw": "원시", "filt": "필터",
    "duty": "듀티", "freq": "주파수", "res": "저항", "energy": "에너지",
    "yaw": "요", "pitch": "피치", "roll": "롤",
    "lat": "횡", "lateral": "횡", "long": "종", "longitudinal": "종",
    "slip": "슬립", "force": "힘", "stroke": "스트로크", "humid": "습도",
    "input": "입력", "output": "출력",
}

_UNIT_NORMALIZE_MAP = {
    "rpm": "RPM",
    "r/min": "RPM",
    "1/min": "RPM",
    "km/h": "KPH",
    "kph": "KPH",
    "l/h": "L/h",
    "l/hr": "L/h",
    "degc": "°C",
    "deg c": "°C",
    "c": "°C",
    "℃": "°C",
    "°c": "°C",
    "kpa": "kPa",
    "mpa": "MPa",
    "bar": "bar",
    "nm": "Nm",
    "n.m": "Nm",
    "n*m": "Nm",
    "v": "V",
    "volt": "V",
    "volts": "V",
    "a": "A",
    "amp": "A",
    "amps": "A",
    "kw": "kW",
    "w": "W",
    "%": "%",
    "pct": "%",
    "deg": "deg",
    "deg/s": "deg/s",
    "ppm": "ppm",
    "km": "km",
    "m/s2": "m/s²",
    "m/s^2": "m/s²",
    "s": "s",
    "sec": "s",
    "h": "h",
    "hr": "h",
    "l": "L",
    "kg/h": "kg/h",
}

_SKIP_PREFIXES = (
    "Vf_CANin_", "Vf_CANout_", "Vb_CANin_", "Vb_CANout_", "Vu_CANin_", "Vu_CANout_",
    "Vs_CANin_", "Vs_CANout_", "CANin_", "CANout_", "CAN_", "Sig_", "Msg_", "Rx_", "Tx_",
)

DEFAULT_CORE_SIGNALS = [
    "EngSpeed",
    "WheelBasedVehicleSpeed",
    "EngFuelRate",
]

CHART_PALETTE = [
    "1D4ED8",
    "059669",
    "DC2626",
    "D97706",
    "7C3AED",
    "0891B2",
    "DB2777",
    "4F46E5",
    "65A30D",
    "EA580C",
]


def normalize_unit(unit: str | None) -> str:
    """DBC 단위 문자열을 보기 좋은 표준 표기로 정리합니다."""
    if not unit:
        return ""
    u = unit.strip()
    if not u or u in ("-", "none", "None", "N/A", "na"):
        return ""
    return _UNIT_NORMALIZE_MAP.get(u.lower(), u)


def auto_korean_signal_name(raw_name: str, dbc_unit: str = "") -> str:
    """알려진 사전 또는 차량 CAN 약어 규칙을 이용해 간략한 한글 표시명을 생성합니다."""
    if raw_name in KNOWN_SIGNALS:
        return KNOWN_SIGNALS[raw_name][0]
    low_full = raw_name.lower()
    if low_full in _KNOWN_SIGNALS_LOWER:
        return _KNOWN_SIGNALS_LOWER[low_full][0]

    cleaned = raw_name.strip()
    for pref in _SKIP_PREFIXES:
        if cleaned.lower().startswith(pref.lower()) and len(cleaned) > len(pref):
            cleaned = cleaned[len(pref):]
            break

    # 접두사 제거 후에도 알려진 시그널에 매칭되면 즉시 사용
    if cleaned in KNOWN_SIGNALS:
        return KNOWN_SIGNALS[cleaned][0]
    if cleaned.lower() in _KNOWN_SIGNALS_LOWER:
        return _KNOWN_SIGNALS_LOWER[cleaned.lower()][0]

    # CamelCase / 언더스코어 / 숫자 분리
    raw_tokens = re.findall(r"[A-Z]+(?=[A-Z][a-z]|\d|[^A-Za-z]|$)|[A-Z]?[a-z]+|\d+", cleaned)
    if not raw_tokens:
        return raw_name

    low_tokens = [t.lower() for t in raw_tokens]
    # 불필요한 전치사/접속사 제거
    ignore_words = {"at", "of", "the", "to", "from", "by", "for", "and", "or", "is", "based"}
    has_gear_or_state = any(t in ("gear", "state", "mode", "speed", "pos", "status") for t in low_tokens)

    ko_parts: list[str] = []
    translated_any = False
    for tok, low in zip(raw_tokens, low_tokens):
        if low in ignore_words:
            continue
        if low == "current":
            ko = "현재" if has_gear_or_state else "전류"
            translated_any = True
        elif low == "ac":
            ko = "에어컨" if any(t in ("temp", "comp", "press", "sw", "switch", "clutch", "fan") for t in low_tokens) else "AC"
            translated_any = True
        elif low in _TOKEN_KO_MAP:
            ko = _TOKEN_KO_MAP[low]
            translated_any = True
        elif tok.isdigit():
            ko = tok
        else:
            ko = tok

        if not ko_parts or ko_parts[-1] != ko:
            ko_parts.append(ko)

    if not translated_any:
        base_name = raw_name
    else:
        base_name = "".join(ko_parts)
        # 자주 붙는 조합 다듬기
        base_name = base_name.replace("연료율", "연료소모율")
        base_name = base_name.replace("휠기반차량속도", "차량속도")
        base_name = base_name.replace("엔진속도", "엔진RPM")
        base_name = base_name.replace("비율토크", "토크(%)")

    # 단위 정리 및 부착
    unit = normalize_unit(dbc_unit)
    if not unit and translated_any:
        if base_name.endswith("온도"):
            unit = "°C"
        elif base_name.endswith("전압"):
            unit = "V"
        elif base_name.endswith("전류"):
            unit = "A"
        elif base_name.endswith("압력"):
            unit = "kPa"
        elif base_name.endswith("연료소모율"):
            unit = "L/h"
        elif base_name.endswith(("SOC", "SOH", "비율", "부하율", "개도")):
            unit = "%"
        elif base_name.endswith("각도"):
            unit = "deg"

    if unit and f"({unit})" not in base_name and not base_name.endswith(unit):
        return f"{base_name}({unit})"
    return base_name


def read_csv_flexible(csv_path: str, **kwargs) -> pd.DataFrame:
    """UTF-8, CP949, EUC-KR, CP1252, Latin-1 순으로 CSV 인코딩을 자동 감지해 읽습니다."""
    last_err: Exception | None = None
    for enc in ("utf-8-sig", "cp949", "euc-kr", "cp1252", "latin1"):
        try:
            return pd.read_csv(csv_path, encoding=enc, **kwargs)
        except UnicodeDecodeError as exc:
            last_err = exc
            continue
    if last_err is not None:
        raise last_err
    return pd.read_csv(csv_path, **kwargs)


def _normalize_signal_key(col: str) -> str:
    """CANoe 접두사(::), 단위([...]/(...)), 중복접미사(.1)를 제거한 비교용 소문자 키."""
    s = str(col).strip()
    if "::" in s:
        s = s.rsplit("::", 1)[-1]
    s = re.sub(r"\.\d+$", "", s)
    s = re.sub(r"\[[^\]]*\]|\([^)]*\)", "", s)
    return re.sub(r"[^a-z0-9가-힣]", "", s.lower())


def find_signal_col(columns: list[str], role: str) -> str | None:
    """역할(fuel/speed/rpm/motor/soc)에 맞는 대표 시그널 컬럼을 유연하게 탐색합니다."""
    norm_pairs = [(c, _normalize_signal_key(c)) for c in columns]

    if role == "fuel":
        exact = ("engfuelrate", "fuelrate", "연료소모율")
        for key in exact:
            for c, n in norm_pairs:
                if n == key:
                    return c
        for c, n in norm_pairs:
            if ("fuelrate" in n or "연료소모율" in n) and not any(x in n for x in ("temp", "level", "press")):
                return c
        return None

    if role == "speed":
        exact = ("wheelbasedvehiclespeed", "vehiclespeed", "vehspeed", "frontaxlespeed", "차량속도")
        for key in exact:
            for c, n in norm_pairs:
                if n == key:
                    return c
        for c, n in norm_pairs:
            if ("vehiclespeed" in n or "차량속도" in n) and not any(x in n for x in ("limit", "set", "cmd", "target")):
                return c
        return None

    if role == "rpm":
        exact = ("engspeed", "vfvehengspeed", "cremsengspdrpm", "enginespeed", "engrpm", "엔진rpm", "엔진속도")
        for key in exact:
            for c, n in norm_pairs:
                if n == key:
                    return c
        for c, n in norm_pairs:
            if "engspeed" in n and not any(x in n for x in ("limit", "range", "override", "idle", "req", "cmd", "target")):
                return c
        return None

    if role == "motor":
        exact = (
            "vfcaninmotspeed", "motspeed", "motorspeed", "diagmotorrpm",
            "mcu2mtspeedrt", "vfmcumtspeedrt", "vfrxppmcumtspeedrt", "모터속도",
        )
        for key in exact:
            for c, n in norm_pairs:
                if n == key:
                    return c
        for c, n in norm_pairs:
            if ("motspeed" in n or "motorrpm" in n or "모터속도" in n) and not any(
                x in n for x in ("limit", "cmd", "target", "err", "ctrl", "req", "up", "down")
            ):
                return c
        return None

    if role == "soc":
        exact = ("diagsoc", "vfcaninhvbatsocpct", "soc", "battsoc", "bmssoc", "hvbatsoc", "crbmssocpc", "배터리soc")
        for key in exact:
            for c, n in norm_pairs:
                if n == key:
                    return c
        return None

    return None


def detect_time_column(columns: list[str]) -> str | None:
    """CSV 컬럼 목록에서 시간(Time) 컬럼을 자동 감지합니다."""
    if not columns:
        return None
    if "Time_s" in columns:
        return "Time_s"
    for col in columns:
        low = col.strip().lower()
        if low in ("time", "time_s", "timestamp", "t", "sec", "seconds", "시간", "시간(s)"):
            return col
    for col in columns:
        low = col.strip().lower()
        if "time" in low or "시간" in low:
            return col
    return columns[0]


# "CSV 항목 이름 변경.xlsx" 기준 공식 컬럼명 매핑 (기본 내장 — 외부 엑셀 파일이 있으면 동적으로 병합·확장)
_BUILTIN_CSV_RENAME_MAP: dict[str, str] = {
    "j1939::CCVS1::PTOGovernorState": "PTO상태",
    "j1939::CCVS1::ParkingBrakeSwitch": "주차브레이크스위치",
    "j1939::CCVS1::WheelBasedVehicleSpeed[km/h]": "차속[Km/h]",
    "j1939::EEC2::AccelPedalPos1[%]": "액셀페달위치[%]",
    "j1939::EEC1::EngSpeed[rpm]": "엔진속도[rpm]",
    "j1939::LFE1::EngFuelRate[L/h]": "연료소모율[L/h]",
    "Debug_Mix360V_r2::PTO_DBGd695h::Ve_MainState": "Main State",
    "Debug_Mix360V_r2::PTO_DBGd691h::Ve_PTO_PowerState": "Power State",
    "Woosu_MCU_r2_20260624::MCU2_to_VCU::mcu2_MT_Speed_Rt[rpm]": "모터속도[rpm]",
    "Woosu_MCU_r2_20260624::MCU2_to_VCU::mcu2_MT_Tq_Rt[N.m]": "모터토크[Nm]",
    "Debug_Mix360V_r2::PTO_DBGd695h::VfSigP_bar_PressureLoad1_A72": "펌프압력1[bar]",
    "Debug_Mix360V_r2::PTO_DBGd699h::VfSigP_bar_PressureLoad2_A75": "펌프압력2[bar]",
    "Debug_Mix360V_r2::PTO_DBGd693h::Ve_BMS1n2_SOCselectedBMS": "선택배터리",
    "Debug_Mix360V_r2::PTO_DBGd693h::Vf_SOCcheck_SOC1_Pct": "SOC1[%]",
    "Debug_Mix360V_r2::PTO_DBGd693h::Vf_SOCcheck_SOC2_Pct": "SOC2[%]",
    "TorresHybird_ECAN_r8::BMS1::BMS_Volt[V]": "배터리전압[V]",
    "TorresHybird_ECAN_r8::BMS1::BMS_Current[A]": "배터리전류[A]",
    "Woosu_MCU_r2_20260624::MCU2_to_VCU_H::mcu2_MT_Speed_Rt_H[rpm]": "HSG회전수[rpm]",
    "Woosu_MCU_r2_20260624::MCU2_to_VCU_H::mcu2_MT_Tq_Rt_H[N.m]": "HSG충전토크[Nm]",
    "TorresHybird_ECAN_r8::BMS4::BMS_BattTemp[deg C.]": "배터리온도[°C]",
    "Woosu_MCU_r2_20260624::MCU4_to_VCU::mcu4_MT_Temp[°C]": "모터온도[°C]",
    "Woosu_MCU_r2_20260624::MCU4_to_VCU_H::mcu4_MT_Temp_H[°C]": "HGS온도[°C]",
    "Woosu_MCU_r2_20260624::MCU4_to_VCU::mcu4_Estimated_IGBT_ChipTemp[°C]": "인버터온도[°C]",
    "Debug_Mix360V_r2::PTO_DBGd695h::VfSigP_T_WaterTemp_A70": "전동화냉각수온도[°C]",
    "TorresHybird_ECAN_r8::BMS5::BMS_Fault": "BMS폴트",
    "YF_Ccan_r3::V_YFc_MCU2::CF_Mcu_Flt": "MCU폴트",
    "YF_Ccan_r3::V_YFc_MCU2::CF_Gcu_Flt": "GCU폴트",
    "Debug_Mix360V_r2::PTO_DBGd696h::V_UI01_MotorError": "UI 모터에러",
    "Debug_Mix360V_r2::PTO_DBGd694h::V_UI1A_ChargingError": "UI 충전에러",
    "전력[W]": "전력[W]",
    "전력량[Wh]": "전력량[Wh]",
}

CSV_RENAME_MAP: dict[str, str] = dict(_BUILTIN_CSV_RENAME_MAP)

CALC_POWER_COL = "전력[W]"
CALC_ENERGY_COL = "전력량[Wh]"


def _find_matching_column(columns: list[str], preferred_exact: tuple[str, ...], preferred_base: tuple[str, ...]) -> str | None:
    """DataFrame 컬럼 목록에서 우선순위(정확 일치 → 순수 시그널명 일치)로 대상 컬럼을 찾습니다."""
    lower_map = {str(c).strip().lower(): c for c in columns}
    for key in preferred_exact:
        found = lower_map.get(key.lower())
        if found is not None:
            return found
    base_map: dict[str, str] = {}
    for c in columns:
        b = _extract_signal_basename(c).lower()
        if b and b not in base_map:
            base_map[b] = c
    for key in preferred_base:
        found = base_map.get(key.lower())
        if found is not None:
            return found
    return None


def _append_power_energy_columns(df: pd.DataFrame) -> tuple[pd.DataFrame, bool]:
    """BLF→CSV 변환 DataFrame에 전력[W] = 전압(V)×전류(A) 및 전력량[Wh] = ∑전력(W)×시간(h) 컬럼을 추가합니다."""
    if df is None or df.empty:
        return df, False
    cols = list(df.columns)
    volt_col = _find_matching_column(
        cols,
        preferred_exact=("배터리전압[V]", "TorresHybird_ECAN_r8::BMS1::BMS_Volt[V]"),
        preferred_base=("bms_volt", "battvolt", "packvolt", "bms_packvolt", "dcbusvolt", "vf_canin_dcvolt"),
    )
    curr_col = _find_matching_column(
        cols,
        preferred_exact=("배터리전류[A]", "TorresHybird_ECAN_r8::BMS1::BMS_Current[A]"),
        preferred_base=("bms_current", "battcurr", "packcurr", "bms_packcurr", "dcbuscurr", "vf_canin_dccurr"),
    )
    if not volt_col or not curr_col:
        return df, False

    v_ser = pd.to_numeric(df[volt_col], errors="coerce").ffill()
    i_ser = pd.to_numeric(df[curr_col], errors="coerce").ffill()
    power_w = (v_ser * i_ser).round(2)

    time_col = "Time_s" if "Time_s" in df.columns else detect_time_column(cols)
    t_s = pd.to_numeric(df[time_col], errors="coerce").fillna(0.0)
    dt_h = t_s.diff().fillna(0.0).clip(lower=0.0) / 3600.0
    energy_wh = (power_w.fillna(0.0) * dt_h).cumsum().round(4)

    df[CALC_POWER_COL] = power_w
    df[CALC_ENERGY_COL] = energy_wh

    # 공식 매핑 컬럼들 바로 뒤(30·31번 위치)에 배치
    ordered_existing = [c for c in df.columns if c not in (CALC_POWER_COL, CALC_ENERGY_COL)]
    mapped_display_set = {v.strip().lower() for v in CSV_RENAME_MAP.values()}
    insert_at = 1
    for idx, col in enumerate(ordered_existing):
        if idx == 0:
            continue
        prio = get_csv_rename_priority(col)
        if str(col).strip().lower() in mapped_display_set or (prio is not None and prio < 1_000_000):
            insert_at = idx + 1
    new_order = ordered_existing[:insert_at] + [CALC_POWER_COL, CALC_ENERGY_COL] + ordered_existing[insert_at:]
    return df[new_order], True


def _extract_signal_basename(col: str) -> str:
    """DBC::MSG::Signal[unit] 형식에서 순수 시그널명만 추출합니다."""
    s = str(col).strip()
    if "::" in s:
        s = s.rsplit("::", 1)[-1].strip()
    s = re.sub(r"\[[^\]]*\]$", "", s).strip()
    s = re.sub(r"\.\d+$", "", s).strip()
    return s


_CSV_RENAME_EXACT_LOWER: dict[str, str] = {}
_CSV_RENAME_SIGNAL_LOWER: dict[str, str] = {}
_CSV_RENAME_ORDER_EXACT_LOWER: dict[str, int] = {}
_CSV_RENAME_ORDER_SIGNAL_LOWER: dict[str, int] = {}


def _rebuild_csv_rename_indexes():
    _CSV_RENAME_EXACT_LOWER.clear()
    _CSV_RENAME_SIGNAL_LOWER.clear()
    _CSV_RENAME_ORDER_EXACT_LOWER.clear()
    _CSV_RENAME_ORDER_SIGNAL_LOWER.clear()
    for idx, (k, v) in enumerate(CSV_RENAME_MAP.items()):
        kl = k.strip().lower()
        bl = _extract_signal_basename(k).lower()
        _CSV_RENAME_EXACT_LOWER[kl] = v
        if bl:
            _CSV_RENAME_SIGNAL_LOWER[bl] = v
        _CSV_RENAME_ORDER_EXACT_LOWER[kl] = idx
        if bl and bl not in _CSV_RENAME_ORDER_SIGNAL_LOWER:
            _CSV_RENAME_ORDER_SIGNAL_LOWER[bl] = idx


def find_csv_rename_excel() -> str | None:
    """실행 폴더, 상위 폴더, 하위 VehicleDB_Analyzer 폴더에서 'CSV 항목 이름 변경.xlsx' 경로를 탐색합니다."""
    candidates = []
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        candidates.extend([exe_dir, os.path.join(exe_dir, "VehicleDB_Analyzer"), os.path.dirname(exe_dir)])
    script_dir = os.path.dirname(os.path.abspath(__file__))
    cwd = os.getcwd()
    candidates.extend([
        script_dir,
        os.path.join(script_dir, "VehicleDB_Analyzer"),
        os.path.dirname(script_dir),
        cwd,
        os.path.join(cwd, "VehicleDB_Analyzer"),
    ])
    seen = set()
    for d in candidates:
        if not d:
            continue
        nd = os.path.normcase(os.path.abspath(d))
        if nd in seen:
            continue
        seen.add(nd)
        p = os.path.join(d, "CSV 항목 이름 변경.xlsx")
        if os.path.isfile(p):
            return p
    return None


def refresh_csv_rename_map() -> str | None:
    """'CSV 항목 이름 변경.xlsx'가 존재하면 입력된 모든 항목을 읽어 CSV_RENAME_MAP과 인덱스를 최신화합니다."""
    merged: dict[str, str] = dict(_BUILTIN_CSV_RENAME_MAP)
    xlsx_path = find_csv_rename_excel()
    if xlsx_path:
        try:
            wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
            excel_entries: dict[str, str] = {}
            for ws in wb.worksheets:
                orig_col_idx = None
                new_col_idx = None
                for row in ws.iter_rows(values_only=True):
                    vals = [str(v).strip() if v is not None else "" for v in row]
                    if orig_col_idx is None or new_col_idx is None:
                        for ci, cell_txt in enumerate(vals):
                            if cell_txt in ("기존", "원본", "기존명", "원본명", "시그널명", "컬럼명"):
                                orig_col_idx = ci
                            elif cell_txt in ("변경", "변경명", "한글명", "표시명"):
                                new_col_idx = ci
                        continue
                    if orig_col_idx >= len(vals) or new_col_idx >= len(vals):
                        continue
                    orig_name = vals[orig_col_idx]
                    new_name = vals[new_col_idx]
                    if not orig_name or not new_name:
                        continue
                    if orig_name.startswith(("■", "▣")) or new_name.startswith(("■", "▣")):
                        continue
                    excel_entries[orig_name] = new_name
            wb.close()
            if excel_entries:
                # 엑셀에 입력된 항목을 우선 순서대로 배치하고, 내장 매핑 중 엑셀에 없는 항목은 뒤에 보존
                ordered: dict[str, str] = {}
                for k, v in excel_entries.items():
                    ordered[k] = v
                for k, v in _BUILTIN_CSV_RENAME_MAP.items():
                    if k not in ordered and _extract_signal_basename(k).lower() not in {
                        _extract_signal_basename(ek).lower() for ek in ordered
                    }:
                        ordered[k] = v
                merged = ordered
        except Exception:
            pass

    CSV_RENAME_MAP.clear()
    CSV_RENAME_MAP.update(merged)
    _rebuild_csv_rename_indexes()
    return xlsx_path


def get_default_core_signals() -> list[str]:
    """★기본핵심항목에 포함될 전체 시그널 목록('CSV 항목 이름 변경.xlsx' 전 항목)을 반환합니다."""
    out: list[str] = []
    seen_low: set[str] = set()
    for s in list(CSV_RENAME_MAP.keys()) + list(DEFAULT_CORE_SIGNALS):
        sl = s.strip().lower()
        bl = _extract_signal_basename(s).lower()
        if sl in seen_low or (bl and bl in seen_low):
            continue
        out.append(s)
        seen_low.add(sl)
        if bl:
            seen_low.add(bl)
    return out


def is_default_core_signal(col: str) -> bool:
    """해당 CSV 컬럼이 ★기본핵심항목('CSV 항목 이름 변경.xlsx' 전 항목 포함)에 속하는지 판정합니다."""
    raw = str(col).strip()
    if not raw:
        return False
    low = raw.lower()
    base_low = _extract_signal_basename(raw).lower()
    if low in _CSV_RENAME_EXACT_LOWER or (base_low and base_low in _CSV_RENAME_SIGNAL_LOWER):
        return True
    for s in DEFAULT_CORE_SIGNALS:
        if raw == s or base_low == s.lower():
            return True
    return False


refresh_csv_rename_map()


def get_csv_rename_priority(raw_name: str) -> int | None:
    """29개 공식 한글 번역 항목이면 0~28 우선순위를 반환하고, 아니면 None을 반환합니다."""
    raw = str(raw_name).strip()
    if not raw:
        return None
    low = raw.lower()
    if low in _CSV_RENAME_ORDER_EXACT_LOWER:
        return _CSV_RENAME_ORDER_EXACT_LOWER[low]
    base_low = _extract_signal_basename(raw).lower()
    if base_low in _CSV_RENAME_ORDER_SIGNAL_LOWER:
        return _CSV_RENAME_ORDER_SIGNAL_LOWER[base_low]
    return None


def sort_columns_with_priority(cols: list[str]) -> list[str]:
    """29개 한글 번역 항목을 지정 순서(1~29)대로 맨 위에 배치하고, 나머지는 기존 순서를 유지합니다."""
    indexed = list(enumerate(cols))

    def _key(pair: tuple[int, str]):
        orig_idx, col = pair
        prio = get_csv_rename_priority(col)
        if prio is not None:
            return (0, prio, orig_idx)
        return (1, orig_idx, orig_idx)

    indexed.sort(key=_key)
    return [col for _, col in indexed]


def resolve_csv_rename(raw_name: str) -> str:
    """CSV 이름 변경 매핑(하드코딩)에 일치하면 한글 번역명을 반환하고, 없으면 기존 이름 그대로 반환합니다."""
    raw = str(raw_name).strip()
    if not raw:
        return raw_name
    if raw in CSV_RENAME_MAP:
        return CSV_RENAME_MAP[raw]
    low = raw.lower()
    if low in _CSV_RENAME_EXACT_LOWER:
        return _CSV_RENAME_EXACT_LOWER[low]
    base_low = _extract_signal_basename(raw).lower()
    if base_low in _CSV_RENAME_SIGNAL_LOWER:
        return _CSV_RENAME_SIGNAL_LOWER[base_low]
    return raw_name


def get_signal_meta(
    raw_name: str,
    color_idx: int,
    display_name: str | None = None,
    dbc_unit: str = "",
) -> tuple[str, str, int, str]:
    """시그널의 (표시명, 엑셀 서식, 반올림 자릿수, 16진수 색상)을 반환합니다.

    표시명은 사용자 지정명 -> 하드코딩된 CSV 이름 변경 매핑 -> 기존 컬럼명 그대로 순으로 결정됩니다.
    """
    disp = display_name if display_name else resolve_csv_rename(raw_name)
    base_sig = _extract_signal_basename(raw_name)
    if raw_name in KNOWN_SIGNALS:
        _, num_fmt, rnd, color = KNOWN_SIGNALS[raw_name]
        return (disp, num_fmt, rnd, color)
    if raw_name.lower() in _KNOWN_SIGNALS_LOWER:
        _, num_fmt, rnd, color = _KNOWN_SIGNALS_LOWER[raw_name.lower()]
        return (disp, num_fmt, rnd, color)
    if base_sig in KNOWN_SIGNALS:
        _, num_fmt, rnd, color = KNOWN_SIGNALS[base_sig]
        return (disp, num_fmt, rnd, color)
    if base_sig.lower() in _KNOWN_SIGNALS_LOWER:
        _, num_fmt, rnd, color = _KNOWN_SIGNALS_LOWER[base_sig.lower()]
        return (disp, num_fmt, rnd, color)
    color = CHART_PALETTE[color_idx % len(CHART_PALETTE)]
    return (disp, "0.00", 2, color)


def compute_tick_skip(row_count: int) -> int:
    """데이터 행 수에 맞춰 엑셀 차트 X축 눈금 간격을 보기 좋게 계산합니다."""
    if row_count <= 15:
        return 1
    raw_step = max(1, row_count // 12)
    nice_steps = [1, 2, 5, 10, 15, 20, 30, 60, 120, 180, 300, 600, 900, 1200, 1800, 3600]
    for step in nice_steps:
        if raw_step <= step:
            return step
    return ((raw_step + 599) // 600) * 600


def make_dashed_gridlines() -> ChartLines:
    """엑셀 차트용 연한 회색 점선 눈금선 객체를 생성합니다."""
    return ChartLines(
        spPr=GraphicalProperties(
            ln=LineProperties(solidFill="D1D5DB", prstDash="dash", w=6350)
        )
    )


def make_styled_axis_title(text: str, color_hex: str, bold: bool = True, size_pt: int = 10) -> Title:
    """엑셀 차트 축 제목을 지정 색상·굵은 글꼴로 생성합니다."""
    font_ref = DrawingFont(typeface="Malgun Gothic")
    cp = CharacterProperties(
        b=bold,
        sz=int(size_pt * 100),
        solidFill=color_hex,
        latin=font_ref,
        ea=font_ref,
    )
    run = RegularTextRun(t=str(text), rPr=cp)
    para = Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[run])
    title = Title()
    title.overlay = False
    title.tx.rich = RichText(p=[para])
    return title


def make_axis_tick_text_props(color_hex: str, bold: bool = True, size_pt: int = 9) -> RichText:
    """엑셀 차트 축 눈금 글꼴 색상·굵기를 설정합니다."""
    font_ref = DrawingFont(typeface="Malgun Gothic")
    cp = CharacterProperties(
        b=bold,
        sz=int(size_pt * 100),
        solidFill=color_hex,
        latin=font_ref,
        ea=font_ref,
    )
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp))])


def open_path_in_os(path: str):
    """OS 기본 프로그램으로 파일 또는 폴더를 엽니다."""
    if sys.platform.startswith("win"):
        os.startfile(path)
    elif sys.platform == "darwin":
        import subprocess
        subprocess.Popen(["open", path])
    else:
        import subprocess
        subprocess.Popen(["xdg-open", path])


# =============================================================================
# 백그라운드 작업 스레드
# =============================================================================
def _natural_sort_key(path: str):
    """파일명 내 숫자를 자연 정렬(예: log_2.vsb < log_10.vsb)하기 위한 정렬 키."""
    name = os.path.basename(path).lower()
    return [int(tok) if tok.isdigit() else tok for tok in re.split(r"(\d+)", name)]


def _find_files_in_dir(folder: str, ext: str) -> list[str]:
    """지정 폴더 안의 특정 확장자 파일들을 자연 정렬 순서로 반환합니다."""
    if not folder or not os.path.isdir(folder):
        return []
    target_ext = ext.lower()
    found: list[str] = []
    for entry in os.listdir(folder):
        full_path = os.path.join(folder, entry)
        if os.path.isfile(full_path) and entry.lower().endswith(target_ext):
            found.append(os.path.abspath(full_path))
    return sorted(found, key=_natural_sort_key)


def _find_vsb_files_in_dir(folder: str) -> list[str]:
    """지정 폴더 안의 모든 .vsb 파일을 자연 정렬 순서로 반환합니다."""
    return _find_files_in_dir(folder, ".vsb")


def _find_blf_files_in_dir(folder: str) -> list[str]:
    """지정 폴더 안의 모든 .blf 파일을 자연 정렬 순서로 반환합니다."""
    return _find_files_in_dir(folder, ".blf")


def _find_csv_files_in_dir(folder: str) -> list[str]:
    """지정 폴더 안의 모든 .csv 파일을 자연 정렬 순서로 반환합니다."""
    return _find_files_in_dir(folder, ".csv")


def _next_merged_vsb_path(first_path: str) -> str:
    """병합 기본 출력 경로를 생성합니다: <첫번째파일>_merged1.vsb, _merged2.vsb ..."""
    abs_first = os.path.abspath(first_path)
    d = os.path.dirname(abs_first)
    raw_stem = os.path.splitext(os.path.basename(abs_first))[0]
    base_stem = re.sub(r"_merged_?\d*$", "", raw_stem, flags=re.IGNORECASE) or raw_stem

    max_idx = 0
    if os.path.isdir(d):
        for fname in os.listdir(d):
            m = re.search(r"_merged(\d+)\.vsb$", fname, flags=re.IGNORECASE)
            if m:
                max_idx = max(max_idx, int(m.group(1)))

    idx = max_idx + 1
    cand = os.path.join(d, f"{base_stem}_merged{idx}.vsb")
    while os.path.exists(cand):
        idx += 1
        cand = os.path.join(d, f"{base_stem}_merged{idx}.vsb")
    return cand


class VSBMergeWorker(QThread):
    progress = pyqtSignal(str, int)
    log_msg = pyqtSignal(str)
    finished_ok = pyqtSignal(str, int, int, float)  # out_vsb, total_msgs, file_count, out_mb
    failed = pyqtSignal(str)

    def __init__(self, vsb_paths: list[str], out_vsb: str):
        super().__init__()
        self.vsb_paths = [os.path.abspath(p) for p in vsb_paths]
        self.out_vsb = os.path.abspath(out_vsb)

    def run(self):
        whandle = None
        rhandle = None
        buf = None
        succeeded = False
        try:
            if not HAS_VSB_LIB:
                raise RuntimeError(
                    "ICS-VSBIO 패키지가 설치되어 있지 않습니다.\n"
                    "터미널에서 'pip install ICS-VSBIO'를 실행해 주세요."
                )
            if len(self.vsb_paths) < 2:
                raise RuntimeError("병합할 VSB 파일을 2개 이상 선택해 주세요.")

            out_norm = os.path.normcase(self.out_vsb)
            for p in self.vsb_paths:
                if not os.path.isfile(p):
                    raise RuntimeError(f"VSB 파일을 찾을 수 없습니다: {p}")
                if os.path.normcase(p) == out_norm:
                    raise RuntimeError("저장 파일 경로는 원본 입력 VSB 파일과 달라야 합니다.")

            out_dir = os.path.dirname(self.out_vsb)
            if out_dir and not os.path.isdir(out_dir):
                os.makedirs(out_dir, exist_ok=True)

            file_sizes = [max(1, os.path.getsize(p)) for p in self.vsb_paths]
            total_bytes = sum(file_sizes)
            total_mb = total_bytes / 1024 / 1024

            self.progress.emit(f"VSB 파일 병합 준비 중... (총 {len(self.vsb_paths)}개)", 1)
            self.log_msg.emit(
                f"\n[VSB 파일 병합 시작] {len(self.vsb_paths)}개 파일 (총 {total_mb:.2f} MB) → {os.path.basename(self.out_vsb)}"
            )

            whandle = _vsbio.WriteVSBW(self.out_vsb)
            if not whandle:
                raise RuntimeError(f"출력 VSB 파일을 생성할 수 없습니다: {self.out_vsb}")

            buf_size = 64
            buf = _vsbio.VSBIOMalloc(buf_size)

            total_written = 0
            done_bytes = 0
            last_pct = -1

            for idx, src_path in enumerate(self.vsb_paths, start=1):
                src_name = os.path.basename(src_path)
                src_bytes = file_sizes[idx - 1]
                self.log_msg.emit(f"  [{idx}/{len(self.vsb_paths)}] 읽는 중: {src_name} ({src_bytes / 1024 / 1024:.2f} MB)")

                rhandle = _vsbio.ReadVSBW(src_path)
                if not rhandle:
                    raise RuntimeError(f"VSB 파일을 열 수 없습니다: {src_path}")

                file_written = 0
                while True:
                    state, size = _vsbio.ReadNextMessage(rhandle, buf, buf_size)
                    if state == _vsbio.eEndOfFile:
                        break
                    if state == _vsbio.eBufferTooSmall:
                        _vsbio.VSBIOFree(buf)
                        buf_size = max(int(size), buf_size * 2)
                        buf = _vsbio.VSBIOMalloc(buf_size)
                        continue
                    if state == _vsbio.eError:
                        err_txt = _vsbio.GetErrorMessage(rhandle) or "VSB 메시지 읽기 오류"
                        raise RuntimeError(f"VSB 읽기 실패 ({src_name}): {err_txt}")
                    if state != _vsbio.eSuccess:
                        continue

                    if not _vsbio.WriteMessage(whandle, buf, size):
                        raise RuntimeError(f"VSB 쓰기 실패 ({src_name}, {file_written + 1:,}번째 메시지)")

                    file_written += 1
                    total_written += 1

                    if file_written % 10_000 == 0:
                        file_pct = max(0, min(100, int(_vsbio.GetProgress(rhandle))))
                        overall = int(((done_bytes + src_bytes * (file_pct / 100.0)) / total_bytes) * 98)
                        overall = max(1, min(98, overall))
                        if overall != last_pct:
                            last_pct = overall
                            self.progress.emit(
                                f"VSB 병합 중 ({idx}/{len(self.vsb_paths)}: {src_name})... {total_written:,} 프레임 ({overall}%)",
                                overall,
                            )

                _vsbio.ReadClose(rhandle)
                rhandle = None
                done_bytes += src_bytes
                self.log_msg.emit(f"       → {file_written:,} 프레임 병합 완료")

            if total_written == 0:
                raise RuntimeError("선택한 VSB 파일들에서 병합할 메시지가 발견되지 않았습니다.")

            _vsbio.WriteClose(whandle)
            whandle = None
            succeeded = True

            out_mb = os.path.getsize(self.out_vsb) / 1024 / 1024
            self.log_msg.emit(f"  => VSB 병합 저장 완료: {self.out_vsb}")
            self.log_msg.emit(
                f"     (총 {len(self.vsb_paths)}개 파일, {total_written:,} 프레임, {out_mb:.2f} MB)"
            )
            self.progress.emit("VSB 파일 병합 완료! 1단계 VSB 칸에 병합 파일이 자동 입력되었습니다.", 100)
            self.finished_ok.emit(self.out_vsb, total_written, len(self.vsb_paths), out_mb)
        except Exception as e:
            self.failed.emit(str(e))
        finally:
            if rhandle is not None:
                try:
                    _vsbio.ReadClose(rhandle)
                except Exception:
                    pass
            if whandle is not None:
                try:
                    _vsbio.WriteClose(whandle)
                except Exception:
                    pass
            if buf is not None:
                try:
                    _vsbio.VSBIOFree(buf)
                except Exception:
                    pass
            if not succeeded and os.path.isfile(self.out_vsb):
                try:
                    os.remove(self.out_vsb)
                except Exception:
                    pass


class VSBMergeDialog(QDialog):
    """여러 .vsb 파일의 병합 순서와 출력 파일명을 지정하는 대화상자."""

    def __init__(self, initial_files: list[str], start_dir: str, parent=None):
        super().__init__(parent)
        self.setWindowTitle("VSB 파일 병합")
        self.resize(680, 420)
        self._start_dir = start_dir
        self._out_edited = False

        lay = QVBoxLayout(self)
        lay.setSpacing(10)

        lbl_info = QLabel("병합할 .vsb 파일 목록과 순서를 확인하세요. 위에서 아래 순서대로 하나의 .vsb 파일로 합쳐집니다.")
        lbl_info.setWordWrap(True)
        lbl_info.setStyleSheet("color: #334155;")
        lay.addWidget(lbl_info)

        mid = QHBoxLayout()
        self.list_files = QListWidget()
        self.list_files.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        mid.addWidget(self.list_files, 1)

        btn_col = QVBoxLayout()
        btn_col.setSpacing(6)
        self.btn_add = QPushButton("파일 추가...")
        self.btn_add.clicked.connect(self._add_files)
        self.btn_remove = QPushButton("선택 삭제")
        self.btn_remove.clicked.connect(self._remove_selected)
        self.btn_up = QPushButton("▲ 위로")
        self.btn_up.clicked.connect(lambda: self._move_item(-1))
        self.btn_down = QPushButton("▼ 아래로")
        self.btn_down.clicked.connect(lambda: self._move_item(1))
        self.btn_sort = QPushButton("이름순 정렬")
        self.btn_sort.clicked.connect(self._sort_files)

        for b in (self.btn_add, self.btn_remove, self.btn_up, self.btn_down, self.btn_sort):
            b.setMinimumWidth(98)
            btn_col.addWidget(b)
        btn_col.addStretch()
        mid.addLayout(btn_col)
        lay.addLayout(mid, 1)

        self.lbl_summary = QLabel("선택된 파일: 0개")
        self.lbl_summary.setStyleSheet("color: #1D4ED8; font-weight: bold;")
        lay.addWidget(self.lbl_summary)

        out_row = QHBoxLayout()
        out_row.addWidget(QLabel("저장 파일:"))
        self.ed_out = QLineEdit()
        self.ed_out.setPlaceholderText("병합된 .vsb 파일 저장 경로...")
        self.ed_out.textEdited.connect(self._on_out_edited)
        out_row.addWidget(self.ed_out, 1)
        self.btn_out_browse = QPushButton("위치 변경...")
        self.btn_out_browse.clicked.connect(self._browse_output)
        out_row.addWidget(self.btn_out_browse)
        lay.addLayout(out_row)

        act_row = QHBoxLayout()
        act_row.addStretch()
        self.btn_cancel = QPushButton("취소")
        self.btn_cancel.clicked.connect(self.reject)
        self.btn_ok = QPushButton("병합 실행")
        self.btn_ok.setObjectName("primaryBlue")
        self.btn_ok.setMinimumWidth(120)
        self.btn_ok.clicked.connect(self._on_accept)
        act_row.addWidget(self.btn_cancel)
        act_row.addWidget(self.btn_ok)
        lay.addLayout(act_row)

        self._append_paths(initial_files)

    def _on_out_edited(self, _text: str):
        self._out_edited = True

    def _default_output_path(self, first_path: str) -> str:
        return _next_merged_vsb_path(first_path)

    def _existing_paths(self) -> list[str]:
        return [str(self.list_files.item(i).data(Qt.ItemDataRole.UserRole)) for i in range(self.list_files.count())]

    def _refresh_list_display(self):
        paths = self._existing_paths()
        total_mb = 0.0
        for i, p in enumerate(paths):
            sz_mb = (os.path.getsize(p) / 1024 / 1024) if os.path.isfile(p) else 0.0
            total_mb += sz_mb
            item = self.list_files.item(i)
            item.setText(f"{i + 1}. {os.path.basename(p)}   ({sz_mb:.2f} MB)")
            item.setToolTip(p)
        self.lbl_summary.setText(f"선택된 파일: {len(paths)}개  |  예상 합계 용량: {total_mb:.2f} MB")
        if paths and not self._out_edited:
            self.ed_out.setText(self._default_output_path(paths[0]))
        elif not paths and not self._out_edited:
            self.ed_out.clear()

    def _append_paths(self, new_paths: list[str]):
        seen = {os.path.normcase(os.path.abspath(p)) for p in self._existing_paths()}
        for p in new_paths:
            ap = os.path.abspath(p)
            norm = os.path.normcase(ap)
            if norm in seen or not os.path.isfile(ap):
                continue
            seen.add(norm)
            it = QListWidgetItem()
            it.setData(Qt.ItemDataRole.UserRole, ap)
            self.list_files.addItem(it)
            self._start_dir = os.path.dirname(ap)
        self._refresh_list_display()

    def _add_files(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, "추가할 VSB 파일 선택", self._start_dir, "Vehicle Spy VSB 파일 (*.vsb);;모든 파일 (*.*)"
        )
        if files:
            self._append_paths(sorted(files, key=_natural_sort_key))

    def _remove_selected(self):
        rows = sorted({self.list_files.row(it) for it in self.list_files.selectedItems()}, reverse=True)
        for r in rows:
            self.list_files.takeItem(r)
        self._refresh_list_display()

    def _move_item(self, delta: int):
        row = self.list_files.currentRow()
        if row < 0:
            return
        target = row + delta
        if target < 0 or target >= self.list_files.count():
            return
        it = self.list_files.takeItem(row)
        self.list_files.insertItem(target, it)
        self.list_files.setCurrentRow(target)
        self._refresh_list_display()

    def _sort_files(self):
        paths = sorted(self._existing_paths(), key=_natural_sort_key)
        self.list_files.clear()
        for p in paths:
            it = QListWidgetItem()
            it.setData(Qt.ItemDataRole.UserRole, p)
            self.list_files.addItem(it)
        self._refresh_list_display()

    def _browse_output(self):
        cur = self.ed_out.text().strip() or self._start_dir
        p, _ = QFileDialog.getSaveFileName(self, "병합된 VSB 파일 저장 위치", cur, "Vehicle Spy VSB 파일 (*.vsb)")
        if p:
            if not p.lower().endswith(".vsb"):
                p += ".vsb"
            self._out_edited = True
            self.ed_out.setText(os.path.abspath(p))

    def _on_accept(self):
        paths = self._existing_paths()
        if len(paths) < 2:
            QMessageBox.warning(self, "파일 개수 확인", "병합할 .vsb 파일을 2개 이상 추가해 주세요.")
            return
        out_path = self.ed_out.text().strip()
        if not out_path:
            QMessageBox.warning(self, "저장 경로 확인", "병합 결과를 저장할 .vsb 파일 경로를 지정해 주세요.")
            return
        if not out_path.lower().endswith(".vsb"):
            out_path += ".vsb"
            self.ed_out.setText(out_path)
        out_abs = os.path.abspath(out_path)
        input_norms = {os.path.normcase(os.path.abspath(p)) for p in paths}
        if os.path.normcase(out_abs) in input_norms:
            QMessageBox.warning(
                self,
                "저장 경로 오류",
                "저장 파일 경로가 입력 파일 중 하나와 동일합니다.\n다른 파일 이름으로 지정해 주세요.",
            )
            return
        if os.path.exists(out_abs):
            ans = QMessageBox.question(
                self,
                "덮어쓰기 확인",
                f"이미 같은 이름의 파일이 존재합니다.\n덮어쓰시겠습니까?\n\n{out_abs}",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if ans != QMessageBox.StandardButton.Yes:
                return
        self.ed_out.setText(out_abs)
        self.accept()

    def get_result(self) -> tuple[list[str], str]:
        return self._existing_paths(), self.ed_out.text().strip()


def _sanitize_preset_filename(name: str) -> str:
    """Windows 파일명 금지 문자를 정리해 안전한 프리셋 파일 스템을 반환합니다."""
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", name.strip())
    return cleaned.strip(" .")


class CorePresetDialog(QDialog):
    """CSV 채널을 선택하고 루트 '핵심항목' 폴더에 프리셋으로 저장·불러오기·실행하는 대화상자."""

    BUILTIN_KEY = "__BUILTIN_DEFAULT__"

    def __init__(
        self,
        presets_dir: str,
        csv_columns: list[str],
        label_map: dict[str, str],
        initial_selected: list[str],
        parent=None,
    ):
        super().__init__(parent)
        self.setWindowTitle("핵심 항목 선택 및 목록 관리")
        self.resize(840, 580)
        self.setMinimumSize(720, 480)

        self.presets_dir = presets_dir
        os.makedirs(self.presets_dir, exist_ok=True)
        self.csv_columns = list(csv_columns)
        self.label_map = dict(label_map)
        self._col_lower_map = {c.lower(): c for c in self.csv_columns}
        self._col_basename_map: dict[str, list[str]] = {}
        for c in self.csv_columns:
            bl = _extract_signal_basename(c).lower()
            if bl:
                self._col_basename_map.setdefault(bl, []).append(c)
        self._updating_channels = False
        self.run_after_apply = False
        self.selected_preset_name = ""

        lay = QVBoxLayout(self)
        lay.setSpacing(10)

        # 상단 안내
        top_row = QHBoxLayout()
        lbl_desc = QLabel(
            f"CSV 채널을 선택해 임의의 이름으로 저장하면 루트 폴더({self.presets_dir})에 보관되어 다음에도 쉽게 불러 실행할 수 있습니다."
        )
        lbl_desc.setWordWrap(True)
        lbl_desc.setStyleSheet("color: #334155;")
        top_row.addWidget(lbl_desc, 1)

        self.btn_open_dir = QPushButton("핵심항목 폴더 열기")
        self.btn_open_dir.clicked.connect(self._open_presets_dir)
        top_row.addWidget(self.btn_open_dir)
        lay.addLayout(top_row)

        # 중앙 2단 스플리터 (좌: 저장된 핵심 목록 / 우: 현재 CSV 채널 목록)
        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setHandleWidth(6)

        # --- 좌측: 저장된 핵심 목록 ---
        left_box = QGroupBox(" 저장된 핵심 목록 (클릭: 불러오기 · 더블클릭: 즉시 적용) ")
        l_lay = QVBoxLayout(left_box)
        l_lay.setSpacing(6)

        self.list_presets = QListWidget()
        self.list_presets.itemClicked.connect(self._on_preset_clicked)
        self.list_presets.itemDoubleClicked.connect(self._on_preset_double_clicked)
        l_lay.addWidget(self.list_presets, 1)

        pbtn_row = QHBoxLayout()
        pbtn_row.setSpacing(6)
        self.btn_load_preset = QPushButton("불러오기")
        self.btn_load_preset.clicked.connect(self._apply_current_preset_to_channels)
        self.btn_rename_preset = QPushButton("이름 변경")
        self.btn_rename_preset.clicked.connect(self._rename_selected_preset)
        self.btn_del_preset = QPushButton("삭제")
        self.btn_del_preset.clicked.connect(self._delete_selected_preset)
        pbtn_row.addWidget(self.btn_load_preset)
        pbtn_row.addWidget(self.btn_rename_preset)
        pbtn_row.addWidget(self.btn_del_preset)
        l_lay.addLayout(pbtn_row)

        splitter.addWidget(left_box)

        # --- 우측: 현재 CSV 채널 목록 ---
        right_box = QGroupBox(f" 생성된 CSV 채널 목록 (총 {len(self.csv_columns)}개) ")
        r_lay = QVBoxLayout(right_box)
        r_lay.setSpacing(6)

        search_row = QHBoxLayout()
        self.ed_search = QLineEdit()
        self.ed_search.setPlaceholderText("채널명 / 한글명 검색...")
        self.ed_search.setClearButtonEnabled(True)
        self.ed_search.textChanged.connect(self._filter_channels)
        search_row.addWidget(self.ed_search, 1)
        self.lbl_count = QLabel("선택: 0개")
        self.lbl_count.setStyleSheet("color: #1D4ED8; font-weight: bold;")
        search_row.addWidget(self.lbl_count)
        r_lay.addLayout(search_row)

        ctrl_row = QHBoxLayout()
        ctrl_row.setSpacing(6)
        self.btn_chk_visible = QPushButton("전체 선택")
        self.btn_chk_visible.clicked.connect(lambda: self._set_visible_checked(True))
        self.btn_unchk_all = QPushButton("전체 해제")
        self.btn_unchk_all.clicked.connect(lambda: self._set_all_checked(False))
        self.chk_only_selected = QCheckBox("선택 항목만 보기")
        self.chk_only_selected.toggled.connect(lambda _: self._filter_channels())
        ctrl_row.addWidget(self.btn_chk_visible)
        ctrl_row.addWidget(self.btn_unchk_all)
        ctrl_row.addStretch()
        ctrl_row.addWidget(self.chk_only_selected)
        r_lay.addLayout(ctrl_row)

        self.list_channels = QListWidget()
        self.list_channels.itemChanged.connect(self._on_channel_changed)
        r_lay.addWidget(self.list_channels, 1)

        splitter.addWidget(right_box)
        splitter.setSizes([270, 530])
        lay.addWidget(splitter, 1)

        # 상태 안내 배너
        self.lbl_info = QLabel("원하는 채널을 체크한 뒤 아래에 이름을 입력해 저장하거나, 좌측에서 저장된 핵심 목록을 선택하세요.")
        self.lbl_info.setWordWrap(True)
        self.lbl_info.setStyleSheet(
            "background-color: #EFF6FF; color: #1E3A8A; border: 1px solid #BFDBFE; "
            "border-radius: 5px; padding: 6px 10px; font-size: 9pt;"
        )
        lay.addWidget(self.lbl_info)

        # 하단 1줄: 임의 이름으로 저장
        save_row = QHBoxLayout()
        save_row.setSpacing(8)
        save_row.addWidget(QLabel("목록 이름:"))
        self.ed_preset_name = QLineEdit()
        self.ed_preset_name.setPlaceholderText("저장할 핵심 목록 이름 입력 (예: 믹서트럭_HEV, 공회전_분석)...")
        save_row.addWidget(self.ed_preset_name, 1)
        self.btn_save_preset = QPushButton("선택 채널 핵심 목록으로 저장")
        self.btn_save_preset.setObjectName("primaryBlue")
        self.btn_save_preset.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_save_preset.clicked.connect(self._save_preset)
        save_row.addWidget(self.btn_save_preset)
        lay.addLayout(save_row)

        # 하단 2줄: 적용 / 바로 실행 / 취소
        act_row = QHBoxLayout()
        act_row.setSpacing(8)
        act_row.addStretch()
        self.btn_cancel = QPushButton("취소")
        self.btn_cancel.clicked.connect(self.reject)
        self.btn_apply = QPushButton("선택 항목 적용")
        self.btn_apply.setObjectName("primaryBlue")
        self.btn_apply.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_apply.setMinimumWidth(130)
        self.btn_apply.clicked.connect(lambda: self._accept_selection(run_now=False))
        self.btn_apply_run = QPushButton("적용 후 엑셀·그래프 바로 실행")
        self.btn_apply_run.setObjectName("primaryGreen")
        self.btn_apply_run.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_apply_run.setMinimumWidth(195)
        self.btn_apply_run.clicked.connect(lambda: self._accept_selection(run_now=True))
        act_row.addWidget(self.btn_cancel)
        act_row.addWidget(self.btn_apply)
        act_row.addWidget(self.btn_apply_run)
        lay.addLayout(act_row)

        self._populate_channels(initial_selected)
        self._reload_presets()

    # ---------- 채널 리스트 관리 ----------
    def _populate_channels(self, selected_cols: list[str]):
        sel_set = set(selected_cols)
        self._updating_channels = True
        self.list_channels.clear()
        for col in self.csv_columns:
            label = self.label_map.get(col, col)
            item = QListWidgetItem(label)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setData(Qt.ItemDataRole.UserRole, col)
            item.setCheckState(Qt.CheckState.Checked if col in sel_set else Qt.CheckState.Unchecked)
            self.list_channels.addItem(item)
        self._updating_channels = False
        self._update_channel_count()

    def _get_checked_channels(self) -> list[str]:
        res = []
        for i in range(self.list_channels.count()):
            it = self.list_channels.item(i)
            if it.checkState() == Qt.CheckState.Checked:
                res.append(str(it.data(Qt.ItemDataRole.UserRole)))
        return res

    def _on_channel_changed(self, _item: QListWidgetItem):
        if self._updating_channels:
            return
        self._update_channel_count()
        if self.chk_only_selected.isChecked():
            self._filter_channels()

    def _update_channel_count(self):
        cnt = len(self._get_checked_channels())
        self.lbl_count.setText(f"선택: {cnt} / {len(self.csv_columns)}개")

    def _filter_channels(self):
        q = self.ed_search.text().strip().lower()
        only_sel = self.chk_only_selected.isChecked()
        for i in range(self.list_channels.count()):
            it = self.list_channels.item(i)
            raw = str(it.data(Qt.ItemDataRole.UserRole) or "").lower()
            txt = it.text().lower()
            match_q = (not q) or (q in raw) or (q in txt)
            match_sel = (not only_sel) or (it.checkState() == Qt.CheckState.Checked)
            it.setHidden(not (match_q and match_sel))

    def _set_visible_checked(self, checked: bool):
        self._updating_channels = True
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        for i in range(self.list_channels.count()):
            it = self.list_channels.item(i)
            if not it.isHidden():
                it.setCheckState(state)
        self._updating_channels = False
        self._update_channel_count()
        if self.chk_only_selected.isChecked():
            self._filter_channels()

    def _set_all_checked(self, checked: bool):
        self._updating_channels = True
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        for i in range(self.list_channels.count()):
            self.list_channels.item(i).setCheckState(state)
        self._updating_channels = False
        self._update_channel_count()
        if self.chk_only_selected.isChecked():
            self._filter_channels()

    # ---------- 프리셋 파일 읽기/쓰기 ----------
    def _read_preset_file(self, path: str) -> tuple[str, list[str]]:
        stem = os.path.splitext(os.path.basename(path))[0]
        if path.lower().endswith(".json"):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict):
                    name = str(data.get("name") or stem).strip()
                    sigs = [str(s) for s in data.get("signals", []) if str(s).strip()]
                    return name, sigs
                if isinstance(data, list):
                    return stem, [str(s) for s in data if str(s).strip()]
            except Exception:
                return stem, []
        else:
            try:
                with open(path, "r", encoding="utf-8-sig") as f:
                    sigs = [ln.strip() for ln in f if ln.strip() and not ln.strip().startswith("#")]
                return stem, sigs
            except Exception:
                return stem, []
        return stem, []

    def _count_matched_signals(self, signals: list[str]) -> int:
        if not self.csv_columns:
            return len(signals)
        matched_set: set[str] = set()
        for s in signals:
            if s in self.csv_columns:
                matched_set.add(s)
            elif s.lower() in self._col_lower_map:
                matched_set.add(self._col_lower_map[s.lower()])
            else:
                bl = _extract_signal_basename(s).lower()
                if bl and bl in self._col_basename_map:
                    matched_set.update(self._col_basename_map[bl])
        return len(matched_set)

    def _reload_presets(self, select_path: str | None = None):
        os.makedirs(self.presets_dir, exist_ok=True)
        refresh_csv_rename_map()
        self.list_presets.clear()

        # 기본 내장 핵심 항목 ("CSV 항목 이름 변경.xlsx" 전 항목)
        builtin_sigs = get_default_core_signals()
        builtin_cnt = self._count_matched_signals(builtin_sigs)
        it_def = QListWidgetItem(f"★기본핵심항목 ({builtin_cnt}개)")
        it_def.setData(Qt.ItemDataRole.UserRole, {"kind": "builtin", "path": self.BUILTIN_KEY, "name": "★기본핵심항목", "signals": builtin_sigs})
        self.list_presets.addItem(it_def)

        # 루트 '핵심항목' 폴더의 저장된 목록 (.json, .txt)
        files = []
        for ext in ("*.json", "*.txt"):
            files.extend(glob.glob(os.path.join(self.presets_dir, ext)))
        files = sorted(set(files), key=_natural_sort_key)

        target_row = -1
        for fp in files:
            name, sigs = self._read_preset_file(fp)
            it = QListWidgetItem(f"• {name} ({len(sigs)}개)")
            it.setToolTip(fp)
            it.setData(Qt.ItemDataRole.UserRole, {"kind": "file", "path": fp, "name": name, "signals": sigs})
            self.list_presets.addItem(it)
            if select_path and os.path.normcase(os.path.abspath(fp)) == os.path.normcase(os.path.abspath(select_path)):
                target_row = self.list_presets.count() - 1

        if target_row >= 0:
            self.list_presets.setCurrentRow(target_row)

    def _apply_preset_item_to_channels(self, item: QListWidgetItem | None) -> bool:
        if item is None:
            return False
        meta = item.data(Qt.ItemDataRole.UserRole) or {}
        preset_name = str(meta.get("name", ""))
        signals = list(meta.get("signals", []))

        matched = []
        missing = []
        for s in signals:
            if s in self.csv_columns:
                matched.append(s)
            elif s.lower() in self._col_lower_map:
                matched.append(self._col_lower_map[s.lower()])
            else:
                bl = _extract_signal_basename(s).lower()
                if bl and bl in self._col_basename_map:
                    matched.extend(self._col_basename_map[bl])
                else:
                    missing.append(s)

        matched_set = set(matched)
        self._updating_channels = True
        for i in range(self.list_channels.count()):
            ch_it = self.list_channels.item(i)
            raw = str(ch_it.data(Qt.ItemDataRole.UserRole))
            ch_it.setCheckState(Qt.CheckState.Checked if raw in matched_set else Qt.CheckState.Unchecked)
        self._updating_channels = False

        self._update_channel_count()
        self._filter_channels()

        if meta.get("kind") == "file":
            self.ed_preset_name.setText(preset_name)
        self.selected_preset_name = preset_name

        if not matched:
            self.lbl_info.setText(
                f"'{preset_name}' 목록과 일치하는 채널이 현재 CSV에 없습니다. 원하는 채널을 직접 체크해 주세요."
            )
            return False
        if missing:
            miss_preview = ", ".join(missing[:4]) + (" 외" if len(missing) > 4 else "")
            self.lbl_info.setText(
                f"'{preset_name}' 불러옴 — 총 {len(signals)}개 중 {len(matched)}개 일치 (현재 CSV 미포함 {len(missing)}개: {miss_preview})"
            )
        else:
            self.lbl_info.setText(f"'{preset_name}' 불러옴 — {len(matched)}개 채널 모두 선택되었습니다.")
        return True

    def _on_preset_clicked(self, item: QListWidgetItem):
        self._apply_preset_item_to_channels(item)

    def _on_preset_double_clicked(self, item: QListWidgetItem):
        if self._apply_preset_item_to_channels(item):
            self._accept_selection(run_now=False)

    def _apply_current_preset_to_channels(self):
        it = self.list_presets.currentItem()
        if it is None:
            QMessageBox.information(self, "목록 선택", "불러올 핵심 목록을 좌측에서 선택해 주세요.")
            return
        self._apply_preset_item_to_channels(it)

    def _save_preset(self):
        chosen = self._get_checked_channels()
        if not chosen:
            QMessageBox.warning(self, "채널 미선택", "저장할 CSV 채널을 1개 이상 선택해 주세요.")
            return
        raw_name = self.ed_preset_name.text().strip()
        if not raw_name:
            QMessageBox.warning(self, "이름 입력", "저장할 핵심 목록 이름을 입력해 주세요.")
            self.ed_preset_name.setFocus()
            return
        safe_stem = _sanitize_preset_filename(raw_name)
        if not safe_stem:
            QMessageBox.warning(self, "이름 오류", "파일명으로 사용할 수 없는 문자만 포함되어 있습니다.")
            self.ed_preset_name.setFocus()
            return

        os.makedirs(self.presets_dir, exist_ok=True)
        out_path = os.path.join(self.presets_dir, f"{safe_stem}.json")
        if os.path.exists(out_path):
            ans = QMessageBox.question(
                self,
                "덮어쓰기 확인",
                f"'{raw_name}' 핵심 목록이 이미 존재합니다.\n현재 선택한 {len(chosen)}개 채널로 덮어쓰시겠습니까?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes,
            )
            if ans != QMessageBox.StandardButton.Yes:
                return

        payload = {
            "name": raw_name,
            "signals": chosen,
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        try:
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)
        except Exception as e:
            QMessageBox.critical(self, "저장 실패", f"핵심 목록 저장 중 오류가 발생했습니다:\n{e}")
            return

        self.selected_preset_name = raw_name
        self._reload_presets(select_path=out_path)
        self.lbl_info.setText(f"'{raw_name}' 핵심 목록 저장 완료 ({len(chosen)}개 채널) → {out_path}")

    def _rename_selected_preset(self):
        it = self.list_presets.currentItem()
        if it is None:
            return
        meta = it.data(Qt.ItemDataRole.UserRole) or {}
        if meta.get("kind") != "file":
            QMessageBox.information(self, "안내", "기본 핵심 항목은 이름을 변경할 수 없습니다.")
            return
        old_path = str(meta["path"])
        old_name = str(meta["name"])
        new_name, ok = QInputDialog.getText(self, "핵심 목록 이름 변경", "새 목록 이름:", text=old_name)
        if not ok or not new_name.strip():
            return
        new_name = new_name.strip()
        safe_stem = _sanitize_preset_filename(new_name)
        if not safe_stem:
            QMessageBox.warning(self, "이름 오류", "유효한 파일 이름을 입력해 주세요.")
            return
        new_path = os.path.join(self.presets_dir, f"{safe_stem}.json")
        if os.path.normcase(new_path) != os.path.normcase(old_path) and os.path.exists(new_path):
            QMessageBox.warning(self, "이름 중복", f"'{new_name}' 이름의 핵심 목록이 이미 존재합니다.")
            return
        _, sigs = self._read_preset_file(old_path)
        payload = {
            "name": new_name,
            "signals": sigs,
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        try:
            with open(new_path, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)
            if os.path.normcase(new_path) != os.path.normcase(old_path) and os.path.isfile(old_path):
                os.remove(old_path)
        except Exception as e:
            QMessageBox.critical(self, "변경 실패", f"이름 변경 중 오류가 발생했습니다:\n{e}")
            return
        self.ed_preset_name.setText(new_name)
        self._reload_presets(select_path=new_path)
        self.lbl_info.setText(f"목록 이름이 '{new_name}'(으)로 변경되었습니다.")

    def _delete_selected_preset(self):
        it = self.list_presets.currentItem()
        if it is None:
            return
        meta = it.data(Qt.ItemDataRole.UserRole) or {}
        if meta.get("kind") != "file":
            QMessageBox.information(self, "안내", "기본 핵심 항목은 삭제할 수 없습니다.")
            return
        fp = str(meta["path"])
        name = str(meta["name"])
        ans = QMessageBox.question(
            self,
            "핵심 목록 삭제",
            f"'{name}' 핵심 목록을 삭제하시겠습니까?\n\n{fp}",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            return
        try:
            if os.path.isfile(fp):
                os.remove(fp)
        except Exception as e:
            QMessageBox.critical(self, "삭제 실패", f"삭제 중 오류가 발생했습니다:\n{e}")
            return
        self._reload_presets()
        self.lbl_info.setText(f"'{name}' 핵심 목록이 삭제되었습니다.")

    def _open_presets_dir(self):
        os.makedirs(self.presets_dir, exist_ok=True)
        open_path_in_os(self.presets_dir)

    def _accept_selection(self, run_now: bool):
        chosen = self._get_checked_channels()
        if not chosen:
            QMessageBox.warning(self, "채널 미선택", "적용할 CSV 채널을 1개 이상 선택해 주세요.")
            return
        self.run_after_apply = run_now
        self.accept()

    def get_selected_signals(self) -> list[str]:
        return self._get_checked_channels()


class VSBToBLFWorker(QThread):
    progress = pyqtSignal(str, int)
    log_msg = pyqtSignal(str)
    # out_blfs, total_written, total_skipped, total_out_mb, failed_items[(path, err)]
    finished_ok = pyqtSignal(list, int, int, float, list)
    failed = pyqtSignal(str)

    def __init__(self, vsb_paths: str | list[str], from_folder: bool = False):
        super().__init__()
        if isinstance(vsb_paths, str):
            self.vsb_paths = [os.path.abspath(vsb_paths)]
        else:
            self.vsb_paths = [os.path.abspath(p) for p in vsb_paths]
        self.from_folder = from_folder

    def _convert_single_vsb(
        self,
        vsb_abs: str,
        file_idx: int,
        total_files: int,
        done_bytes: int,
        src_bytes: int,
        total_bytes: int,
        is_batch: bool,
    ) -> tuple[str, int, int, float]:
        handle = None
        buf = None
        out_blf = os.path.splitext(vsb_abs)[0] + ".blf"
        existed_before = os.path.exists(out_blf)
        written_cnt = 0
        try:
            if not os.path.isfile(vsb_abs):
                raise RuntimeError(f"VSB 파일을 찾을 수 없습니다: {vsb_abs}")

            size_mb = os.path.getsize(vsb_abs) / 1024 / 1024
            src_name = os.path.basename(vsb_abs)
            if is_batch:
                start_pct = max(1, min(98, int((done_bytes / total_bytes) * 98)))
                self.progress.emit(
                    f"1단계: VSB → BLF 일괄 변환 중 ({file_idx}/{total_files}: {src_name})...",
                    start_pct,
                )
                self.log_msg.emit(f"  [{file_idx}/{total_files}] 변환 시작: {src_name} ({size_mb:.2f} MB)")
            else:
                self.progress.emit("1단계: VSB 파일 열기 및 변환 준비 중...", 2)
                self.log_msg.emit(f"\n[① VSB → BLF 변환 시작] {src_name} ({size_mb:.2f} MB)")

            handle = _vsbio.ReadVSBW(vsb_abs)
            if not handle:
                raise RuntimeError("VSB 파일을 열 수 없습니다. 파일이 손상되었거나 형식이 올바르지 않습니다.")

            buf_size = 64
            buf = _vsbio.VSBIOMalloc(buf_size)

            can_protocols = {
                _vsbflags.SPY_PROTOCOL_CAN,
                _vsbflags.SPY_PROTOCOL_CANFD,
                _vsbflags.SPY_PROTOCOL_J1939,
                _vsbflags.SPY_PROTOCOL_GMLAN,
            }
            net_to_channel = {
                _vsbflags.NETID_HSCAN: 0,
                _vsbflags.NETID_MSCAN: 1,
                _vsbflags.NETID_HSCAN2: 1,
                _vsbflags.NETID_HSCAN3: 2,
                _vsbflags.NETID_HSCAN4: 3,
                _vsbflags.NETID_HSCAN5: 4,
                _vsbflags.NETID_HSCAN6: 5,
                _vsbflags.NETID_HSCAN7: 6,
                _vsbflags.NETID_SWCAN: 7,
                _vsbflags.NETID_LSFTCAN: 8,
                _vsbflags.NETID_SWCAN2: 9,
                _vsbflags.NETID_LSFTCAN2: 10,
            }
            can_net_ids = set(net_to_channel.keys())
            epoch_offset_sec = float(_vsbflags.ICS_EPOCH_OFFSET) / 1e9  # 2007-01-01 Unix epoch (1167609600.0)

            skipped_cnt = 0
            total_read = 0
            last_pct = -1
            channels_seen = set()

            with can.BLFWriter(out_blf) as writer:
                while True:
                    state, size = _vsbio.ReadNextMessage(handle, buf, buf_size)
                    if state == _vsbio.eEndOfFile:
                        break
                    if state == _vsbio.eBufferTooSmall:
                        _vsbio.VSBIOFree(buf)
                        buf_size = max(int(size), buf_size * 2)
                        buf = _vsbio.VSBIOMalloc(buf_size)
                        continue
                    if state == _vsbio.eError:
                        err_txt = _vsbio.GetErrorMessage(handle) or "VSB 메시지 읽기 오류"
                        raise RuntimeError(f"VSB 읽기 실패: {err_txt}")
                    if state != _vsbio.eSuccess:
                        skipped_cnt += 1
                        continue

                    total_read += 1
                    if total_read % 10_000 == 0:
                        file_pct = max(0, min(100, int(_vsbio.GetProgress(handle))))
                        if is_batch:
                            pct = int(((done_bytes + src_bytes * (file_pct / 100.0)) / total_bytes) * 98)
                            pct = max(1, min(98, pct))
                            if pct != last_pct:
                                last_pct = pct
                                self.progress.emit(
                                    f"1단계: VSB → BLF 일괄 변환 중 ({file_idx}/{total_files}: {src_name})... ({written_cnt:,} 프레임, {pct}%)",
                                    pct,
                                )
                        else:
                            pct = max(2, min(98, file_pct))
                            if pct != last_pct:
                                last_pct = pct
                                self.progress.emit(
                                    f"1단계: VSB → BLF 변환 중... ({written_cnt:,} 프레임, {pct}%)",
                                    pct,
                                )

                    proto = int(buf.Protocol)
                    net_id = int(buf.NetworkID)
                    status = int(buf.StatusBitField)
                    status2 = int(buf.StatusBitField2)
                    status3 = int(buf.StatusBitField3)

                    # 텍스트 코멘트·메타데이터 등 비-CAN 프레임 제외
                    if (status & (_vsbflags.SPY_STATUS_TEXT_COMMENT | _vsbflags.SPY_STATUS_AUDIO_COMMENT | _vsbflags.SPY_STATUS_GPS_DATA)):
                        skipped_cnt += 1
                        continue
                    if proto not in can_protocols and net_id not in can_net_ids:
                        skipped_cnt += 1
                        continue

                    arb_id = int(buf.ArbIDOrHeader) & 0x1FFFFFFF
                    is_ext = bool(status & _vsbflags.SPY_STATUS_XTD_FRAME) or (arb_id > 0x7FF)
                    is_rtr = bool(status & _vsbflags.SPY_STATUS_REMOTE_FRAME)
                    is_err = bool((status & _vsbflags.SPY_STATUS_GLOBAL_ERR) or (status2 & _vsbflags.SPY_STATUS2_ERROR_FRAME))
                    is_rx = not bool(status & _vsbflags.SPY_STATUS_TX_MSG)

                    dlc = int(buf.NumberBytesData)
                    is_fd = (
                        proto == _vsbflags.SPY_PROTOCOL_CANFD
                        or bool(status & _vsbflags.SPY_STATUS_CANFD)
                        or dlc > 8
                    )
                    max_len = 64 if is_fd else 8
                    data_len = max(0, min(dlc, max_len))

                    if is_rtr or data_len == 0:
                        payload = b""
                    elif hasattr(_vsbio, "GetPayloadBytes"):
                        payload = _vsbio.GetPayloadBytes(buf, data_len)
                    elif not buf.ExtraDataPtrEnabled and data_len <= 8:
                        raw_arr = buf.Data
                        payload = bytes(raw_arr[i] for i in range(data_len))
                    else:
                        payload = bytes(_vsbio.GetByteFromData(buf, i) for i in range(data_len))

                    raw_t = float(_vsbio.GetMsgTime(buf))
                    if math.isnan(raw_t) or math.isinf(raw_t) or raw_t < 0:
                        ts = epoch_offset_sec
                    elif raw_t < 1e9:
                        ts = raw_t + epoch_offset_sec
                    else:
                        ts = raw_t

                    ch = net_to_channel.get(net_id, 0)
                    channels_seen.add(ch)

                    can_msg = can.Message(
                        timestamp=ts,
                        arbitration_id=arb_id,
                        is_extended_id=is_ext,
                        is_remote_frame=is_rtr,
                        is_error_frame=is_err,
                        channel=ch,
                        dlc=data_len,
                        data=payload,
                        is_fd=is_fd,
                        bitrate_switch=bool(status3 & _vsbflags.SPY_STATUS3_CANFD_BRS) if is_fd else False,
                        error_state_indicator=bool(status3 & _vsbflags.SPY_STATUS3_CANFD_ESI) if is_fd else False,
                        is_rx=is_rx,
                    )
                    writer.on_message_received(can_msg)
                    written_cnt += 1

            if written_cnt == 0:
                raise RuntimeError("VSB 파일에서 변환할 수 있는 CAN 프레임이 발견되지 않았습니다.")

            out_mb = os.path.getsize(out_blf) / 1024 / 1024
            ch_str = ", ".join(str(c) for c in sorted(channels_seen))
            self.log_msg.emit(f"  => BLF 저장 완료: {out_blf}")
            self.log_msg.emit(
                f"     (CAN 프레임 {written_cnt:,}개 변환, 비-CAN/제외 {skipped_cnt:,}개 | 채널: [{ch_str}], {out_mb:.2f} MB)"
            )
            return out_blf, written_cnt, skipped_cnt, out_mb
        except Exception:
            if written_cnt == 0 and not existed_before and os.path.isfile(out_blf):
                try:
                    os.remove(out_blf)
                except Exception:
                    pass
            raise
        finally:
            if handle is not None:
                try:
                    _vsbio.ReadClose(handle)
                except Exception:
                    pass
            if buf is not None:
                try:
                    _vsbio.VSBIOFree(buf)
                except Exception:
                    pass

    def run(self):
        try:
            if not HAS_CAN_LIBS:
                raise RuntimeError(
                    "python-can 패키지가 설치되어 있지 않습니다.\n"
                    "터미널에서 'pip install python-can'을 실행해 주세요."
                )
            if not HAS_VSB_LIB:
                raise RuntimeError(
                    "ICS-VSBIO 패키지가 설치되어 있지 않습니다.\n"
                    "터미널에서 'pip install ICS-VSBIO'를 실행해 주세요."
                )
            if not self.vsb_paths:
                raise RuntimeError("변환할 VSB 파일이 없습니다.")

            is_batch = self.from_folder or len(self.vsb_paths) > 1
            file_sizes = [max(1, os.path.getsize(p)) if os.path.isfile(p) else 1 for p in self.vsb_paths]
            total_bytes = sum(file_sizes)

            if not is_batch:
                out_blf, written_cnt, skipped_cnt, out_mb = self._convert_single_vsb(
                    self.vsb_paths[0], 1, 1, 0, file_sizes[0], total_bytes, False
                )
                self.progress.emit("① VSB → BLF 변환 완료! 아래 2단계에 BLF 파일이 자동 입력되었습니다.", 100)
                self.finished_ok.emit([out_blf], written_cnt, skipped_cnt, out_mb, [])
                return

            total_files = len(self.vsb_paths)
            total_mb = total_bytes / 1024 / 1024
            folder_dir = os.path.dirname(self.vsb_paths[0])
            self.progress.emit(f"1단계: VSB 폴더 일괄 변환 준비 중... (총 {total_files}개)", 1)
            self.log_msg.emit(
                f"\n[① VSB 폴더 일괄 → BLF 변환 시작] {folder_dir} (총 {total_files}개 파일, {total_mb:.2f} MB)"
            )

            out_blfs: list[str] = []
            failed_items: list[tuple[str, str]] = []
            total_written = 0
            total_skipped = 0
            total_out_mb = 0.0
            done_bytes = 0

            for idx, src_path in enumerate(self.vsb_paths, start=1):
                src_bytes = file_sizes[idx - 1]
                try:
                    out_blf, w_cnt, s_cnt, o_mb = self._convert_single_vsb(
                        src_path, idx, total_files, done_bytes, src_bytes, total_bytes, True
                    )
                    out_blfs.append(out_blf)
                    total_written += w_cnt
                    total_skipped += s_cnt
                    total_out_mb += o_mb
                except Exception as exc:
                    failed_items.append((src_path, str(exc)))
                    self.log_msg.emit(f"  [오류] {os.path.basename(src_path)} 변환 실패: {exc}")
                done_bytes += src_bytes

            if not out_blfs:
                err_lines = "\n".join(f"- {os.path.basename(p)}: {msg}" for p, msg in failed_items[:5])
                raise RuntimeError(f"폴더 내 모든 VSB 파일 변환에 실패했습니다.\n{err_lines}")

            self.log_msg.emit(
                f"  => VSB 폴더 일괄 변환 완료: 성공 {len(out_blfs)}개 / 실패 {len(failed_items)}개 "
                f"(총 CAN 프레임 {total_written:,}개, {total_out_mb:.2f} MB)"
            )
            if failed_items:
                self.progress.emit(
                    f"① VSB 폴더 일괄 변환 완료 (성공 {len(out_blfs)}개, 실패 {len(failed_items)}개)",
                    100,
                )
            else:
                self.progress.emit(
                    f"① VSB 폴더 일괄 변환 완료! 총 {len(out_blfs)}개 BLF 저장 (2단계에 BLF 폴더 자동 입력)",
                    100,
                )
            self.finished_ok.emit(out_blfs, total_written, total_skipped, total_out_mb, failed_items)
        except Exception as e:
            self.failed.emit(str(e))


class BLFToCSVWorker(QThread):
    progress = pyqtSignal(str, int)
    log_msg = pyqtSignal(str)
    # out_csvs, total_rows, last_cols, total_mb, total_err_cnt, failed_items[(path, err)]
    finished_ok = pyqtSignal(list, int, int, float, int, list)
    failed = pyqtSignal(str)

    def __init__(
        self,
        blf_paths: str | list[str],
        dbc_paths: list[str],
        resample_mode: str,
        from_folder: bool = False,
    ):
        super().__init__()
        if isinstance(blf_paths, str):
            self.blf_paths = [os.path.abspath(blf_paths)]
        else:
            self.blf_paths = [os.path.abspath(p) for p in blf_paths]
        self.dbc_paths = dbc_paths
        self.resample_mode = resample_mode
        self.from_folder = from_folder

    def _load_dbc_entries(self) -> list[dict]:
        entries: list[dict] = []
        for dpath in self.dbc_paths:
            try:
                db = cantools.database.load_file(dpath, strict=False)
            except Exception as e:
                self.log_msg.emit(f"  [경고] DBC 로드 실패({os.path.basename(dpath)}): {e}")
                continue
            msgs = [m for m in db.messages if m.name != "VECTOR__INDEPENDENT_SIG_MSG"]
            msg_keys = {(m.frame_id, bool(m.is_extended_frame)) for m in msgs}
            entries.append(
                {
                    "name": os.path.basename(dpath),
                    "db": db,
                    "total": len(msgs),
                    "all_keys": msg_keys,
                    "mtime": os.path.getmtime(dpath),
                }
            )
        return entries

    def _emit_step_progress(
        self,
        msg_text: str,
        local_pct: float,
        done_bytes: int,
        src_bytes: int,
        total_bytes: int,
        is_batch: bool,
    ):
        if is_batch:
            overall = int(((done_bytes + src_bytes * (max(0.0, min(100.0, local_pct)) / 100.0)) / max(1, total_bytes)) * 98)
            pct = max(1, min(98, overall))
        else:
            pct = max(1, min(98, int(local_pct)))
        self.progress.emit(msg_text, pct)

    def _convert_single_blf(
        self,
        blf_path: str,
        dbc_entries: list[dict],
        file_idx: int,
        total_files: int,
        done_bytes: int,
        src_bytes: int,
        total_bytes: int,
        is_batch: bool,
    ) -> tuple[str, int, int, float, int]:
        if not os.path.isfile(blf_path):
            raise RuntimeError(f"BLF 파일을 찾을 수 없습니다: {blf_path}")

        src_name = os.path.basename(blf_path)
        size_mb = os.path.getsize(blf_path) / 1024 / 1024
        prefix = f"2단계 ({file_idx}/{total_files}: {src_name}): " if is_batch else "2단계: "

        self._emit_step_progress(f"{prefix}BLF 프레임 스캔 및 ID 분석 중...", 5, done_bytes, src_bytes, total_bytes, is_batch)
        if is_batch:
            self.log_msg.emit(f"\n  [{file_idx}/{total_files}] BLF → CSV 변환 시작: {src_name} ({size_mb:.2f} MB)")
        else:
            self.log_msg.emit(f"\n[② BLF → CSV 변환 시작] {src_name} ({size_mb:.2f} MB)")

        all_ids = Counter()
        channels = set()
        total_frames = 0
        t_min, t_max = None, None

        with can.BLFReader(blf_path) as reader:
            for msg in reader:
                if msg.is_error_frame or msg.is_remote_frame:
                    continue
                total_frames += 1
                all_ids[(msg.arbitration_id, bool(msg.is_extended_id))] += 1
                if msg.channel is not None:
                    channels.add(msg.channel)
                if t_min is None or msg.timestamp < t_min:
                    t_min = msg.timestamp
                if t_max is None or msg.timestamp > t_max:
                    t_max = msg.timestamp

        if total_frames == 0:
            raise RuntimeError("BLF 파일에 유효한 CAN 데이터 프레임이 없습니다.")

        dur = (t_max - t_min) if (t_min is not None and t_max is not None) else 0.0
        ch_str = ", ".join(str(c) for c in sorted(channels)) if channels else "-"
        self.log_msg.emit(
            f"  - 총 프레임: {total_frames:,}개 | 채널: [{ch_str}] | 고유 ID: {len(all_ids):,}개 | "
            f"측정 시간: {dur:.1f}초 ({dur / 60:.1f}분)"
        )
        self._emit_step_progress(f"{prefix}DBC 파일 매칭 분석 중...", 22, done_bytes, src_bytes, total_bytes, is_batch)

        dbc_stats = []
        for ent in dbc_entries:
            m_keys = ent["all_keys"] & all_ids.keys()
            m_frames = sum(all_ids[k] for k in m_keys)
            dbc_stats.append(
                {
                    "name": ent["name"],
                    "db": ent["db"],
                    "total": ent["total"],
                    "keys": m_keys,
                    "frames": m_frames,
                    "mtime": ent["mtime"],
                }
            )

        # 매칭 메시지 수 -> 매칭 프레임 수 -> 최신 수정시간 순으로 우선순위 정렬
        dbc_stats.sort(key=lambda x: (len(x["keys"]), x["frames"], x["mtime"]), reverse=True)

        selected = []
        used_keys = set()
        for item in dbc_stats:
            if not item["keys"]:
                self.log_msg.emit(f"  [제외-미매칭]  {item['name']} (0/{item['total']})")
                continue
            new_keys = item["keys"] - used_keys
            overlap_cnt = len(item["keys"]) - len(new_keys)
            if not new_keys:
                self.log_msg.emit(f"  [제외-ID중복]  {item['name']} ({len(item['keys'])}/{item['total']} 모두 중복)")
                continue
            selected.append({**item, "active_keys": new_keys})
            used_keys.update(new_keys)
            active_frames = sum(all_ids[k] for k in new_keys)
            if overlap_cnt > 0:
                self.log_msg.emit(
                    f"  [부분 적용]    {item['name']} (신규 {len(new_keys)}개 / 중복 {overlap_cnt}개 제외, {active_frames:,} 프레임)"
                )
            else:
                self.log_msg.emit(
                    f"  [적용 확정]    {item['name']} ({len(new_keys)}/{item['total']} 메시지, {active_frames:,} 프레임)"
                )

        if not selected:
            raise RuntimeError("BLF 프레임 ID와 매칭되는 DBC 메시지가 없습니다.")

        msg_lookup = {}
        all_cols = []
        seen_schema = set()
        for item in selected:
            dbc_stem = os.path.splitext(item["name"])[0]
            for m in item["db"].messages:
                if m.name == "VECTOR__INDEPENDENT_SIG_MSG":
                    continue
                k = (m.frame_id, bool(m.is_extended_frame))
                if k in item["active_keys"]:
                    sig_col_map = {}
                    for s in m.signals:
                        unit_txt = str(s.unit).strip() if getattr(s, "unit", None) else ""
                        col_name = (
                            f"{dbc_stem}::{m.name}::{s.name}[{unit_txt}]"
                            if unit_txt
                            else f"{dbc_stem}::{m.name}::{s.name}"
                        )
                        sig_col_map[s.name] = col_name
                        if col_name not in seen_schema:
                            seen_schema.add(col_name)
                            all_cols.append(col_name)
                    msg_lookup[k] = (m, sig_col_map)

        resample_sec = None if self.resample_mode == "raw" else float(self.resample_mode)
        out_csv = os.path.splitext(blf_path)[0] + ".csv"

        rows = []
        t0 = t_min
        cur_bucket = None
        cur_state = {}
        seen_data_cols = set()
        decoded_cnt = 0
        err_cnt = 0
        scanned = 0
        progress_step = max(10_000, total_frames // 50)

        self._emit_step_progress(f"{prefix}CAN 메시지 디코딩 중...", 28, done_bytes, src_bytes, total_bytes, is_batch)
        with can.BLFReader(blf_path) as reader:
            for msg in reader:
                if msg.is_error_frame or msg.is_remote_frame:
                    continue
                scanned += 1
                if scanned % progress_step == 0:
                    local_pct = 28 + (scanned / total_frames) * 60
                    self._emit_step_progress(
                        f"{prefix}디코딩 진행 중... ({scanned:,}/{total_frames:,}, {scanned / total_frames * 100:.0f}%)",
                        local_pct,
                        done_bytes,
                        src_bytes,
                        total_bytes,
                        is_batch,
                    )
                if t0 is None:
                    t0 = msg.timestamp
                entry = msg_lookup.get((msg.arbitration_id, bool(msg.is_extended_id)))
                if entry is None:
                    continue
                m_obj, sig_col_map = entry
                try:
                    dec = m_obj.decode(msg.data, decode_choices=False, allow_truncated=True)
                except Exception:
                    err_cnt += 1
                    continue

                mapped_dec = {sig_col_map.get(sig_k, sig_k): sig_v for sig_k, sig_v in dec.items()}
                decoded_cnt += 1
                seen_data_cols.update(mapped_dec.keys())
                rel_t = max(0.0, msg.timestamp - t0)

                if resample_sec is None:
                    rows.append({"Time_s": round(rel_t, 6), **mapped_dec})
                else:
                    b = int(math.floor(rel_t / resample_sec))
                    if cur_bucket is None:
                        cur_bucket = b
                    elif b > cur_bucket:
                        rows.append({"Time_s": round(cur_bucket * resample_sec, 4), **cur_state})
                        cur_bucket = b
                    cur_state.update(mapped_dec)

        if resample_sec is not None and cur_bucket is not None and cur_state:
            rows.append({"Time_s": round(cur_bucket * resample_sec, 4), **cur_state})

        if not rows:
            raise RuntimeError("디코딩된 데이터가 없습니다. DBC와 BLF 파일의 호환성을 확인해 주세요.")

        self._emit_step_progress(f"{prefix}CSV 파일 저장 중...", 92, done_bytes, src_bytes, total_bytes, is_batch)
        active_cols = ["Time_s"] + [c for c in all_cols if c in seen_data_cols]
        df = pd.DataFrame(rows, columns=active_cols)
        df, added_pe = _append_power_energy_columns(df)
        if added_pe:
            self.log_msg.emit("  => 계산 컬럼 자동 추가: 전력[W] = 전압(V) × 전류(A), 전력량[Wh] = ∑전력(W) × 시간(h)")
        df.to_csv(out_csv, index=False, encoding="utf-8-sig")

        out_mb = os.path.getsize(out_csv) / 1024 / 1024
        self.log_msg.emit(f"  => CSV 저장 완료: {out_csv}")
        self.log_msg.emit(
            f"     ({len(df):,}행 × {len(df.columns)}열, {out_mb:.2f} MB | 디코딩 {decoded_cnt:,}건, 오류 {err_cnt}건)"
        )
        return out_csv, len(df), len(df.columns), out_mb, err_cnt

    def run(self):
        try:
            if not HAS_CAN_LIBS:
                raise RuntimeError(
                    "python-can 또는 cantools 패키지가 설치되어 있지 않습니다.\n"
                    "터미널에서 'pip install python-can cantools'를 실행해 주세요."
                )
            if not self.blf_paths:
                raise RuntimeError("변환할 BLF 파일이 없습니다.")

            dbc_entries = self._load_dbc_entries()
            if not dbc_entries:
                raise RuntimeError("유효한 DBC 파일을 로드하지 못했습니다.")

            is_batch = self.from_folder or len(self.blf_paths) > 1
            file_sizes = [max(1, os.path.getsize(p)) if os.path.isfile(p) else 1 for p in self.blf_paths]
            total_bytes = sum(file_sizes)

            if not is_batch:
                out_csv, row_cnt, col_cnt, out_mb, err_cnt = self._convert_single_blf(
                    self.blf_paths[0], dbc_entries, 1, 1, 0, file_sizes[0], total_bytes, False
                )
                self.progress.emit("② CSV 변환 완료! 아래에서 차량 데이터를 선택해 엑셀·그래프를 생성하세요.", 100)
                self.finished_ok.emit([out_csv], row_cnt, col_cnt, out_mb, err_cnt, [])
                return

            total_files = len(self.blf_paths)
            total_mb = total_bytes / 1024 / 1024
            folder_dir = os.path.dirname(self.blf_paths[0])
            self.progress.emit(f"2단계: BLF 폴더 일괄 변환 준비 중... (총 {total_files}개)", 1)
            self.log_msg.emit(
                f"\n[② BLF 폴더 일괄 → CSV 변환 시작] {folder_dir} (총 {total_files}개 파일, {total_mb:.2f} MB)"
            )

            out_csvs: list[str] = []
            failed_items: list[tuple[str, str]] = []
            total_rows = 0
            last_cols = 0
            total_out_mb = 0.0
            total_err = 0
            done_bytes = 0

            for idx, src_path in enumerate(self.blf_paths, start=1):
                src_bytes = file_sizes[idx - 1]
                try:
                    out_csv, r_cnt, c_cnt, o_mb, e_cnt = self._convert_single_blf(
                        src_path, dbc_entries, idx, total_files, done_bytes, src_bytes, total_bytes, True
                    )
                    out_csvs.append(out_csv)
                    total_rows += r_cnt
                    last_cols = c_cnt
                    total_out_mb += o_mb
                    total_err += e_cnt
                except Exception as exc:
                    failed_items.append((src_path, str(exc)))
                    self.log_msg.emit(f"  [오류] {os.path.basename(src_path)} 변환 실패: {exc}")
                done_bytes += src_bytes

            if not out_csvs:
                err_lines = "\n".join(f"- {os.path.basename(p)}: {msg}" for p, msg in failed_items[:5])
                raise RuntimeError(f"폴더 내 모든 BLF 파일 변환에 실패했습니다.\n{err_lines}")

            self.log_msg.emit(
                f"  => BLF 폴더 일괄 변환 완료: 성공 {len(out_csvs)}개 / 실패 {len(failed_items)}개 "
                f"(총 {total_rows:,}행, {total_out_mb:.2f} MB)"
            )
            if failed_items:
                self.progress.emit(
                    f"② BLF 폴더 일괄 변환 완료 (성공 {len(out_csvs)}개, 실패 {len(failed_items)}개)",
                    100,
                )
            else:
                self.progress.emit(
                    f"② BLF 폴더 일괄 변환 완료! 총 {len(out_csvs)}개 CSV 저장 (3단계에 첫 번째 CSV 자동 연결)",
                    100,
                )
            self.finished_ok.emit(out_csvs, total_rows, last_cols, total_out_mb, total_err, failed_items)
        except Exception as e:
            self.failed.emit(str(e))


class CSVToExcelChartWorker(QThread):
    progress = pyqtSignal(str, int)
    log_msg = pyqtSignal(str)
    finished_ok = pyqtSignal(dict)
    failed = pyqtSignal(str)

    def __init__(
        self,
        csv_path: str | list[str],
        time_col: str,
        selected_cols: list[str],
        agg_mode: str,
        dual_axis_pair: tuple[str, str] | None = None,
        include_summary: bool = True,
        display_name_map: dict[str, str] | None = None,
        dbc_units: dict[str, str] | None = None,
        dual_axis_pairs: list[tuple[str, str]] | None = None,
        from_folder: bool = False,
        dbc_hint: str = "",
    ):
        super().__init__()
        if isinstance(csv_path, str):
            self.csv_paths = [csv_path]
        else:
            self.csv_paths = [p for p in csv_path if p]
        self.csv_path = self.csv_paths[0] if self.csv_paths else ""
        self.from_folder = bool(from_folder)
        self.time_col = time_col
        self.selected_cols = selected_cols
        self.agg_mode = agg_mode
        if dual_axis_pairs is not None:
            self.dual_axis_pairs = list(dual_axis_pairs)
        elif dual_axis_pair is not None:
            self.dual_axis_pairs = [dual_axis_pair]
        else:
            self.dual_axis_pairs = []
        self.include_summary = include_summary
        self.display_name_map = display_name_map or {}
        self.dbc_units = dbc_units or {}
        self.dbc_hint = str(dbc_hint or "")

    def _emit_step(self, msg: str, local_pct: int, file_idx: int, total_files: int, is_batch: bool):
        if is_batch and total_files > 0:
            overall = int(((file_idx + max(0, min(100, local_pct)) / 100.0) / total_files) * 100)
            self.progress.emit(f"[{file_idx + 1}/{total_files}] {msg}", max(0, min(100, overall)))
        else:
            self.progress.emit(msg, max(0, min(100, local_pct)))

    def _convert_single_csv(self, csv_path: str, file_idx: int, total_files: int, is_batch: bool) -> dict:
        self.csv_path = csv_path
        agg_meta = {
            "0.1s": ("0.1초 평균", 0.1),
            "0.5s": ("0.5초 평균", 0.5),
            "1s": ("1초 평균", 1.0),
            "5s": ("5초 평균", 5.0),
            "10s": ("10초 평균", 10.0),
            "raw": ("CSV 원본", None),
        }
        agg_label, agg_sec = agg_meta.get(self.agg_mode, ("CSV 원본", None))
        self._emit_step(f"3단계: CSV 읽는 중 ({os.path.basename(csv_path)})...", 15, file_idx, total_files, is_batch)
        prefix = f"[{file_idx + 1}/{total_files}] " if is_batch else ""
        self.log_msg.emit(
            f"\n{prefix}[③ 엑셀 생성 + 그래프 그리기 시작] {os.path.basename(csv_path)} "
            f"(선택 항목 {len(self.selected_cols)}개, 집계: {agg_label})"
        )

        all_header_cols = list(read_csv_flexible(csv_path, nrows=0).columns)
        if not all_header_cols:
            raise RuntimeError("CSV 헤더가 비어 있습니다.")
        time_col = self.time_col if self.time_col in all_header_cols else (detect_time_column(all_header_cols) or all_header_cols[0])
        selected_signal_cols = [c for c in self.selected_cols if c != time_col and c in all_header_cols]
        if not selected_signal_cols:
            raise RuntimeError("선택한 차량 데이터 항목이 이 CSV 파일에 없습니다.")

        # 통계·연료비 계산용 핵심 시그널은 선택 항목에 없더라도 CSV 전체에서 자동 탐색해 보조 로드
        auto_fuel_raw = find_signal_col(selected_signal_cols, "fuel") or find_signal_col(all_header_cols, "fuel")
        auto_spd_raw = find_signal_col(selected_signal_cols, "speed") or find_signal_col(all_header_cols, "speed")
        auto_rpm_raw = find_signal_col(selected_signal_cols, "rpm") or find_signal_col(all_header_cols, "rpm")
        auto_mot_raw = find_signal_col(selected_signal_cols, "motor") or find_signal_col(all_header_cols, "motor")
        auto_soc_raw = find_signal_col(selected_signal_cols, "soc") or find_signal_col(all_header_cols, "soc")

        aux_cols = [
            c for c in (auto_fuel_raw, auto_spd_raw, auto_rpm_raw, auto_mot_raw, auto_soc_raw)
            if c and c != time_col and c not in selected_signal_cols
        ]
        # 중복 제거(순서 유지)
        aux_cols = list(dict.fromkeys(aux_cols))

        use_cols = [time_col] + selected_signal_cols + aux_cols
        df = read_csv_flexible(csv_path, usecols=use_cols)
        for col in use_cols:
            df[col] = pd.to_numeric(df[col], errors="coerce")
        df = df.dropna(subset=[time_col])

        if df.empty:
            raise RuntimeError("CSV에 유효한 수치 데이터가 없습니다.")

        self._emit_step("3단계: 데이터 집계 및 정리 중...", 35, file_idx, total_files, is_batch)
        signal_raw_cols = selected_signal_cols
        all_metric_cols = signal_raw_cols + aux_cols

        if agg_sec is not None:
            bucket = np.floor(df[time_col] / agg_sec + 1e-9).astype(np.int64)
            if agg_sec >= 1.0:
                df["_agg_t"] = bucket * int(round(agg_sec))
                time_fmt = "#,##0"
            else:
                df["_agg_t"] = np.round(bucket * agg_sec, 1)
                time_fmt = "0.0"
            grouped_all = df.groupby("_agg_t", as_index=False)[all_metric_cols].mean()
            summary = grouped_all[["_agg_t"] + signal_raw_cols].copy()
            metric_df = grouped_all.rename(columns={"_agg_t": "_time_val"})
        else:
            summary = df[[time_col] + signal_raw_cols].copy().reset_index(drop=True)
            metric_df = df[[time_col] + all_metric_cols].copy().reset_index(drop=True)
            metric_df = metric_df.rename(columns={time_col: "_time_val"})
            time_fmt = "0.00"

        return self._build_excel_from_summary(
            csv_path=csv_path,
            summary=summary,
            metric_df=metric_df,
            signal_raw_cols=signal_raw_cols,
            time_fmt=time_fmt,
            agg_label=agg_label,
            agg_sec=agg_sec,
            auto_fuel_raw=auto_fuel_raw,
            auto_spd_raw=auto_spd_raw,
            auto_rpm_raw=auto_rpm_raw,
            auto_mot_raw=auto_mot_raw,
            auto_soc_raw=auto_soc_raw,
            file_idx=file_idx,
            total_files=total_files,
            is_batch=is_batch,
        )

    def _build_excel_from_summary(
        self,
        csv_path: str,
        summary: pd.DataFrame,
        metric_df: pd.DataFrame,
        signal_raw_cols: list[str],
        time_fmt: str,
        agg_label: str,
        agg_sec: float | None,
        auto_fuel_raw: str | None,
        auto_spd_raw: str | None,
        auto_rpm_raw: str | None,
        auto_mot_raw: str | None,
        auto_soc_raw: str | None,
        file_idx: int,
        total_files: int,
        is_batch: bool,
    ) -> dict:
        if True:
            self.csv_path = csv_path

            # 한글 표시명 및 서식 매핑 (엑셀·그래프에는 한글 이름만 사용, 중복 시 번호로 구분)
            col_meta = []  # (raw_name, display_name, num_fmt, rnd, hex_color)
            used_display = {"시간(s)"}
            raw_to_display = {}
            for idx, raw_name in enumerate(signal_raw_cols):
                custom_disp = self.display_name_map.get(raw_name)
                dbc_unit = self.dbc_units.get(raw_name, "")
                disp, num_fmt, rnd, color = get_signal_meta(raw_name, idx, custom_disp, dbc_unit)
                base_disp = disp
                dup_i = 2
                while disp in used_display:
                    disp = f"{base_disp} {dup_i}"
                    dup_i += 1
                used_display.add(disp)
                col_meta.append((raw_name, disp, num_fmt, rnd, color))
                raw_to_display[raw_name] = disp

            time_label = "시간(s)"
            summary.columns = [time_label] + [m[1] for m in col_meta]
            for _, disp, _, rnd, _ in col_meta:
                if rnd is not None:
                    summary[disp] = summary[disp].round(rnd)

            out_xlsx = os.path.splitext(self.csv_path)[0] + ".xlsx"

            self._emit_step("3단계: 엑셀 워크시트 작성 중...", 52, file_idx, total_files, is_batch)
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "요약"
            ws.views.sheetView[0].showGridLines = False

            navy_fill = PatternFill("solid", fgColor="1C2541")
            hl_fill = PatternFill("solid", fgColor="EFF6FF")
            white_font = Font(name="Malgun Gothic", size=10, bold=True, color="FFFFFF")
            title_font = Font(name="Malgun Gothic", size=12, bold=True, color="FFFFFF")
            blue_b = Font(name="Malgun Gothic", size=10, bold=True, color="1D4ED8")
            bold_f = Font(name="Malgun Gothic", size=10, bold=True, color="1F2937")
            data_font = Font(name="Malgun Gothic", size=9.5, color="1F2937")
            thin_side = Side(border_style="thin", color="CBD5E1")
            border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

            headers = list(summary.columns)
            num_data_cols = len(headers)
            # 데이터 열 바로 오른쪽에 1칸 여백을 두고 차트 영역 배치 (선택 항목 수에 무관하게 겹침 방지)
            spacer_col = num_data_cols + 1
            chart_col = num_data_cols + 2
            banner_end_col = chart_col + 11

            stem_name = os.path.splitext(os.path.basename(self.csv_path))[0]
            ws.merge_cells(start_row=1, start_column=chart_col, end_row=1, end_column=banner_end_col)
            banner_cell = ws.cell(1, chart_col, f"■ {stem_name} 차량 데이터 평가 결과 분석")
            banner_cell.font = title_font
            banner_cell.fill = navy_fill
            banner_cell.alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[1].height = 26

            for c_idx, h in enumerate(headers, start=1):
                cell = ws.cell(1, c_idx, h)
                cell.fill = navy_fill
                cell.font = white_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border

            col_formats = [time_fmt] + [m[2] for m in col_meta]
            for r_idx, row in enumerate(summary.itertuples(index=False, name=None), start=2):
                for c_idx, val in enumerate(row, start=1):
                    v = None if (isinstance(val, float) and math.isnan(val)) else val
                    cell = ws.cell(r_idx, c_idx, v)
                    cell.font = data_font
                    cell.border = border
                    cell.number_format = col_formats[c_idx - 1]
                    cell.alignment = Alignment(
                        horizontal="center" if c_idx == 1 else "right",
                        vertical="center",
                    )

            ws.freeze_panes = "A2"

            # 열 너비 설정
            for c_idx, h in enumerate(headers, start=1):
                width = max(13, min(26, len(h) * 1.45 + 4))
                ws.column_dimensions[get_column_letter(c_idx)].width = width
            ws.column_dimensions[get_column_letter(spacer_col)].width = 3.0
            for c_idx in range(chart_col, banner_end_col + 1):
                ws.column_dimensions[get_column_letter(c_idx)].width = 11.5

            # 차트 생성
            self._emit_step("3단계: 엑셀 시계열 및 2중 축 차트 생성 중...", 72, file_idx, total_files, is_batch)
            max_row = len(summary) + 1
            cats = Reference(ws, min_col=1, min_row=2, max_row=max_row)
            tick_skip = compute_tick_skip(len(summary))
            chart_col_letter = get_column_letter(chart_col)

            row_anchor = 3
            for i, (raw_name, disp, _, _, color_hex) in enumerate(col_meta):
                col_idx = i + 2
                ch = LineChart()
                ch.title = disp
                ch.title.overlay = False
                ch.x_axis.title = time_label
                ch.x_axis.title.overlay = False
                ch.x_axis.tickLblSkip = tick_skip
                ch.x_axis.tickMarkSkip = tick_skip
                ch.x_axis.majorGridlines = make_dashed_gridlines()
                ch.x_axis.delete = False
                ch.y_axis.title = disp
                ch.y_axis.title.overlay = False
                ch.y_axis.majorGridlines = make_dashed_gridlines()
                ch.y_axis.delete = False
                ch.legend = None
                ch.width = 24.5
                ch.height = 7.5
                ch.add_data(Reference(ws, min_col=col_idx, min_row=1, max_row=max_row), titles_from_data=True)
                ch.set_categories(cats)
                if ch.series:
                    ch.series[0].graphicalProperties.line.solidFill = color_hex
                    ch.series[0].graphicalProperties.line.width = 14000
                ws.add_chart(ch, f"{chart_col_letter}{row_anchor}")
                row_anchor += 17

            # 2중 축 비교 차트 (단일 또는 다중 쌍)
            dual_labels_list: list[tuple[str, str, str, str]] = []
            seen_dual_pairs: set[tuple[str, str]] = set()
            for raw1, raw2 in self.dual_axis_pairs:
                if (
                    raw1 in raw_to_display
                    and raw2 in raw_to_display
                    and raw1 != raw2
                    and (raw1, raw2) not in seen_dual_pairs
                ):
                    seen_dual_pairs.add((raw1, raw2))
                    idx1 = signal_raw_cols.index(raw1)
                    idx2 = signal_raw_cols.index(raw2)
                    disp1 = col_meta[idx1][1]
                    disp2 = col_meta[idx2][1]
                    # 2중 축 차트 색상 고정: 왼쪽(주축) 파랑색, 오른쪽(보조축) 빨강색
                    color1 = "1D4ED8"
                    color2 = "DC2626"
                    dual_labels_list.append((disp1, disp2, color1, color2))

                    c1 = LineChart()
                    c1.title = f"{disp1} vs {disp2} (2중 축)"
                    c1.title.overlay = False
                    c1.x_axis.title = make_styled_axis_title(time_label, "1F2937", bold=True, size_pt=10)
                    c1.x_axis.tickLblSkip = tick_skip
                    c1.x_axis.tickMarkSkip = tick_skip
                    c1.x_axis.majorGridlines = make_dashed_gridlines()
                    c1.x_axis.delete = False
                    c1.y_axis.title = make_styled_axis_title(disp1, color1, bold=True, size_pt=10)
                    c1.y_axis.txPr = make_axis_tick_text_props(color1, bold=True, size_pt=9)
                    c1.y_axis.majorGridlines = make_dashed_gridlines()
                    c1.y_axis.delete = False
                    c1.width = 24.5
                    c1.height = 9.0
                    c1.legend.position = "t"
                    c1.legend.overlay = False
                    c1.add_data(Reference(ws, min_col=idx1 + 2, min_row=1, max_row=max_row), titles_from_data=True)
                    c1.set_categories(cats)
                    if c1.series:
                        c1.series[0].graphicalProperties.line.solidFill = color1
                        c1.series[0].graphicalProperties.line.width = 14000

                    c2 = LineChart()
                    c2.y_axis.axId = 200
                    c2.y_axis.title = make_styled_axis_title(disp2, color2, bold=True, size_pt=10)
                    c2.y_axis.txPr = make_axis_tick_text_props(color2, bold=True, size_pt=9)
                    c2.y_axis.majorGridlines = None
                    c2.y_axis.crosses = "max"
                    c2.y_axis.delete = False
                    c2.add_data(Reference(ws, min_col=idx2 + 2, min_row=1, max_row=max_row), titles_from_data=True)
                    c2.set_categories(cats)
                    if c2.series:
                        c2.series[0].graphicalProperties.line.solidFill = color2
                        c2.series[0].graphicalProperties.line.width = 14000

                    c1 += c2
                    ws.add_chart(c1, f"{chart_col_letter}{row_anchor}")
                    row_anchor += 20
            dual_labels = dual_labels_list[0] if dual_labels_list else None

            # 기초 통계 및 공회전 요약 계산
            stats_rows = []
            for raw_name, disp, _, _, _ in col_meta:
                s = summary[disp].dropna()
                if "[" in disp and "]" in disp and disp.find("[") < disp.find("]"):
                    unit = disp[disp.find("[") + 1:disp.find("]")]
                elif "(" in disp and ")" in disp and disp.find("(") < disp.find(")"):
                    unit = disp[disp.find("(") + 1:disp.find(")")]
                else:
                    unit = "-"
                if len(s) > 0:
                    stats_rows.append(
                        {
                            "raw": raw_name,
                            "name": disp,
                            "min": float(s.min()),
                            "mean": float(s.mean()),
                            "max": float(s.max()),
                            "std": float(s.std()) if len(s) > 1 else 0.0,
                            "unit": unit,
                        }
                    )
                else:
                    stats_rows.append(
                        {"raw": raw_name, "name": disp, "min": 0.0, "mean": 0.0, "max": 0.0, "std": 0.0, "unit": unit}
                    )

            idle_summary = None
            t_series = metric_df["_time_val"]
            total_span_s = float(t_series.iloc[-1] - t_series.iloc[0]) if len(t_series) > 1 else 0.0
            dt = t_series.diff()
            max_valid_dt = max(60.0, (agg_sec or 1.0) * 6.0)
            valid_dt = dt[(dt > 0) & (dt < max_valid_dt)]
            default_dt = agg_sec if agg_sec is not None else 0.1
            med_dt = float(valid_dt.median()) if len(valid_dt) > 0 else default_dt
            dt = dt.where((dt > 0) & (dt < max_valid_dt), med_dt)

            total_dt = float(dt.sum()) if len(dt) > 0 else 0.0
            dist_km = (
                float((metric_df[auto_spd_raw].fillna(0) * dt / 3600.0).sum())
                if auto_spd_raw and auto_spd_raw in metric_df.columns
                else 0.0
            )
            fuel_l = (
                float((metric_df[auto_fuel_raw].fillna(0) * dt / 3600.0).sum())
                if auto_fuel_raw and auto_fuel_raw in metric_df.columns
                else 0.0
            )
            fe = (dist_km / fuel_l) if (auto_spd_raw and fuel_l > 0) else 0.0
            idle_sec = 0.0
            idle_pct = 0.0
            idle_fuel = 0.0
            idle_fuel_pct = 0.0
            if auto_spd_raw and auto_rpm_raw and auto_spd_raw in metric_df.columns and auto_rpm_raw in metric_df.columns:
                idle_m = (metric_df[auto_spd_raw] < 1.0) & (metric_df[auto_rpm_raw] >= 100)
                idle_sec = float(dt[idle_m].sum())
                idle_pct = (idle_sec / total_dt * 100.0) if total_dt > 0 else 0.0
                if auto_fuel_raw and auto_fuel_raw in metric_df.columns:
                    idle_fuel = float((metric_df.loc[idle_m, auto_fuel_raw].fillna(0) * dt[idle_m] / 3600.0).sum())
                    idle_fuel_pct = (idle_fuel / fuel_l * 100.0) if fuel_l > 0 else 0.0

            motor_sec = 0.0
            motor_pct = 0.0
            if auto_mot_raw and auto_mot_raw in metric_df.columns:
                mot_s = metric_df[auto_mot_raw].fillna(0)
                # 비정상 스파이크(예: 32767) 제외, 절대값 50 RPM 이상을 모터 구동으로 판정
                mot_m = (mot_s.abs() >= 50.0) & (mot_s.abs() < 20000.0)
                motor_sec = float(dt[mot_m].sum())
                motor_pct = (motor_sec / total_dt * 100.0) if total_dt > 0 else 0.0

            soc_start = soc_end = soc_min = soc_max = None
            if auto_soc_raw and auto_soc_raw in metric_df.columns:
                soc_s = metric_df[auto_soc_raw].dropna()
                if len(soc_s) > 0:
                    soc_start = float(soc_s.iloc[0])
                    soc_end = float(soc_s.iloc[-1])
                    soc_min = float(soc_s.min())
                    soc_max = float(soc_s.max())

            summary_parts: list[str] = []
            if auto_spd_raw and auto_fuel_raw and auto_rpm_raw:
                summary_parts.append(
                    f"추정 주행거리: {dist_km:.2f} km | 누적 연료: {fuel_l:.2f} L | 통합 연비: {fe:.2f} km/L | "
                    f"정차 공회전 비중: {idle_pct:.1f}% ({idle_sec:,.1f}초) | 공회전 연료 비중: {idle_fuel_pct:.1f}% ({idle_fuel:.2f} L)"
                )
            elif auto_fuel_raw:
                avg_fr = (fuel_l / (total_dt / 3600.0)) if total_dt > 0 else 0.0
                summary_parts.append(f"누적 연료 소비량: {fuel_l:.2f} L | 평균 연료소모율: {avg_fr:.2f} L/h")
            if auto_mot_raw and motor_sec > 0:
                summary_parts.append(f"모터(ePTO) 구동 비중: {motor_pct:.1f}% ({motor_sec:,.1f}초)")
            if soc_start is not None and soc_end is not None:
                summary_parts.append(f"배터리 SOC: {soc_start:.1f}% → {soc_end:.1f}% (최저 {soc_min:.1f}% / 최고 {soc_max:.1f}%)")
            idle_summary = " | ".join(summary_parts) if summary_parts else None

            fuel_metrics = {
                "has_fuel": bool(auto_fuel_raw),
                "fuel_col": auto_fuel_raw or "",
                "has_speed": bool(auto_spd_raw),
                "speed_col": auto_spd_raw or "",
                "has_rpm": bool(auto_rpm_raw),
                "rpm_col": auto_rpm_raw or "",
                "has_idle": bool(auto_spd_raw and auto_rpm_raw and auto_fuel_raw),
                "has_motor": bool(auto_mot_raw and motor_sec > 0),
                "motor_col": auto_mot_raw or "",
                "motor_sec": motor_sec,
                "motor_pct": motor_pct,
                "has_soc": soc_start is not None,
                "soc_start": soc_start,
                "soc_end": soc_end,
                "total_dt": total_dt,
                "dist_km": dist_km,
                "fuel_l": fuel_l,
                "fe": fe,
                "idle_sec": idle_sec,
                "idle_pct": idle_pct,
                "idle_fuel": idle_fuel,
                "idle_fuel_pct": idle_fuel_pct,
            }

            if self.include_summary:
                self._emit_step("3단계: 엑셀 하단 기초 통계·공회전 요약 작성 중...", 86, file_idx, total_files, is_batch)
                sr = row_anchor
                table_end_col = chart_col + 10

                ws.merge_cells(start_row=sr, start_column=chart_col, end_row=sr, end_column=table_end_col)
                h_cell = ws.cell(
                    sr,
                    chart_col,
                    f"■ 차트 종합 기초 통계 요약 ({len(summary):,}포인트 / 측정 구간 {total_span_s:,.1f}초, {total_span_s / 60:.1f}분)",
                )
                h_cell.font = white_font
                h_cell.fill = navy_fill
                h_cell.alignment = Alignment(horizontal="left", vertical="center")
                ws.row_dimensions[sr].height = 24

                sub_h = [
                    (chart_col, chart_col + 2, "항목"),
                    (chart_col + 3, chart_col + 4, "최소"),
                    (chart_col + 5, chart_col + 6, "평균"),
                    (chart_col + 7, chart_col + 8, "최대"),
                    (chart_col + 9, chart_col + 9, "표준편차"),
                    (chart_col + 10, chart_col + 10, "단위"),
                ]
                for cs, ce, txt in sub_h:
                    if ce > cs:
                        ws.merge_cells(start_row=sr + 1, start_column=cs, end_row=sr + 1, end_column=ce)
                    c = ws.cell(sr + 1, cs, txt)
                    c.font = bold_f
                    c.fill = hl_fill
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    for cc in range(cs, ce + 1):
                        ws.cell(sr + 1, cc).border = border
                        ws.cell(sr + 1, cc).fill = hl_fill
                ws.row_dimensions[sr + 1].height = 21

                cur_r = sr + 2
                for st in stats_rows:
                    vals = [
                        (chart_col, chart_col + 2, st["name"], bold_f, "left"),
                        (chart_col + 3, chart_col + 4, f"{st['min']:.2f}", data_font, "right"),
                        (chart_col + 5, chart_col + 6, f"{st['mean']:.2f}", blue_b, "right"),
                        (chart_col + 7, chart_col + 8, f"{st['max']:.2f}", blue_b, "right"),
                        (chart_col + 9, chart_col + 9, f"{st['std']:.2f}", data_font, "right"),
                        (chart_col + 10, chart_col + 10, st["unit"], data_font, "center"),
                    ]
                    for cs, ce, val, fnt, aln in vals:
                        if ce > cs:
                            ws.merge_cells(start_row=cur_r, start_column=cs, end_row=cur_r, end_column=ce)
                        c = ws.cell(cur_r, cs, val)
                        c.font = fnt
                        c.alignment = Alignment(horizontal=aln, vertical="center")
                        for cc in range(cs, ce + 1):
                            ws.cell(cur_r, cc).border = border
                    ws.row_dimensions[cur_r].height = 21
                    cur_r += 1

                if idle_summary:
                    ws.merge_cells(start_row=cur_r + 1, start_column=chart_col, end_row=cur_r + 1, end_column=table_end_col)
                    c = ws.cell(cur_r + 1, chart_col, idle_summary)
                    c.font = blue_b
                    c.fill = hl_fill
                    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                    for cc in range(chart_col, table_end_col + 1):
                        ws.cell(cur_r + 1, cc).border = border
                        ws.cell(cur_r + 1, cc).fill = hl_fill
                    ws.row_dimensions[cur_r + 1].height = 30

            # 차트 영역 행 높이 균일화
            for r in range(2, max(row_anchor + 10, 60)):
                if ws.row_dimensions[r].height is None:
                    ws.row_dimensions[r].height = 15.5

            self._emit_step("3단계: 엑셀 파일 저장 중...", 95, file_idx, total_files, is_batch)
            wb.save(out_xlsx)

            chart_cnt = len(ws._charts)
            self.log_msg.emit(f"  => 엑셀 및 차트 저장 완료: {out_xlsx}")
            self.log_msg.emit(
                f"     (시트: '요약', {len(summary):,}행 × {len(headers)}열, 엑셀 차트 {chart_cnt}종 생성)"
            )
            if idle_summary:
                self.log_msg.emit(f"     {idle_summary}")

            return {
                "xlsx_path": out_xlsx,
                "summary_df": summary,
                "time_label": time_label,
                "col_meta": col_meta,
                "dual_labels": dual_labels,
                "dual_labels_list": dual_labels_list,
                "stats_rows": stats_rows,
                "idle_summary": idle_summary,
                "fuel_metrics": fuel_metrics,
                "chart_count": chart_cnt,
                "total_span_s": total_span_s,
            }

    def _generate_ev_sim_xlsx(self, csv_list: list[str], is_batch: bool) -> tuple[str | None, dict | None]:
        """실행 DBC 차종별 템플릿을 복사해 전동화 시뮬레이션 엑셀을 추가 생성."""
        if generate_ev_simulation_excel is None or not csv_list:
            return None, None
        try:
            if not is_batch:
                sim_xlsx_path = os.path.splitext(csv_list[0])[0] + "_전동화시뮬레이션.xlsx"
            else:
                out_dir = os.path.dirname(os.path.abspath(csv_list[0]))
                folder_name = os.path.basename(out_dir) or "전동화"
                sim_xlsx_path = os.path.join(out_dir, f"{folder_name}_전동화시뮬레이션.xlsx")

            self.progress.emit("4단계: 차종별 전동화 시뮬레이션 엑셀 생성 중...", 97)
            sim_res = generate_ev_simulation_excel(csv_list, sim_xlsx_path, dbc_hint=self.dbc_hint)
            if sim_res.get("skipped"):
                if sim_res.get("message"):
                    self.log_msg.emit(f"  [안내] {sim_res['message']}")
                return None, sim_res

            v_type = sim_res.get("vehicle_type") or "전동화"
            tpl_name = os.path.basename(sim_res.get("template_path") or "")
            tpl_tag = f", 템플릿: {tpl_name}" if tpl_name else ""
            if sim_res.get("ok"):
                extra = f", 누락 {sim_res['missing_count']}건" if sim_res.get("missing_count") else ""
                self.log_msg.emit(
                    f"  => [{v_type}] 전동화 시뮬레이션 엑셀 저장 완료: {sim_xlsx_path} "
                    f"(유효 {sim_res.get('valid_count', 0)}건{extra}{tpl_tag})"
                )
            else:
                self.log_msg.emit(
                    f"  => [{v_type}] 전동화 시뮬레이션 엑셀 저장 완료 (필수 데이터 누락 안내 기록{tpl_tag}): {sim_xlsx_path}"
                )
                if sim_res.get("message"):
                    self.log_msg.emit(f"     안내: {sim_res['message']}")
            return sim_xlsx_path, sim_res
        except Exception as exc:
            self.log_msg.emit(f"  [주의] 전동화 시뮬레이션 엑셀 추가 생성 중 오류: {exc}")
            return None, {"ok": False, "error": str(exc)}

    def run(self):
        try:
            if not self.csv_paths:
                raise RuntimeError("변환할 .csv 파일이 없습니다.")
            total_files = len(self.csv_paths)
            is_batch = self.from_folder or total_files > 1

            if not is_batch:
                res = self._convert_single_csv(self.csv_paths[0], 0, 1, False)
                sim_xlsx_path, sim_res = self._generate_ev_sim_xlsx([self.csv_paths[0]], False)
                res["batch_mode"] = False
                res["out_xlsxs"] = [res["xlsx_path"]]
                res["failed_items"] = []
                res["sim_xlsx_path"] = sim_xlsx_path
                res["sim_result"] = sim_res
                self.progress.emit("③ 엑셀 파일 및 전동화 시뮬레이션 생성이 완료되었습니다!", 100)
                self.finished_ok.emit(res)
                return

            self.log_msg.emit(f"\n[③ CSV → 엑셀 일괄 변환 시작] 총 {total_files}개 파일")
            out_xlsxs: list[str] = []
            failed_items: list[tuple[str, str]] = []
            last_res: dict | None = None

            for idx, csv_p in enumerate(self.csv_paths):
                try:
                    res = self._convert_single_csv(csv_p, idx, total_files, True)
                    out_xlsxs.append(res["xlsx_path"])
                    last_res = res
                except Exception as exc:
                    failed_items.append((csv_p, str(exc)))
                    self.log_msg.emit(f"  [오류] {os.path.basename(csv_p)} 변환 실패: {exc}")

            if last_res is None:
                preview = "\n".join(f"- {os.path.basename(p)}: {m}" for p, m in failed_items[:5])
                raise RuntimeError(f"모든 CSV 파일의 엑셀 변환에 실패했습니다.\n{preview}")

            sim_xlsx_path, sim_res = self._generate_ev_sim_xlsx(self.csv_paths, True)
            last_res["batch_mode"] = True
            last_res["out_xlsxs"] = out_xlsxs
            last_res["failed_items"] = failed_items
            last_res["sim_xlsx_path"] = sim_xlsx_path
            last_res["sim_result"] = sim_res
            self.log_msg.emit(
                f"\n[③ CSV → 엑셀 일괄 변환 완료] 성공 {len(out_xlsxs)}개 / 실패 {len(failed_items)}개"
            )
            self.progress.emit(
                f"③ 엑셀 일괄 변환 완료 ({len(out_xlsxs)}개 성공"
                + (f", {len(failed_items)}개 실패" if failed_items else "")
                + ")",
                100,
            )
            self.finished_ok.emit(last_res)
        except Exception as e:
            self.failed.emit(str(e))


# =============================================================================
# 클라우드 자동 업로드 워커 (CloudExplorer.exe 헤드리스 CLI 호출)
# =============================================================================
class CloudUploadWorker(QThread):
    progress = pyqtSignal(str, int)
    log_msg = pyqtSignal(str)
    finished_ok = pyqtSignal(int, str, str)  # uploaded_count, drive_display_path, step_label
    failed = pyqtSignal(str)

    def __init__(
        self,
        exe_path: str,
        drive_folder_id: str,
        local_root: str,
        files: list[str],
        drive_display_path: str,
        step_label: str,
    ):
        super().__init__()
        self.exe_path = exe_path
        self.drive_folder_id = drive_folder_id
        self.local_root = local_root
        self.files = list(files)
        self.drive_display_path = drive_display_path
        self.step_label = step_label

    def run(self):
        tmp_dir = ""
        try:
            import subprocess

            tmp_dir = tempfile.mkdtemp(prefix="vdb_cloud_up_")
            manifest_path = os.path.join(tmp_dir, "manifest.json")
            result_path = os.path.join(tmp_dir, "result.json")
            payload = {
                "drive_folder_id": self.drive_folder_id,
                "local_root": self.local_root,
                "files": self.files,
                "result_path": result_path,
            }
            with open(manifest_path, "w", encoding="utf-8") as fh:
                json.dump(payload, fh, ensure_ascii=False, indent=2)

            self.progress.emit(
                f"☁️ 구글 드라이브 동일 폴더에 {self.step_label} {len(self.files)}개 업로드 중...",
                95,
            )
            self.log_msg.emit(
                f"[클라우드 자동 저장] {len(self.files)}개 {self.step_label} 파일 → "
                f"{self.drive_display_path or self.drive_folder_id} 업로드 시작..."
            )

            creationflags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
            proc = subprocess.run(
                [self.exe_path, "--upload-manifest", manifest_path],
                cwd=os.path.dirname(self.exe_path),
                capture_output=True,
                text=True,
                creationflags=creationflags,
            )

            if os.path.isfile(result_path):
                with open(result_path, "r", encoding="utf-8") as fh:
                    res = json.load(fh)
                if res.get("ok"):
                    uploaded = int(res.get("uploaded", len(self.files)))
                    self.progress.emit(
                        f"☁️ 구글 드라이브 업로드 완료 ({uploaded}개 {self.step_label})",
                        100,
                    )
                    self.log_msg.emit(
                        f"[클라우드 자동 저장 완료] {uploaded}개 {self.step_label} 파일이 "
                        f"구글 드라이브({self.drive_display_path or self.drive_folder_id})에 저장되었습니다."
                    )
                    self.finished_ok.emit(uploaded, self.drive_display_path, self.step_label)
                    return
                err_msg = res.get("error") or f"업로드 실패 (종료 코드 {proc.returncode})"
                self.failed.emit(err_msg)
                return

            if proc.returncode == 0:
                self.finished_ok.emit(len(self.files), self.drive_display_path, self.step_label)
            else:
                err_txt = (proc.stderr or proc.stdout or f"종료 코드 {proc.returncode}").strip()
                self.failed.emit(f"클라우드 업로드 실패: {err_txt}")
        except Exception as exc:
            self.failed.emit(f"클라우드 업로드 오류: {exc}")
        finally:
            if tmp_dir and os.path.isdir(tmp_dir):
                shutil.rmtree(tmp_dir, ignore_errors=True)


# =============================================================================
# 메인 PyQt6 윈도우
# =============================================================================
APP_VERSION = "V0.5"
COPYRIGHT_TEXT = "Copyright @ 2026 알오씨오토시스템(주) All rights reserved."


class BLFAnalyzerWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"차량 평가 데이터 분석기 {APP_VERSION}")
        self.resize(1240, 880)
        self.setMinimumSize(1020, 760)
        self.setAcceptDrops(True)

        self.script_dir = (
            os.path.dirname(sys.executable)
            if getattr(sys, "frozen", False)
            else os.path.dirname(os.path.abspath(__file__))
        )
        # 루트 폴더의 '핵심항목' 폴더 (exe 실행 시 exe 폴더, 소스 실행 시 상위 프로젝트 루트 우선)
        if getattr(sys, "frozen", False):
            self.root_dir = self.script_dir
        elif os.path.basename(self.script_dir).lower() == "datatochart" and os.path.isdir(os.path.dirname(self.script_dir)):
            self.root_dir = os.path.dirname(self.script_dir)
        else:
            self.root_dir = self.script_dir
        self.core_presets_dir = os.path.join(self.root_dir, "핵심항목")
        if not os.path.isdir(self.core_presets_dir):
            for alt_dir in (
                os.path.join(self.root_dir, "VehicleDB_Analyzer", "핵심항목"),
                os.path.join(os.path.dirname(self.root_dir), "핵심항목"),
                os.path.join(os.getcwd(), "VehicleDB_Analyzer", "핵심항목"),
            ):
                if os.path.isdir(alt_dir):
                    self.core_presets_dir = alt_dir
                    break

        self.xlsx_path = ""
        self.csv_columns: list[str] = []
        self.time_col: str = "Time_s"
        self._updating_list = False
        self.active_core_preset_signals: list[str] | None = None
        self._worker: QThread | None = None
        self.dbc_units: dict[str, str] = {}
        self._dbc_units_dir: str = ""
        self.custom_names_path = os.path.join(self.script_dir, "signal_names.json")
        self.custom_names: dict[str, str] = self._load_custom_names()
        self.last_fuel_metrics: dict | None = None

        # Cloud Explorer 연동 상태 (로컬 작업 폴더 ↔ 구글 드라이브 폴더 ID 매핑)
        self._cloud_sync_map: dict[str, dict] = {}
        self._cloud_select_file = os.path.join(
            tempfile.gettempdir(), "VehicleDB_Analyzer_cloud_selection.json"
        )
        self._cloud_last_ts: float = self._read_cloud_selection_ts()
        self._cloud_upload_worker: QThread | None = None
        self._cloud_upload_queue: list[tuple[list[str], str, dict | None]] = []
        self._last_merge_cloud_sync: dict | None = None
        self._cloud_watch_timer = QTimer(self)
        self._cloud_watch_timer.setInterval(500)
        self._cloud_watch_timer.timeout.connect(self._poll_cloud_selection)
        self._cloud_watch_timer.start()

        self._apply_global_style()
        self._build_ui()
        self._init_toast_overlay()
        self._auto_detect_initial_files()

        if not HAS_CAN_LIBS:
            self.log("[안내] python-can / cantools가 설치되지 않아 ② BLF → CSV 기능은 패키지 설치 후 사용 가능합니다.")

    def _apply_global_style(self):
        self.setStyleSheet(
            """
            QMainWindow {
                background-color: #F8FAFC;
            }
            QWidget {
                font-family: "Malgun Gothic", "Segoe UI", sans-serif;
                font-size: 9.5pt;
                color: #1E293B;
            }
            QGroupBox {
                font-weight: bold;
                color: #0F172A;
                border: 1px solid #CBD5E1;
                border-radius: 8px;
                margin-top: 10px;
                padding: 12px 10px 10px 10px;
                background-color: #FFFFFF;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 12px;
                padding: 0 6px;
                color: #1E3A8A;
            }
            QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox {
                border: 1px solid #CBD5E1;
                border-radius: 5px;
                padding: 4px 8px;
                background-color: #FFFFFF;
                min-height: 20px;
            }
            QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus {
                border: 1.5px solid #2563EB;
            }
            QPushButton {
                border: 1px solid #CBD5E1;
                border-radius: 6px;
                padding: 6px 12px;
                background-color: #F1F5F9;
                font-weight: 600;
            }
            QPushButton:hover {
                background-color: #E2E8F0;
            }
            QPushButton:disabled {
                background-color: #E2E8F0;
                color: #94A3B8;
                border-color: #CBD5E1;
            }
            QPushButton#primaryBlue {
                background-color: #1D4ED8;
                color: #FFFFFF;
                border: none;
                padding: 9px 16px;
                font-size: 10pt;
            }
            QPushButton#primaryBlue:hover {
                background-color: #1E40AF;
            }
            QPushButton#primaryBlue:disabled {
                background-color: #CBD5E1;
                color: #64748B;
            }
            QPushButton#primaryGreen {
                background-color: #059669;
                color: #FFFFFF;
                border: none;
                padding: 10px 16px;
                font-size: 10pt;
            }
            QPushButton#primaryGreen:hover {
                background-color: #047857;
            }
            QPushButton#primaryGreen:disabled {
                background-color: #CBD5E1;
                color: #64748B;
            }
            QPushButton#darkBtn {
                background-color: #334155;
                color: #FFFFFF;
                border: none;
                padding: 6px 12px;
            }
            QPushButton#darkBtn:hover {
                background-color: #1E293B;
            }
            QListWidget {
                border: 1px solid #CBD5E1;
                border-radius: 6px;
                background-color: #FFFFFF;
                color: #0F172A;
                selection-background-color: #E5EAF0;
                selection-color: #0F172A;
                outline: none;
            }
            QListWidget::item {
                padding: 4px 6px;
                border-bottom: 1px solid #F1F5F9;
                color: #0F172A;
            }
            QListWidget::item:hover {
                background-color: #F4F7FA;
                color: #0F172A;
            }
            QListWidget::item:selected,
            QListWidget::item:selected:active,
            QListWidget::item:selected:!active {
                background-color: #E5EAF0;
                color: #0F172A;
                border-bottom: 1px solid #CBD5E1;
                font-weight: 600;
            }
            QTableWidget {
                background-color: #FFFFFF;
                color: #0F172A;
                selection-background-color: #E5EAF0;
                selection-color: #0F172A;
                gridline-color: #E2E8F0;
            }
            QTableWidget::item:selected,
            QTableWidget::item:selected:active,
            QTableWidget::item:selected:!active {
                background-color: #E5EAF0;
                color: #0F172A;
            }
            QProgressBar {
                border: 1px solid #CBD5E1;
                border-radius: 6px;
                text-align: center;
                background-color: #E2E8F0;
                height: 18px;
                font-weight: bold;
                color: #0F172A;
            }
            QProgressBar::chunk {
                background-color: #2563EB;
                border-radius: 5px;
            }
            QTabWidget::pane {
                border: 1px solid #CBD5E1;
                border-radius: 6px;
                background-color: #FFFFFF;
            }
            QTabBar::tab {
                background: #E2E8F0;
                color: #334155;
                padding: 7px 16px;
                margin-right: 3px;
                border-top-left-radius: 6px;
                border-top-right-radius: 6px;
                font-weight: bold;
            }
            QTabBar::tab:selected {
                background: #FFFFFF;
                color: #1D4ED8;
                border: 1px solid #CBD5E1;
                border-bottom-color: #FFFFFF;
            }
            """
        )

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root_lay = QVBoxLayout(central)
        root_lay.setContentsMargins(0, 0, 0, 0)
        root_lay.setSpacing(0)

        # 상단 헤더 배너
        header = QFrame()
        header.setStyleSheet("background-color: #1C2541;")
        header.setFixedHeight(56)
        h_lay = QHBoxLayout(header)
        h_lay.setContentsMargins(18, 0, 18, 0)

        lbl_title = QLabel(f"차량 평가 데이터 분석기  {APP_VERSION}")
        lbl_title.setStyleSheet("color: #FFFFFF; font-size: 13.5pt; font-weight: bold;")
        h_lay.addWidget(lbl_title)
        h_lay.addStretch()

        self.btn_open_folder = QPushButton("결과 폴더 열기")
        self.btn_open_folder.setObjectName("darkBtn")
        self.btn_open_folder.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_open_folder.clicked.connect(self._open_output_folder)
        h_lay.addWidget(self.btn_open_folder)

        root_lay.addWidget(header)

        # 본문 컨테이너
        body = QWidget()
        b_lay = QVBoxLayout(body)
        b_lay.setContentsMargins(14, 12, 14, 12)
        b_lay.setSpacing(10)
        root_lay.addWidget(body, 1)

        # 1. ① VSB -> BLF 변환 섹션
        step0_group = QGroupBox(" 1단계: VSB → BLF 변환 (결과 BLF는 VSB와 동일 폴더·동일 이름으로 저장) ")
        s0_lay = QHBoxLayout(step0_group)
        s0_lay.setSpacing(8)
        s0_lay.addWidget(QLabel("VSB 파일/폴더:"))
        self.ed_vsb = QLineEdit()
        self.ed_vsb.setPlaceholderText("변환할 .vsb 파일 또는 .vsb 파일들이 들어있는 폴더를 선택하세요...")
        s0_lay.addWidget(self.ed_vsb, 1)
        self.btn_browse_vsb = QPushButton("VSB 찾기")
        self.btn_browse_vsb.setToolTip("단일 .vsb 파일을 선택합니다 (해당 파일만 BLF로 변환)")
        self.btn_browse_vsb.clicked.connect(self._browse_vsb)
        s0_lay.addWidget(self.btn_browse_vsb)
        self.btn_browse_vsb_dir = QPushButton("폴더 찾기")
        self.btn_browse_vsb_dir.setToolTip(".vsb 파일들이 들어있는 폴더를 선택합니다 (폴더 내 모든 .vsb 파일을 순서대로 BLF 변환)")
        self.btn_browse_vsb_dir.clicked.connect(self._browse_vsb_dir)
        s0_lay.addWidget(self.btn_browse_vsb_dir)
        self.btn_merge_vsb = QPushButton("파일 병합")
        self.btn_merge_vsb.setToolTip("여러 개의 .vsb 파일을 하나의 .vsb 파일로 병합합니다 (저장 후 1단계 칸에 자동 입력)")
        self.btn_merge_vsb.clicked.connect(self._merge_vsb_files)
        s0_lay.addWidget(self.btn_merge_vsb)
        self.btn_cloud = QPushButton("클라우드")
        self.btn_cloud.setToolTip("클라우드 탐색기(CloudExplorer.exe)를 실행합니다")
        self.btn_cloud.clicked.connect(self._launch_cloud_explorer)
        s0_lay.addWidget(self.btn_cloud)
        self.btn_run_blf = QPushButton("① VSB → BLF 변환 실행")
        self.btn_run_blf.setObjectName("primaryBlue")
        self.btn_run_blf.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_run_blf.setMinimumWidth(210)
        self.btn_run_blf.clicked.connect(self._run_step0_blf)
        s0_lay.addWidget(self.btn_run_blf)
        b_lay.addWidget(step0_group)

        # 2. ② BLF -> CSV 변환 섹션
        step1_group = QGroupBox(" 2단계: BLF → CSV 변환 (결과 CSV는 BLF와 동일 폴더·동일 이름으로 저장) ")
        s1_grid = QGridLayout(step1_group)
        s1_grid.setSpacing(8)

        s1_grid.addWidget(QLabel("BLF 파일/폴더:"), 0, 0)
        self.ed_blf = QLineEdit()
        self.ed_blf.setPlaceholderText("① VSB 변환 후 자동 입력되거나 변환할 .blf 파일 또는 폴더를 선택하세요...")
        s1_grid.addWidget(self.ed_blf, 0, 1)
        self.btn_browse_blf = QPushButton("BLF 찾기")
        self.btn_browse_blf.setToolTip("단일 .blf 파일을 선택합니다 (해당 파일만 CSV로 변환)")
        self.btn_browse_blf.clicked.connect(self._browse_blf)
        s1_grid.addWidget(self.btn_browse_blf, 0, 2)
        self.btn_browse_blf_dir = QPushButton("폴더 찾기")
        self.btn_browse_blf_dir.setToolTip(".blf 파일들이 들어있는 폴더를 선택합니다 (폴더 내 모든 .blf 파일을 순서대로 CSV 변환)")
        self.btn_browse_blf_dir.clicked.connect(self._browse_blf_dir)
        s1_grid.addWidget(self.btn_browse_blf_dir, 0, 3)

        s1_grid.addWidget(QLabel("DBC 폴더:"), 1, 0)
        self.ed_dbc = QLineEdit()
        self.ed_dbc.setPlaceholderText(".dbc 파일들이 들어있는 폴더를 선택하세요 (BLF 선택 시 자동 탐색)")
        s1_grid.addWidget(self.ed_dbc, 1, 1, 1, 2)
        self.btn_browse_dbc = QPushButton("폴더 찾기")
        self.btn_browse_dbc.clicked.connect(self._browse_dbc_dir)
        s1_grid.addWidget(self.btn_browse_dbc, 1, 3)

        opt1_lay = QHBoxLayout()
        opt1_lay.addWidget(QLabel("CSV 시간 간격:"))
        self.rb_100ms = QRadioButton("0.1초")
        self.rb_500ms = QRadioButton("0.5초 (권장)")
        self.rb_1s = QRadioButton("1초 (경량)")
        self.rb_raw = QRadioButton("원본 (대용량)")
        self.rb_500ms.setChecked(True)
        self.resample_group = QButtonGroup(self)
        self.resample_group.addButton(self.rb_100ms)
        self.resample_group.addButton(self.rb_500ms)
        self.resample_group.addButton(self.rb_1s)
        self.resample_group.addButton(self.rb_raw)
        opt1_lay.addWidget(self.rb_100ms)
        opt1_lay.addWidget(self.rb_500ms)
        opt1_lay.addWidget(self.rb_1s)
        opt1_lay.addWidget(self.rb_raw)
        opt1_lay.addStretch()

        self.btn_run_csv = QPushButton("② BLF → CSV 변환 실행")
        self.btn_run_csv.setObjectName("primaryBlue")
        self.btn_run_csv.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_run_csv.setMinimumWidth(210)
        self.btn_run_csv.clicked.connect(self._run_step1_csv)
        opt1_lay.addWidget(self.btn_run_csv)

        s1_grid.addLayout(opt1_lay, 2, 0, 1, 4)
        b_lay.addWidget(step1_group)

        # 3. 메인 스플리터 (좌: ③ CSV 차량 데이터 선택 / 우: 그래프·요약·로그 뷰어)
        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setHandleWidth(6)
        b_lay.addWidget(splitter, 1)

        # --- 좌측: CSV 데이터 선택 & 엑셀/그래프 실행 패널 ---
        left_group = QGroupBox(" 3단계: CSV 차량 데이터 선택 → 동일 이름 엑셀(.xlsx) 생성 && 그래프 ")
        l_lay = QVBoxLayout(left_group)
        l_lay.setSpacing(8)

        csv_row = QHBoxLayout()
        csv_row.addWidget(QLabel("CSV:"))
        self.ed_csv = QLineEdit()
        self.ed_csv.setPlaceholderText("② BLF 변환 후 자동 연결되거나 기존 CSV 파일/폴더를 선택하세요")
        csv_row.addWidget(self.ed_csv, 1)
        self.btn_browse_csv = QPushButton("CSV 열기")
        self.btn_browse_csv.setToolTip("단일 .csv 파일을 선택합니다 (해당 파일만 엑셀 변환)")
        self.btn_browse_csv.clicked.connect(self._browse_csv)
        csv_row.addWidget(self.btn_browse_csv)
        self.btn_browse_csv_dir = QPushButton("폴더 찾기")
        self.btn_browse_csv_dir.setToolTip(".csv 파일들이 들어있는 폴더를 선택합니다 (폴더 내 모든 .csv 파일을 순서대로 엑셀 변환)")
        self.btn_browse_csv_dir.clicked.connect(self._browse_csv_dir)
        csv_row.addWidget(self.btn_browse_csv_dir)
        l_lay.addLayout(csv_row)

        # 검색 & 선택 보조 버튼
        search_row = QHBoxLayout()
        self.ed_search = QLineEdit()
        self.ed_search.setPlaceholderText("차량 데이터(시그널명/한글명) 검색...")
        self.ed_search.setClearButtonEnabled(True)
        self.ed_search.textChanged.connect(self._filter_signal_list)
        search_row.addWidget(self.ed_search, 1)
        self.lbl_sel_count = QLabel("선택: 0개")
        self.lbl_sel_count.setStyleSheet("color: #1D4ED8; font-weight: bold;")
        search_row.addWidget(self.lbl_sel_count)
        l_lay.addLayout(search_row)

        quick_row = QHBoxLayout()
        self.btn_sel_core = QPushButton("항목 선택")
        self.btn_sel_core.setToolTip("CSV 채널 선택·임의 이름 저장(루트 핵심항목 폴더) 및 저장된 목록 불러오기")
        self.btn_sel_core.clicked.connect(self._select_core_signals)
        self.btn_sel_all = QPushButton("전체 선택")
        self.btn_sel_all.clicked.connect(lambda: self._set_visible_checked(True))
        self.btn_sel_none = QPushButton("전체 해제")
        self.btn_sel_none.clicked.connect(lambda: self._set_all_checked(False))
        quick_row.addWidget(self.btn_sel_core)
        quick_row.addWidget(self.btn_sel_all)
        quick_row.addWidget(self.btn_sel_none)
        l_lay.addLayout(quick_row)

        # 체크박스 시그널 리스트
        self.list_signals = QListWidget()
        self.list_signals.setMinimumHeight(88)
        self.list_signals.itemChanged.connect(self._on_signal_item_changed)
        self.list_signals.itemDoubleClicked.connect(self._edit_signal_item_name)
        l_lay.addWidget(self.list_signals, 1)

        # 엑셀 & 그래프 세부 옵션
        opt2_box = QFrame()
        opt2_box.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        opt2_box.setStyleSheet("QFrame { background-color: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px; }")
        opt2_lay = QVBoxLayout(opt2_box)
        opt2_lay.setContentsMargins(8, 8, 8, 8)
        opt2_lay.setSpacing(8)
        opt2_lay.setSizeConstraint(QLayout.SizeConstraint.SetMinimumSize)

        agg_row = QHBoxLayout()
        agg_row.setContentsMargins(0, 0, 0, 0)
        agg_row.setSpacing(6)
        agg_row.addWidget(QLabel("엑셀 집계:"))
        self.rb_agg_0_1s = QRadioButton("0.1초")
        self.rb_agg_0_5s = QRadioButton("0.5초")
        self.rb_agg_1s = QRadioButton("1초")
        self.rb_agg_5s = QRadioButton("5초")
        self.rb_agg_10s = QRadioButton("10초")
        self.rb_agg_raw = QRadioButton("CSV")
        self.rb_agg_raw.setToolTip("CSV 원본 그대로 유지")
        self.rb_agg_1s.setChecked(True)
        self._agg_radio_map = [
            (self.rb_agg_0_1s, "0.1s"),
            (self.rb_agg_0_5s, "0.5s"),
            (self.rb_agg_1s, "1s"),
            (self.rb_agg_5s, "5s"),
            (self.rb_agg_10s, "10s"),
            (self.rb_agg_raw, "raw"),
        ]
        self.agg_group = QButtonGroup(self)
        for rb, _ in self._agg_radio_map:
            self.agg_group.addButton(rb)
            agg_row.addWidget(rb)
        agg_row.addStretch()
        opt2_lay.addLayout(agg_row)

        dual_hdr_row = QHBoxLayout()
        dual_hdr_row.setContentsMargins(0, 0, 0, 0)
        dual_hdr_row.setSpacing(6)
        self.chk_dual = QCheckBox("2중 축 비교 차트 추가")
        self.chk_dual.setChecked(True)
        self.chk_dual.toggled.connect(self._toggle_dual_combos)
        dual_hdr_row.addWidget(self.chk_dual)
        dual_hdr_row.addStretch()

        self.btn_clear_dual = QPushButton("비우기")
        self.btn_clear_dual.setFixedSize(126, 30)
        self.btn_clear_dual.setToolTip("추가된 비교 차트 목록을 모두 비웁니다")
        self.btn_clear_dual.setStyleSheet("padding: 3px 10px;")
        self.btn_clear_dual.clicked.connect(self._clear_dual_pairs)
        dual_hdr_row.addWidget(self.btn_clear_dual)
        opt2_lay.addLayout(dual_hdr_row)

        btn_col_w = 126
        btn_row_h = 30
        btn_gap = 6

        dual_body = QHBoxLayout()
        dual_body.setContentsMargins(0, 0, 0, 0)
        dual_body.setSpacing(8)

        dual_left_col = QVBoxLayout()
        dual_left_col.setContentsMargins(0, 0, 0, 0)
        dual_left_col.setSpacing(btn_gap)

        dual_row = QHBoxLayout()
        dual_row.setContentsMargins(0, 0, 0, 0)
        dual_row.setSpacing(6)
        dual_row.addWidget(QLabel("좌축:"))
        self.cb_dual_1 = QComboBox()
        self.cb_dual_1.setFixedHeight(btn_row_h)
        self.cb_dual_1.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        dual_row.addWidget(self.cb_dual_1, 1)
        dual_row.addWidget(QLabel("우축:"))
        self.cb_dual_2 = QComboBox()
        self.cb_dual_2.setFixedHeight(btn_row_h)
        self.cb_dual_2.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        dual_row.addWidget(self.cb_dual_2, 1)
        dual_left_col.addLayout(dual_row)

        self.list_dual_pairs = QListWidget()
        self.list_dual_pairs.setFixedHeight(btn_row_h * 3 + btn_gap * 2)  # 오른쪽 버튼 3개 + 간격 2개 높이와 정확히 일치
        self.list_dual_pairs.setToolTip(
            "여기에 추가된 모든 2중 축 비교 그래프가 한꺼번에 그려집니다.\n"
            "(비어 있으면 위 좌축·우축 조합 1개만 생성 · 더블클릭 시 삭제)"
        )
        self.list_dual_pairs.itemDoubleClicked.connect(self._remove_dual_pair_item)
        dual_left_col.addWidget(self.list_dual_pairs)

        dual_right_col = QVBoxLayout()
        dual_right_col.setContentsMargins(0, 0, 0, 0)
        dual_right_col.setSpacing(btn_gap)

        self.btn_add_dual = QPushButton("+ 추가")
        self.btn_add_dual.setFixedSize(btn_col_w, btn_row_h)
        self.btn_add_dual.setToolTip("현재 선택한 좌축·우축 조합을 아래 비교 차트 목록에 추가합니다")
        self.btn_add_dual.setStyleSheet("padding: 3px 10px;")
        self.btn_add_dual.clicked.connect(lambda: self._add_dual_pair())
        dual_right_col.addWidget(self.btn_add_dual)

        self.btn_del_dual = QPushButton("선택 삭제")
        self.btn_del_dual.setFixedSize(btn_col_w, btn_row_h)
        self.btn_del_dual.setToolTip("목록에서 선택한 비교 차트를 제거합니다")
        self.btn_del_dual.setStyleSheet("padding: 3px 10px;")
        self.btn_del_dual.clicked.connect(self._remove_selected_dual_pair)
        dual_right_col.addWidget(self.btn_del_dual)

        self.btn_run_excel = QPushButton("③ 차트 그리기")
        self.btn_run_excel.setObjectName("primaryGreen")
        self.btn_run_excel.setFixedSize(btn_col_w, btn_row_h)
        self.btn_run_excel.setStyleSheet("padding: 4px 10px; font-size: 9.5pt;")
        self.btn_run_excel.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_run_excel.setToolTip("선택한 차량 데이터와 비교 차트로 엑셀(.xlsx) 생성 및 그래프 그리기")
        self.btn_run_excel.clicked.connect(self._run_step2_excel_and_chart)
        dual_right_col.addWidget(self.btn_run_excel)

        self.btn_open_xlsx = QPushButton("엑셀 열기")
        self.btn_open_xlsx.setFixedSize(btn_col_w, btn_row_h)
        self.btn_open_xlsx.setStyleSheet("padding: 3px 10px;")
        self.btn_open_xlsx.setEnabled(False)
        self.btn_open_xlsx.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_open_xlsx.clicked.connect(self._open_excel_file)
        dual_right_col.addWidget(self.btn_open_xlsx)

        dual_body.addLayout(dual_left_col, 1)
        dual_body.addLayout(dual_right_col, 0)
        opt2_lay.addLayout(dual_body)
        l_lay.addWidget(opt2_box)

        splitter.addWidget(left_group)

        # --- 우측: 그래프 미리보기 / 기초 통계 / 실행 로그 탭 ---
        self.tabs = QTabWidget()

        # 탭 1: 그래프 미리보기
        tab_chart = QWidget()
        tc_lay = QVBoxLayout(tab_chart)
        tc_lay.setContentsMargins(6, 6, 6, 6)
        tc_lay.setSpacing(4)

        self.figure = Figure(figsize=(8, 5), dpi=100)
        self.canvas = FigureCanvasQTAgg(self.figure)
        self.canvas.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)

        self.chart_scroll = QScrollArea()
        self.chart_scroll.setWidgetResizable(True)
        self.chart_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.chart_container = QWidget()
        self.chart_container_lay = QVBoxLayout(self.chart_container)
        self.chart_container_lay.setContentsMargins(0, 0, 0, 0)
        self.chart_container_lay.addWidget(self.canvas)
        self.chart_scroll.setWidget(self.chart_container)
        tc_lay.addWidget(self.chart_scroll, 1)
        self._draw_empty_chart_placeholder()

        self.tabs.addTab(tab_chart, "📈 그래프 미리보기")

        # 탭 2: 통계 요약 + 연료비 절감 / CO2 감축량 계산기
        tab_stats = QWidget()
        ts_outer = QVBoxLayout(tab_stats)
        ts_outer.setContentsMargins(0, 0, 0, 0)

        stats_scroll = QScrollArea()
        stats_scroll.setWidgetResizable(True)
        stats_scroll.setFrameShape(QFrame.Shape.NoFrame)
        stats_inner = QWidget()
        ts_lay = QVBoxLayout(stats_inner)
        ts_lay.setContentsMargins(10, 10, 10, 10)
        ts_lay.setSpacing(10)

        self.lbl_idle_banner = QLabel("엑셀 생성 후 항목별 통계 및 주행·공회전 분석 요약이 여기에 표시됩니다.")
        self.lbl_idle_banner.setWordWrap(True)
        self.lbl_idle_banner.setStyleSheet(
            "background-color: #EFF6FF; color: #1E3A8A; border: 1px solid #BFDBFE; "
            "border-radius: 6px; padding: 10px; font-weight: bold;"
        )
        ts_lay.addWidget(self.lbl_idle_banner)

        # 연료비 절감 & CO2 감축량 계산기 그룹
        eco_group = QGroupBox(" 연료비 절감 · CO₂ 감축량 계산기 (입력 변경 시 즉시 재계산) ")
        eco_lay = QVBoxLayout(eco_group)
        eco_lay.setSpacing(8)

        inp_grid = QGridLayout()
        inp_grid.setSpacing(6)

        inp_grid.addWidget(QLabel("연료 종류:"), 0, 0)
        self.cb_fuel_type = QComboBox()
        self.cb_fuel_type.addItem("경유 (디젤 · 2.58 kg/L)", ("diesel", 1650.0, 2.58))
        self.cb_fuel_type.addItem("휘발유 (가솔린 · 2.10 kg/L)", ("gasoline", 1700.0, 2.10))
        self.cb_fuel_type.addItem("LPG (1.87 kg/L)", ("lpg", 1050.0, 1.87))
        self.cb_fuel_type.addItem("직접 입력", ("custom", 1650.0, 2.58))
        self.cb_fuel_type.currentIndexChanged.connect(self._on_fuel_type_changed)
        inp_grid.addWidget(self.cb_fuel_type, 0, 1)

        inp_grid.addWidget(QLabel("연료 단가 (원/L):"), 0, 2)
        self.sp_fuel_price = QDoubleSpinBox()
        self.sp_fuel_price.setRange(0.0, 20000.0)
        self.sp_fuel_price.setDecimals(0)
        self.sp_fuel_price.setSingleStep(50.0)
        self.sp_fuel_price.setValue(1650.0)
        self.sp_fuel_price.setSuffix(" 원/L")
        self.sp_fuel_price.valueChanged.connect(self._recalc_fuel_and_co2)
        inp_grid.addWidget(self.sp_fuel_price, 0, 3)

        inp_grid.addWidget(QLabel("CO₂ 배출계수:"), 1, 0)
        self.sp_co2_factor = QDoubleSpinBox()
        self.sp_co2_factor.setRange(0.01, 10.0)
        self.sp_co2_factor.setDecimals(2)
        self.sp_co2_factor.setSingleStep(0.05)
        self.sp_co2_factor.setValue(2.58)
        self.sp_co2_factor.setSuffix(" kg/L")
        self.sp_co2_factor.valueChanged.connect(self._recalc_fuel_and_co2)
        inp_grid.addWidget(self.sp_co2_factor, 1, 1)

        inp_grid.addWidget(QLabel("일일 운행시간:"), 1, 2)
        self.sp_daily_hours = QDoubleSpinBox()
        self.sp_daily_hours.setRange(0.5, 24.0)
        self.sp_daily_hours.setDecimals(1)
        self.sp_daily_hours.setSingleStep(0.5)
        self.sp_daily_hours.setValue(8.0)
        self.sp_daily_hours.setSuffix(" 시간/일")
        self.sp_daily_hours.valueChanged.connect(self._recalc_fuel_and_co2)
        inp_grid.addWidget(self.sp_daily_hours, 1, 3)

        inp_grid.addWidget(QLabel("연간 운행일수:"), 2, 0)
        self.sp_annual_days = QSpinBox()
        self.sp_annual_days.setRange(1, 365)
        self.sp_annual_days.setValue(260)
        self.sp_annual_days.setSuffix(" 일/년")
        self.sp_annual_days.valueChanged.connect(self._recalc_fuel_and_co2)
        inp_grid.addWidget(self.sp_annual_days, 2, 1)

        inp_grid.addWidget(QLabel("절감 산정 기준:"), 2, 2)
        self.cb_saving_mode = QComboBox()
        self.cb_saving_mode.addItem("정차 공회전 절감 (실측 공회전 연료)", "idle")
        self.cb_saving_mode.addItem("모터/ePTO 전기구동 절감 (실측 구동 비중)", "motor")
        self.cb_saving_mode.addItem("목표 연료 절감률 직접 입력 (%)", "pct")
        self.cb_saving_mode.addItem("기존 기준 연비 대비 개선 (km/L)", "baseline_fe")
        self.cb_saving_mode.currentIndexChanged.connect(self._on_saving_mode_changed)
        inp_grid.addWidget(self.cb_saving_mode, 2, 3)

        self.lbl_saving_param = QLabel("공회전 절감 비율:")
        inp_grid.addWidget(self.lbl_saving_param, 3, 0)
        self.sp_saving_param = QDoubleSpinBox()
        self.sp_saving_param.setRange(0.0, 100.0)
        self.sp_saving_param.setDecimals(1)
        self.sp_saving_param.setSingleStep(5.0)
        self.sp_saving_param.setValue(100.0)
        self.sp_saving_param.setSuffix(" %")
        self.sp_saving_param.valueChanged.connect(self._recalc_fuel_and_co2)
        inp_grid.addWidget(self.sp_saving_param, 3, 1)

        self.lbl_est_fuel_rate = QLabel("기준 연료소모율:")
        inp_grid.addWidget(self.lbl_est_fuel_rate, 3, 2)
        self.sp_est_fuel_rate = QDoubleSpinBox()
        self.sp_est_fuel_rate.setRange(0.1, 100.0)
        self.sp_est_fuel_rate.setDecimals(2)
        self.sp_est_fuel_rate.setSingleStep(0.5)
        self.sp_est_fuel_rate.setValue(4.0)
        self.sp_est_fuel_rate.setSuffix(" L/h")
        self.sp_est_fuel_rate.setToolTip("CSV에 연료소모율(EngFuelRate) 시그널이 없을 때 사용할 기준 연료소모율(L/h)")
        self.sp_est_fuel_rate.valueChanged.connect(self._recalc_fuel_and_co2)
        inp_grid.addWidget(self.sp_est_fuel_rate, 3, 3)

        self.btn_export_eco_xlsx = QPushButton("계산 결과 엑셀 시트('연료비·CO2분석')에 저장")
        self.btn_export_eco_xlsx.setObjectName("primaryBlue")
        self.btn_export_eco_xlsx.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_export_eco_xlsx.setEnabled(False)
        self.btn_export_eco_xlsx.clicked.connect(self._export_eco_sheet_to_excel)
        inp_grid.addWidget(self.btn_export_eco_xlsx, 4, 0, 1, 4)

        eco_lay.addLayout(inp_grid)

        # 연료비 & CO2 결과 테이블
        self.tbl_eco = QTableWidget(6, 4)
        self.tbl_eco.setHorizontalHeaderLabels(["분석 항목", "측정 구간 실측", "연간 환산 (예상)", "환산 / 비고"])
        self.tbl_eco.verticalHeader().setVisible(False)
        self.tbl_eco.verticalHeader().setDefaultSectionSize(30)
        self.tbl_eco.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl_eco.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl_eco.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl_eco.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        self.tbl_eco.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.tbl_eco.setAlternatingRowColors(True)
        self.tbl_eco.setFixedHeight(216)
        eco_lay.addWidget(self.tbl_eco)

        # 계산식 안내 박스
        self.lbl_formula = QLabel(
            "적용 계산식:\n"
            "• 누적 연료량(L) = Σ [연료소모율(L/h) × Δt(s) ÷ 3600]  (연료소모율 미포함 CSV는 기준 연료소모율(L/h) × 측정시간 적용)\n"
            "• 연료비(원) = 연료량(L) × 연료 단가(원/L)   |   CO₂ 배출·감축량(kg) = 연료량(L) × CO₂ 배출계수(kg/L)\n"
            "• 연간 환산 배수 = (일일 운행시간 × 3600 ÷ 측정시간(s)) × 연간 운행일수\n"
            "• 소나무 식재 효과(그루/년) = 연간 CO₂ 감축량(kg) ÷ 6.6 (국립산림과학원 30년생 소나무 기준)"
        )
        self.lbl_formula.setWordWrap(True)
        self.lbl_formula.setStyleSheet(
            "background-color: #F8FAFC; color: #334155; border: 1px solid #CBD5E1; "
            "border-radius: 6px; padding: 8px 10px; font-size: 8.5pt; line-height: 1.4;"
        )
        eco_lay.addWidget(self.lbl_formula)
        ts_lay.addWidget(eco_group)

        # 항목별 기초 통계 테이블
        lbl_stat_hdr = QLabel("항목별 기초 통계 (최소 / 평균 / 최대 / 표준편차)")
        lbl_stat_hdr.setStyleSheet("font-weight: bold; color: #1E3A8A; margin-top: 4px;")
        ts_lay.addWidget(lbl_stat_hdr)

        self.tbl_stats = QTableWidget(0, 6)
        self.tbl_stats.setHorizontalHeaderLabels(["항목", "최소", "평균", "최대", "표준편차", "단위"])
        self.tbl_stats.verticalHeader().setVisible(False)
        self.tbl_stats.verticalHeader().setDefaultSectionSize(28)
        self.tbl_stats.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        for col_i in range(1, 6):
            self.tbl_stats.horizontalHeader().setSectionResizeMode(col_i, QHeaderView.ResizeMode.Stretch)
        self.tbl_stats.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.tbl_stats.setAlternatingRowColors(True)
        self.tbl_stats.setMinimumHeight(180)
        ts_lay.addWidget(self.tbl_stats, 1)

        stats_scroll.setWidget(stats_inner)
        ts_outer.addWidget(stats_scroll)
        self._recalc_fuel_and_co2()

        self.tabs.addTab(tab_stats, "📊 통계 요약")

        # 탭 3: 실행 로그
        tab_log = QWidget()
        tl_lay = QVBoxLayout(tab_log)
        tl_lay.setContentsMargins(8, 8, 8, 8)
        self.log_view = QPlainTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setFont(QFont("Consolas", 9))
        self.log_view.setStyleSheet("background-color: #0F172A; color: #E2E8F0; border-radius: 6px; padding: 6px;")
        tl_lay.addWidget(self.log_view)

        self.tabs.addTab(tab_log, "📝 실행 로그")

        splitter.addWidget(self.tabs)
        splitter.setSizes([430, 720])

        # 하단 진행률 바 & 상태 메시지
        prog_row = QHBoxLayout()
        self.pbar = QProgressBar()
        self.pbar.setRange(0, 100)
        self.pbar.setValue(0)
        self.pbar.setFixedWidth(240)
        prog_row.addWidget(self.pbar)

        self.lbl_status = QLabel("준비 완료 — VSB, BLF 또는 CSV 파일을 선택해 주세요.")
        self.lbl_status.setStyleSheet("color: #1E3A5F; font-weight: 600;")
        prog_row.addWidget(self.lbl_status, 1)

        self.lbl_copyright = QLabel(COPYRIGHT_TEXT)
        self.lbl_copyright.setStyleSheet("color: #64748B; font-size: 8.5pt; font-style: italic;")
        self.lbl_copyright.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        prog_row.addWidget(self.lbl_copyright)
        b_lay.addLayout(prog_row)

        # 작업 중 잠금 대상 위젯
        self._lockable_widgets = [
            self.ed_vsb, self.btn_browse_vsb, self.btn_browse_vsb_dir, self.btn_merge_vsb, self.btn_run_blf,
            self.ed_blf, self.btn_browse_blf, self.btn_browse_blf_dir,
            self.ed_dbc, self.btn_browse_dbc,
            self.rb_100ms, self.rb_500ms, self.rb_1s, self.rb_raw,
            self.btn_run_csv,
            self.ed_csv, self.btn_browse_csv, self.btn_browse_csv_dir,
            self.ed_search, self.btn_sel_core, self.btn_sel_all, self.btn_sel_none,
            self.list_signals,
            self.rb_agg_0_1s, self.rb_agg_0_5s, self.rb_agg_1s, self.rb_agg_5s, self.rb_agg_10s, self.rb_agg_raw,
            self.chk_dual, self.cb_dual_1, self.cb_dual_2,
            self.btn_clear_dual, self.btn_add_dual, self.list_dual_pairs, self.btn_del_dual,
            self.btn_run_excel,
        ]

    # ---------- 창 전체 드래그 앤 드롭 지원 ----------
    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, event):
        super().dragLeaveEvent(event)

    def dropEvent(self, event: QDropEvent):
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if paths:
            self._handle_dropped_paths(paths)
            event.acceptProposedAction()

    # ---------- 자동 사라짐 메시지 창 (Toast) ----------
    def _init_toast_overlay(self):
        self._toast_label = QLabel(self)
        self._toast_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._toast_label.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        self._toast_label.setStyleSheet(
            "QLabel {"
            "  background-color: rgba(28, 37, 65, 240);"
            "  color: #FFFFFF;"
            "  border: 1.5px solid #60A5FA;"
            "  border-radius: 10px;"
            "  padding: 14px 28px;"
            "  font-size: 11pt;"
            "  font-weight: bold;"
            "}"
        )
        self._toast_label.hide()
        self._toast_timer = QTimer(self)
        self._toast_timer.setSingleShot(True)
        self._toast_timer.timeout.connect(self._toast_label.hide)

    def _reposition_toast(self):
        if hasattr(self, "_toast_label") and self._toast_label.isVisible():
            self._toast_label.adjustSize()
            x = max(12, (self.width() - self._toast_label.width()) // 2)
            y = max(70, (self.height() - self._toast_label.height()) // 2)
            self._toast_label.move(x, y)

    def show_toast(self, message: str, duration_ms: int = 3000):
        """지정 시간(기본 3초) 후 자동으로 사라지는 메시지 창을 표시합니다."""
        self._toast_label.setText(f"✔  {message}")
        self._toast_label.adjustSize()
        self._toast_label.show()
        self._toast_label.raise_()
        self._reposition_toast()
        self._toast_timer.start(duration_ms)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._reposition_toast()

    # ---------- 유틸 ----------
    def log(self, text: str):
        self.log_view.appendPlainText(text)
        sb = self.log_view.verticalScrollBar()
        sb.setValue(sb.maximum())

    def set_status(self, text: str, pct: int | None = None):
        self.lbl_status.setText(text)
        if pct is not None:
            self.pbar.setValue(max(0, min(100, pct)))

    def set_busy(self, busy: bool):
        for w in self._lockable_widgets:
            w.setEnabled(not busy)
        if not busy:
            self._toggle_dual_combos(self.chk_dual.isChecked())
            self.btn_open_xlsx.setEnabled(bool(self.xlsx_path and os.path.isfile(self.xlsx_path)))

    def _toggle_dual_combos(self, enabled: bool):
        for w in (
            self.cb_dual_1,
            self.cb_dual_2,
            self.btn_clear_dual,
            self.btn_add_dual,
            self.list_dual_pairs,
            self.btn_del_dual,
        ):
            w.setEnabled(enabled)

    # ---------- 파일 탐색 및 자동 감지 ----------
    def _auto_detect_initial_files(self):
        if len(sys.argv) > 1 and os.path.exists(sys.argv[1]):
            self._handle_dropped_paths([os.path.abspath(sys.argv[1])])
            return

        vsbs = sorted(glob.glob(os.path.join(self.script_dir, "*.vsb")))
        if vsbs:
            self._set_vsb(os.path.abspath(vsbs[0]))
            return

        blfs = sorted(glob.glob(os.path.join(self.script_dir, "*.blf")))
        if blfs:
            self._set_blf(os.path.abspath(blfs[0]))
        else:
            for d in [os.path.join(self.script_dir, "DBC"), self.script_dir]:
                if os.path.isdir(d) and glob.glob(os.path.join(d, "*.dbc")):
                    self.ed_dbc.setText(os.path.abspath(d))
                    break
            csvs = sorted(glob.glob(os.path.join(self.script_dir, "*.csv")))
            if csvs:
                self._set_csv(os.path.abspath(csvs[0]), load_cols=True)

    @staticmethod
    def _parse_multi_paths(raw_text: str) -> list[str]:
        """입력창의 단일 경로 또는 ';'로 구분된 다중 파일 경로를 리스트로 반환합니다."""
        txt = (raw_text or "").strip()
        if not txt:
            return []
        if os.path.exists(txt):
            return [txt]
        parts = [p.strip() for p in txt.split(";") if p.strip()]
        return parts

    def _set_vsb_files(self, files: list[str]):
        ordered = sorted({os.path.abspath(p) for p in files if p}, key=_natural_sort_key)
        if not ordered:
            return
        if len(ordered) == 1:
            self._set_vsb(ordered[0])
            return
        self.ed_vsb.setText("; ".join(ordered))
        self.ed_vsb.setToolTip("\n".join(ordered))
        self.ed_blf.clear()
        self.ed_csv.clear()
        self.xlsx_path = ""
        self.btn_open_xlsx.setEnabled(False)
        self._auto_detect_dbc_for_dir(os.path.dirname(ordered[0]))

    def _set_blf_files(self, files: list[str]):
        ordered = sorted({os.path.abspath(p) for p in files if p}, key=_natural_sort_key)
        if not ordered:
            return
        if len(ordered) == 1:
            self._set_blf(ordered[0])
            return
        self.ed_blf.setText("; ".join(ordered))
        self.ed_blf.setToolTip("\n".join(ordered))
        self.ed_csv.clear()
        self.xlsx_path = ""
        self.btn_open_xlsx.setEnabled(False)
        self._auto_detect_dbc_for_dir(os.path.dirname(ordered[0]))

    def _set_csv_files(self, files: list[str], load_cols: bool = True):
        ordered = sorted({os.path.abspath(p) for p in files if p}, key=_natural_sort_key)
        if not ordered:
            return
        if len(ordered) == 1:
            self._set_csv(ordered[0], load_cols=load_cols)
            return
        self.ed_csv.setText("; ".join(ordered))
        self.ed_csv.setToolTip("\n".join(ordered))
        self.xlsx_path = ""
        self.btn_open_xlsx.setEnabled(False)
        self._auto_detect_dbc_for_dir(os.path.dirname(ordered[0]))
        if load_cols and os.path.isfile(ordered[0]):
            self._load_csv_columns(ordered[0])

    def _handle_dropped_paths(self, paths: list[str]):
        handled = False
        dropped_vsb: list[str] = []
        dropped_blf: list[str] = []
        dropped_csv: list[str] = []
        dropped_dirs: list[str] = []
        for p in paths:
            ap = os.path.abspath(p)
            if os.path.isfile(ap):
                low = ap.lower()
                if low.endswith(".vsb"):
                    dropped_vsb.append(ap)
                elif low.endswith(".blf"):
                    dropped_blf.append(ap)
                elif low.endswith(".csv"):
                    dropped_csv.append(ap)
            elif os.path.isdir(ap):
                dropped_dirs.append(ap)

        if dropped_vsb:
            self._set_vsb_files(dropped_vsb)
            self.log(f"[드래그 입력] VSB {len(dropped_vsb)}개: {', '.join(os.path.basename(x) for x in dropped_vsb[:5])}")
            self.set_status(f"VSB 파일 {len(dropped_vsb)}개가 입력되었습니다. [① VSB → BLF 변환 실행] 버튼을 눌러주세요.", 0)
            handled = True
        if dropped_blf:
            self._set_blf_files(dropped_blf)
            self.log(f"[드래그 입력] BLF {len(dropped_blf)}개: {', '.join(os.path.basename(x) for x in dropped_blf[:5])}")
            if not dropped_vsb:
                self.set_status(f"BLF 파일 {len(dropped_blf)}개가 입력되었습니다. [② BLF → CSV 변환 실행] 버튼을 눌러주세요.", 0)
            handled = True
        if dropped_csv:
            self._set_csv_files(dropped_csv, load_cols=True)
            self.log(f"[드래그 입력] CSV {len(dropped_csv)}개: {', '.join(os.path.basename(x) for x in dropped_csv[:5])}")
            if not dropped_vsb and not dropped_blf:
                self.set_status(f"CSV 파일 {len(dropped_csv)}개가 로드되었습니다. 원하는 차량 데이터를 선택하고 [③ 차트 그리기]를 눌러주세요.", 0)
            handled = True

        for ap in dropped_dirs:
            vsb_files = _find_vsb_files_in_dir(ap)
            blf_files = _find_blf_files_in_dir(ap)
            csv_files = _find_csv_files_in_dir(ap)
            dbc_cnt = len(glob.glob(os.path.join(ap, "*.dbc")))
            if vsb_files:
                self._set_vsb_dir(ap)
                self.log(f"[드래그 입력] VSB 폴더: {ap} (.vsb {len(vsb_files)}개)")
                self.set_status(
                    f"VSB 폴더가 입력되었습니다 (.vsb {len(vsb_files)}개). [① VSB → BLF 변환 실행] 버튼을 눌러주세요.",
                    0,
                )
                handled = True
            if blf_files:
                self._set_blf_dir(ap)
                self.log(f"[드래그 입력] BLF 폴더: {ap} (.blf {len(blf_files)}개)")
                if not vsb_files:
                    self.set_status(
                        f"BLF 폴더가 입력되었습니다 (.blf {len(blf_files)}개). [② BLF → CSV 변환 실행] 버튼을 눌러주세요.",
                        0,
                    )
                handled = True
            if csv_files:
                self._set_csv_dir(ap, load_cols=True)
                self.log(f"[드래그 입력] CSV 폴더: {ap} (.csv {len(csv_files)}개)")
                if not vsb_files and not blf_files:
                    self.set_status(
                        f"CSV 폴더가 입력되었습니다 (.csv {len(csv_files)}개). 차량 데이터를 선택하고 [③ 엑셀 생성 + 그래프 그리기]를 눌러주세요.",
                        0,
                    )
                handled = True
            if dbc_cnt > 0 or (not vsb_files and not blf_files and not csv_files):
                self.ed_dbc.setText(ap)
                self.log(f"[드래그 입력] DBC 폴더: {ap} (.dbc {dbc_cnt}개)")
                if self.list_signals.count() > 0:
                    self._ensure_dbc_units_loaded()
                    self._refresh_list_labels()
                handled = True

        if not handled:
            QMessageBox.warning(self, "파일 형식 확인", ".vsb 파일/폴더, .blf 파일/폴더, .csv 파일/폴더 또는 DBC 폴더를 선택해 주세요.")

    def _dir_from_edit(self, line_edit: QLineEdit) -> str:
        paths = self._parse_multi_paths(line_edit.text())
        if paths:
            first = paths[0]
            if os.path.isdir(first):
                return first
            parent = os.path.dirname(first)
            if os.path.isdir(parent):
                return parent
        return self.script_dir

    def _default_vehicle_db_dir(self) -> str:
        """1단계 VSB 기본 검색 폴더(인접 VehicleDB 폴더 우선, 없으면 G:\\Cowork\\Database\\VehicleDB → script_dir)를 반환합니다."""
        candidates = []
        bases = [self.script_dir]
        if getattr(sys, "frozen", False):
            bases.insert(0, os.path.dirname(os.path.abspath(sys.executable)))
        for base in bases:
            cur = os.path.abspath(base)
            for _ in range(3):
                candidates.append(os.path.join(cur, "VehicleDB"))
                parent = os.path.dirname(cur)
                if not parent or parent == cur:
                    break
                cur = parent
        candidates.append(r"G:\Cowork\Database\VehicleDB")
        for path in candidates:
            if path and os.path.isdir(path):
                return os.path.abspath(path)
        return self.script_dir

    def _vsb_start_dir(self) -> str:
        cur = self.ed_vsb.text().strip()
        if cur:
            return self._dir_from_edit(self.ed_vsb)
        return self._default_vehicle_db_dir()

    def _blf_start_dir(self) -> str:
        return self._dir_from_edit(self.ed_blf)

    def _csv_start_dir(self) -> str:
        return self._dir_from_edit(self.ed_csv)

    _VEHICLE_DIR_DBC_RE = re.compile(
        r"^(\d{4})_([^_]+)_([^_]+)_([^_]+)_([^_]+)_([^_]+)_(\d{6})(?:_(.+))?$"
    )

    def _collect_dbc_roots(self, base_dir: str) -> list[str]:
        """base_dir 및 실행 위치 상위 경로에서 DBC 루트 폴더 후보들을 순서대로 찾는다."""
        roots: list[str] = []
        seen: set[str] = set()

        def _add(path: str):
            if not path:
                return
            ap = os.path.abspath(path)
            key = os.path.normcase(ap)
            if key not in seen and os.path.isdir(ap):
                seen.add(key)
                roots.append(ap)

        for start, depth in ((base_dir, 4), (self.script_dir, 3)):
            if not start:
                continue
            cur = os.path.abspath(start)
            for _ in range(depth):
                _add(os.path.join(cur, "DBC"))
                _add(os.path.join(cur, "VehicleDB", "DBC"))
                parent = os.path.dirname(cur)
                if not parent or parent == cur:
                    break
                cur = parent
        return roots

    def _resolve_dbc_subfolder_for_dir(self, base_dir: str) -> tuple[str, str]:
        """차량 폴더 이름의 DBC 폴더명(예: 믹서360V)으로 DBC 하위 폴더 경로를 찾는다.

        반환값: (매칭된 DBC 폴더 절대경로, 매칭된 DBC 폴더명). 찾지 못하면 ("", "").
        """
        if not base_dir:
            return "", ""
        abs_dir = os.path.abspath(base_dir)
        dbc_roots = self._collect_dbc_roots(abs_dir)
        if not dbc_roots:
            return "", ""

        folder_names = [os.path.basename(abs_dir)]
        parent_name = os.path.basename(os.path.dirname(abs_dir))
        if parent_name and parent_name not in folder_names:
            folder_names.append(parent_name)

        # 1) 표준 폴더 규칙(id_차량명_제조사_대상_구분_DBC_yymmdd[_설명])에서 DBC 폴더명 추출
        for fname in folder_names:
            m = self._VEHICLE_DIR_DBC_RE.match(fname)
            if not m:
                continue
            dbc_name = m.group(6).strip()
            if not dbc_name:
                continue
            for root in dbc_roots:
                direct = os.path.join(root, dbc_name)
                if os.path.isdir(direct) and glob.glob(os.path.join(direct, "*.dbc")):
                    return os.path.abspath(direct), dbc_name
                # 대소문자 차이 허용
                try:
                    for entry in os.listdir(root):
                        if entry.lower() == dbc_name.lower():
                            cand = os.path.join(root, entry)
                            if os.path.isdir(cand) and glob.glob(os.path.join(cand, "*.dbc")):
                                return os.path.abspath(cand), entry
                except OSError:
                    pass

        # 2) 보조 매칭: 폴더명의 '_' 토큰과 DBC 루트 하위 폴더명이 정확히 일치하는 경우
        for fname in folder_names:
            tokens = [t.strip() for t in fname.split("_") if t.strip()]
            if len(tokens) < 2:
                continue
            token_lowers = {t.lower() for t in tokens}
            for root in dbc_roots:
                try:
                    for entry in sorted(os.listdir(root)):
                        if entry.lower() in token_lowers:
                            cand = os.path.join(root, entry)
                            if os.path.isdir(cand) and glob.glob(os.path.join(cand, "*.dbc")):
                                return os.path.abspath(cand), entry
                except OSError:
                    pass

        return "", ""

    def _auto_detect_dbc_for_dir(self, base_dir: str) -> str:
        # 1순위: 폴더 이름에 포함된 DBC 폴더명(예: 믹서360V)으로 자동 매칭
        matched_dir, matched_name = self._resolve_dbc_subfolder_for_dir(base_dir)
        if matched_dir:
            prev = os.path.abspath(self.ed_dbc.text().strip()) if self.ed_dbc.text().strip() else ""
            self.ed_dbc.setText(matched_dir)
            if os.path.normcase(prev) != os.path.normcase(matched_dir):
                cnt = len(glob.glob(os.path.join(matched_dir, "*.dbc")))
                self.log(f"[DBC 자동 매칭] 폴더명 '{matched_name}' → {matched_dir} (.dbc {cnt}개)")
            return matched_dir

        # 2순위: 기존 인근 DBC 폴더 탐색
        for cand in [
            os.path.join(base_dir, "DBC"),
            os.path.join(os.path.dirname(base_dir), "DBC"),
            base_dir,
            os.path.join(self.script_dir, "DBC"),
            self.script_dir,
        ]:
            if os.path.isdir(cand) and glob.glob(os.path.join(cand, "*.dbc")):
                ap = os.path.abspath(cand)
                self.ed_dbc.setText(ap)
                return ap
        return ""

    def _set_vsb(self, vsb_path: str):
        self.ed_vsb.setText(vsb_path)
        vsb_dir = os.path.dirname(vsb_path)
        stem = os.path.splitext(os.path.basename(vsb_path))[0]
        blf_path = os.path.join(vsb_dir, f"{stem}.blf")
        if os.path.isfile(blf_path):
            self._set_blf(blf_path)
        else:
            self.ed_blf.clear()
            self.ed_csv.clear()
            self.xlsx_path = ""
            self.btn_open_xlsx.setEnabled(False)
            self._auto_detect_dbc_for_dir(vsb_dir)

    def _set_vsb_dir(self, vsb_dir: str) -> list[str]:
        self.ed_vsb.setText(vsb_dir)
        self.ed_blf.clear()
        self.ed_csv.clear()
        self.xlsx_path = ""
        self.btn_open_xlsx.setEnabled(False)
        self._auto_detect_dbc_for_dir(vsb_dir)
        return _find_vsb_files_in_dir(vsb_dir)

    def _set_blf(self, blf_path: str):
        self.ed_blf.setText(blf_path)
        blf_dir = os.path.dirname(blf_path)
        stem = os.path.splitext(os.path.basename(blf_path))[0]
        csv_path = os.path.join(blf_dir, f"{stem}.csv")
        self.xlsx_path = os.path.join(blf_dir, f"{stem}.xlsx")
        self.btn_open_xlsx.setEnabled(os.path.isfile(self.xlsx_path))

        # 폴더명 기반 DBC 폴더 자동 매칭 및 인근 DBC 폴더 탐색
        self._auto_detect_dbc_for_dir(blf_dir)

        # 동일 이름의 CSV가 이미 존재하면 아래 박스에 채우고 컬럼 자동 로드
        if os.path.isfile(csv_path):
            self._set_csv(csv_path, load_cols=True)
        else:
            self.ed_csv.clear()

    def _set_blf_dir(self, blf_dir: str) -> list[str]:
        self.ed_blf.setText(blf_dir)
        self.ed_csv.clear()
        self.xlsx_path = ""
        self.btn_open_xlsx.setEnabled(False)
        self._auto_detect_dbc_for_dir(blf_dir)
        return _find_blf_files_in_dir(blf_dir)

    def _set_csv(self, csv_path: str, load_cols: bool = True):
        self.ed_csv.setText(csv_path)
        self.xlsx_path = os.path.splitext(csv_path)[0] + ".xlsx"
        self.btn_open_xlsx.setEnabled(os.path.isfile(self.xlsx_path))
        if load_cols and os.path.isfile(csv_path):
            self._load_csv_columns(csv_path)

    def _set_csv_dir(self, csv_dir: str, load_cols: bool = True) -> list[str]:
        self.ed_csv.setText(csv_dir)
        self.xlsx_path = ""
        self.btn_open_xlsx.setEnabled(False)
        self._auto_detect_dbc_for_dir(csv_dir)
        csv_files = _find_csv_files_in_dir(csv_dir)
        if load_cols and csv_files:
            self._load_csv_columns(csv_files[0])
        return csv_files

    def _browse_vsb(self):
        start_dir = self._vsb_start_dir()
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "VSB 파일 선택 (Ctrl/Shift로 다중 선택 가능)",
            start_dir,
            "Vehicle Spy VSB 파일 (*.vsb);;모든 파일 (*.*)",
        )
        if files:
            ordered = sorted({os.path.abspath(p) for p in files}, key=_natural_sort_key)
            self._set_vsb_files(ordered)
            if len(ordered) == 1:
                self.log(f"[파일 선택] VSB: {ordered[0]}")
                self.set_status("VSB 파일이 선택되었습니다. [① VSB → BLF 변환 실행] 버튼을 눌러주세요.", 0)
            else:
                preview = ", ".join(os.path.basename(p) for p in ordered[:5])
                if len(ordered) > 5:
                    preview += f" 외 {len(ordered) - 5}개"
                self.log(f"[다중 파일 선택] VSB {len(ordered)}개: {preview}")
                self.set_status(
                    f"VSB 파일 {len(ordered)}개가 선택되었습니다. [① VSB → BLF 변환 실행] 버튼을 눌러주세요.",
                    0,
                )

    def _browse_vsb_dir(self):
        d = QFileDialog.getExistingDirectory(self, "VSB 파일이 들어있는 폴더 선택", self._vsb_start_dir())
        if not d:
            return
        ad = os.path.abspath(d)
        vsb_files = _find_vsb_files_in_dir(ad)
        if not vsb_files:
            QMessageBox.warning(self, "VSB 없음", f"선택한 폴더에 .vsb 파일이 없습니다:\n{ad}")
            return
        self._set_vsb_dir(ad)
        preview = ", ".join(os.path.basename(p) for p in vsb_files[:5])
        if len(vsb_files) > 5:
            preview += f" 외 {len(vsb_files) - 5}개"
        self.log(f"[폴더 선택] VSB 폴더: {ad} (.vsb {len(vsb_files)}개: {preview})")
        self.set_status(
            f"VSB 폴더가 선택되었습니다 (.vsb {len(vsb_files)}개). [① VSB → BLF 변환 실행] 버튼을 눌러주세요.",
            0,
        )

    def _browse_blf(self):
        start_dir = self._blf_start_dir()
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "BLF 파일 선택 (Ctrl/Shift로 다중 선택 가능)",
            start_dir,
            "CAN BLF 파일 (*.blf);;모든 파일 (*.*)",
        )
        if files:
            ordered = sorted({os.path.abspath(p) for p in files}, key=_natural_sort_key)
            self._set_blf_files(ordered)
            if len(ordered) == 1:
                self.log(f"[파일 선택] BLF: {ordered[0]}")
                self.set_status("BLF 파일이 선택되었습니다. [② BLF → CSV 변환 실행] 버튼을 눌러주세요.", 0)
            else:
                preview = ", ".join(os.path.basename(p) for p in ordered[:5])
                if len(ordered) > 5:
                    preview += f" 외 {len(ordered) - 5}개"
                self.log(f"[다중 파일 선택] BLF {len(ordered)}개: {preview}")
                self.set_status(
                    f"BLF 파일 {len(ordered)}개가 선택되었습니다. [② BLF → CSV 변환 실행] 버튼을 눌러주세요.",
                    0,
                )

    def _browse_blf_dir(self):
        d = QFileDialog.getExistingDirectory(self, "BLF 파일이 들어있는 폴더 선택", self._blf_start_dir())
        if not d:
            return
        ad = os.path.abspath(d)
        blf_files = _find_blf_files_in_dir(ad)
        if not blf_files:
            QMessageBox.warning(self, "BLF 없음", f"선택한 폴더에 .blf 파일이 없습니다:\n{ad}")
            return
        self._set_blf_dir(ad)
        preview = ", ".join(os.path.basename(p) for p in blf_files[:5])
        if len(blf_files) > 5:
            preview += f" 외 {len(blf_files) - 5}개"
        self.log(f"[폴더 선택] BLF 폴더: {ad} (.blf {len(blf_files)}개: {preview})")
        self.set_status(
            f"BLF 폴더가 선택되었습니다 (.blf {len(blf_files)}개). [② BLF → CSV 변환 실행] 버튼을 눌러주세요.",
            0,
        )

    def _browse_dbc_dir(self):
        d = QFileDialog.getExistingDirectory(self, "DBC 파일이 들어있는 폴더 선택", self.ed_dbc.text() or self.script_dir)
        if d:
            ad = os.path.abspath(d)
            self.ed_dbc.setText(ad)
            cnt = len(glob.glob(os.path.join(ad, "*.dbc")))
            self.log(f"[폴더 선택] DBC 폴더: {ad} (.dbc {cnt}개)")
            if self.list_signals.count() > 0:
                self._ensure_dbc_units_loaded()
                self._refresh_list_labels()

    def _browse_csv(self):
        start_dir = self._csv_start_dir()
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "CSV 파일 선택 (Ctrl/Shift로 다중 선택 가능)",
            start_dir,
            "CSV 파일 (*.csv);;모든 파일 (*.*)",
        )
        if files:
            ordered = sorted({os.path.abspath(p) for p in files}, key=_natural_sort_key)
            self._set_csv_files(ordered, load_cols=True)
            if len(ordered) == 1:
                self.log(f"[파일 선택] CSV: {ordered[0]}")
            else:
                preview = ", ".join(os.path.basename(p) for p in ordered[:5])
                if len(ordered) > 5:
                    preview += f" 외 {len(ordered) - 5}개"
                self.log(f"[다중 파일 선택] CSV {len(ordered)}개: {preview}")
                self.set_status(
                    f"CSV 파일 {len(ordered)}개가 선택되었습니다. 차량 데이터를 선택하고 [③ 차트 그리기]를 눌러주세요.",
                    0,
                )

    def _browse_csv_dir(self):
        d = QFileDialog.getExistingDirectory(self, "CSV 파일이 들어있는 폴더 선택", self._csv_start_dir())
        if not d:
            return
        ad = os.path.abspath(d)
        csv_files = _find_csv_files_in_dir(ad)
        if not csv_files:
            QMessageBox.warning(self, "CSV 없음", f"선택한 폴더에 .csv 파일이 없습니다:\n{ad}")
            return
        self._set_csv_dir(ad, load_cols=True)
        preview = ", ".join(os.path.basename(p) for p in csv_files[:5])
        if len(csv_files) > 5:
            preview += f" 외 {len(csv_files) - 5}개"
        self.log(f"[폴더 선택] CSV 폴더: {ad} (.csv {len(csv_files)}개: {preview})")
        self.set_status(
            f"CSV 폴더가 선택되었습니다 (.csv {len(csv_files)}개). 차량 데이터를 선택하고 [③ 엑셀 생성 + 그래프 그리기]를 눌러주세요.",
            0,
        )

    def _open_output_folder(self):
        target = (
            self.xlsx_path
            or self.ed_csv.text().strip()
            or self.ed_blf.text().strip()
            or self.ed_vsb.text().strip()
            or self.script_dir
        )
        folder = target if os.path.isdir(target) else os.path.dirname(target)
        if folder and os.path.isdir(folder):
            open_path_in_os(folder)
        else:
            QMessageBox.information(self, "안내", "열 수 있는 결과 폴더가 아직 지정되지 않았습니다.")

    def _open_excel_file(self):
        if self.xlsx_path and os.path.isfile(self.xlsx_path):
            open_path_in_os(self.xlsx_path)
        else:
            QMessageBox.warning(self, "파일 없음", "생성된 엑셀(.xlsx) 파일을 찾을 수 없습니다.")

    # ---------- 한글 시그널명 관리 및 DBC 단위 로드 ----------
    def _load_custom_names(self) -> dict[str, str]:
        try:
            if os.path.isfile(self.custom_names_path):
                with open(self.custom_names_path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict):
                    return {str(k): str(v).strip() for k, v in data.items() if str(v).strip()}
        except Exception:
            pass
        return {}

    def _save_custom_names(self):
        try:
            with open(self.custom_names_path, "w", encoding="utf-8") as f:
                json.dump(self.custom_names, f, ensure_ascii=False, indent=2)
        except Exception as e:
            self.log(f"  [경고] 한글명 설정 저장 실패: {e}")

    def _ensure_dbc_units_loaded(self):
        dbc_dir = self.ed_dbc.text().strip()
        if not HAS_CAN_LIBS or not dbc_dir or not os.path.isdir(dbc_dir):
            return
        if self._dbc_units_dir == dbc_dir and self.dbc_units:
            return
        units: dict[str, str] = {}
        for dpath in sorted(glob.glob(os.path.join(dbc_dir, "*.dbc"))):
            try:
                db = cantools.database.load_file(dpath, strict=False)
                for m in db.messages:
                    if m.name == "VECTOR__INDEPENDENT_SIG_MSG":
                        continue
                    for s in m.signals:
                        if s.unit and s.name not in units:
                            units[s.name] = str(s.unit).strip()
            except Exception:
                continue
        self.dbc_units = units
        self._dbc_units_dir = dbc_dir

    def _get_korean_display_name(self, raw_col: str) -> str:
        """엑셀/그래프 출력에 사용할 표시명을 반환합니다.

        사용자 직접 편집명 -> 하드코딩된 CSV 이름 변경 매핑 -> 기존 컬럼명 그대로 순으로 적용합니다.
        """
        if raw_col in self.custom_names and self.custom_names[raw_col]:
            return self.custom_names[raw_col]
        return resolve_csv_rename(raw_col)

    def _format_list_label(self, raw_col: str) -> str:
        """GUI 선택 목록 표시용: '한글명  (원본영문명)' 형식."""
        ko = self._get_korean_display_name(raw_col)
        if ko and ko != raw_col:
            return f"{ko}  ({raw_col})"
        return raw_col

    def _refresh_list_labels(self):
        self._updating_list = True
        for i in range(self.list_signals.count()):
            item = self.list_signals.item(i)
            raw = str(item.data(Qt.ItemDataRole.UserRole))
            item.setText(self._format_list_label(raw))
        self._updating_list = False
        self._filter_signal_list(self.ed_search.text())
        self._update_selection_summary_and_combos()

    def _edit_current_signal_name(self):
        item = self.list_signals.currentItem()
        if item is None:
            QMessageBox.information(self, "항목 선택", "한글 이름을 수정할 항목을 목록에서 먼저 클릭해 주세요.")
            return
        self._edit_signal_item_name(item)

    def _edit_signal_item_name(self, item: QListWidgetItem):
        raw = str(item.data(Qt.ItemDataRole.UserRole))
        cur_ko = self._get_korean_display_name(raw)
        new_ko, ok = QInputDialog.getText(
            self,
            "한글 데이터 이름 수정",
            f"원본 CSV 항목명: {raw}\n\n엑셀 및 그래프에 표시할 간략한 한글 이름을 입력하세요.\n(비워두면 자동 한글명으로 복원됩니다)",
            text=cur_ko,
        )
        if not ok:
            return
        new_ko = new_ko.strip()
        if new_ko:
            self.custom_names[raw] = new_ko
        else:
            self.custom_names.pop(raw, None)
        self._save_custom_names()
        self._updating_list = True
        item.setText(self._format_list_label(raw))
        self._updating_list = False
        self._update_selection_summary_and_combos()
        self.log(f"  [한글명 설정] {raw} → {self._get_korean_display_name(raw)}")

    # ---------- CSV 컬럼 로딩 및 시그널 선택 UI ----------
    def _load_csv_columns(self, csv_path: str):
        try:
            header_cols = list(read_csv_flexible(csv_path, nrows=0).columns)
        except Exception as e:
            self.log(f"  [경고] CSV 헤더 읽기 실패: {e}")
            return

        if not header_cols:
            return

        refresh_csv_rename_map()
        self._ensure_dbc_units_loaded()
        self.active_core_preset_signals = None
        self.time_col = detect_time_column(header_cols) or header_cols[0]
        raw_cols = [c for c in header_cols if c != self.time_col]
        self.csv_columns = sort_columns_with_priority(raw_cols)

        self._updating_list = True
        self.list_signals.clear()

        has_known_core = any(is_default_core_signal(c) for c in self.csv_columns)
        for idx, col in enumerate(self.csv_columns):
            label = self._format_list_label(col)
            item = QListWidgetItem(label)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setData(Qt.ItemDataRole.UserRole, col)

            if has_known_core:
                checked = is_default_core_signal(col)
            else:
                checked = idx < 4
            item.setCheckState(Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked)
            self.list_signals.addItem(item)

        self._updating_list = False
        self._filter_signal_list(self.ed_search.text())
        self._update_selection_summary_and_combos()
        self.log(f"  - CSV 항목 로드 완료: 시간='{self.time_col}', 차량 데이터 {len(self.csv_columns)}개")

    def _filter_signal_list(self, query: str):
        q = query.strip().lower()
        for i in range(self.list_signals.count()):
            item = self.list_signals.item(i)
            raw = str(item.data(Qt.ItemDataRole.UserRole) or "").lower()
            txt = item.text().lower()
            visible = (not q) or (q in raw) or (q in txt)
            item.setHidden(not visible)

    def _select_core_signals(self):
        if self.list_signals.count() == 0 or not self.csv_columns:
            QMessageBox.information(
                self,
                "CSV 파일 필요",
                "먼저 2단계에서 CSV를 생성하거나 3단계에서 CSV 파일을 열어 주세요.",
            )
            return

        label_map = {col: self._format_list_label(col) for col in self.csv_columns}
        current_selected = self._get_selected_signals()
        dlg = CorePresetDialog(
            presets_dir=self.core_presets_dir,
            csv_columns=self.csv_columns,
            label_map=label_map,
            initial_selected=current_selected,
            parent=self,
        )
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        chosen_list = list(dlg.get_selected_signals())
        chosen = set(chosen_list)
        self.active_core_preset_signals = chosen_list
        self._updating_list = True
        for i in range(self.list_signals.count()):
            item = self.list_signals.item(i)
            raw = str(item.data(Qt.ItemDataRole.UserRole))
            item.setCheckState(Qt.CheckState.Checked if raw in chosen else Qt.CheckState.Unchecked)
        self._updating_list = False
        self._update_selection_summary_and_combos()

        preset_tag = f" ({dlg.selected_preset_name})" if dlg.selected_preset_name else ""
        self.log(f"[핵심 항목 적용{preset_tag}] {len(chosen)}개 채널 선택됨")
        self.set_status(f"핵심 항목{preset_tag} {len(chosen)}개 채널이 선택되었습니다.", 0)

        if dlg.run_after_apply:
            self._run_step2_excel_and_chart()
        else:
            self.show_toast(f"핵심 항목 {len(chosen)}개 채널 적용 완료", 2500)

    def _set_visible_checked(self, checked: bool):
        self.active_core_preset_signals = None
        self._updating_list = True
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        for i in range(self.list_signals.count()):
            item = self.list_signals.item(i)
            if not item.isHidden():
                item.setCheckState(state)
        self._updating_list = False
        self._update_selection_summary_and_combos()

    def _set_all_checked(self, checked: bool):
        self.active_core_preset_signals = None
        self._updating_list = True
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        for i in range(self.list_signals.count()):
            self.list_signals.item(i).setCheckState(state)
        self._updating_list = False
        self._update_selection_summary_and_combos()

    def _on_signal_item_changed(self, _item: QListWidgetItem):
        if not self._updating_list:
            self.active_core_preset_signals = None
            self._update_selection_summary_and_combos()

    def _get_selected_signals(self) -> list[str]:
        selected = []
        for i in range(self.list_signals.count()):
            item = self.list_signals.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                selected.append(str(item.data(Qt.ItemDataRole.UserRole)))
        return selected

    def _update_selection_summary_and_combos(self):
        selected = self._get_selected_signals()
        self.lbl_sel_count.setText(f"선택: {len(selected)} / {self.list_signals.count()}개")

        prev1 = self.cb_dual_1.currentData()
        prev2 = self.cb_dual_2.currentData()

        self.cb_dual_1.blockSignals(True)
        self.cb_dual_2.blockSignals(True)
        self.cb_dual_1.clear()
        self.cb_dual_2.clear()

        for raw in selected:
            disp = self._get_korean_display_name(raw)
            self.cb_dual_1.addItem(disp, raw)
            self.cb_dual_2.addItem(disp, raw)

        # 기본 2중 축 조합 선택 (이전 선택 유지 -> 엔진RPM & 연료소모율 -> 처음 2개)
        if prev1 in selected:
            self.cb_dual_1.setCurrentIndex(selected.index(prev1))
        elif "EngSpeed" in selected:
            self.cb_dual_1.setCurrentIndex(selected.index("EngSpeed"))
        elif len(selected) >= 1:
            self.cb_dual_1.setCurrentIndex(0)

        if prev2 in selected and prev2 != self.cb_dual_1.currentData():
            self.cb_dual_2.setCurrentIndex(selected.index(prev2))
        elif "EngFuelRate" in selected and self.cb_dual_1.currentData() != "EngFuelRate":
            self.cb_dual_2.setCurrentIndex(selected.index("EngFuelRate"))
        elif len(selected) >= 2:
            alt_idx = 1 if self.cb_dual_1.currentIndex() == 0 else 0
            self.cb_dual_2.setCurrentIndex(alt_idx)

        self.cb_dual_1.blockSignals(False)
        self.cb_dual_2.blockSignals(False)
        self._sync_dual_pairs_with_selection(selected)

    def _get_dual_pairs(self) -> list[tuple[str, str]]:
        pairs: list[tuple[str, str]] = []
        for i in range(self.list_dual_pairs.count()):
            data = self.list_dual_pairs.item(i).data(Qt.ItemDataRole.UserRole)
            if isinstance(data, tuple) and len(data) == 2:
                pairs.append((str(data[0]), str(data[1])))
        return pairs

    def _refresh_dual_pairs_display(self):
        for i in range(self.list_dual_pairs.count()):
            it = self.list_dual_pairs.item(i)
            data = it.data(Qt.ItemDataRole.UserRole)
            if isinstance(data, tuple) and len(data) == 2:
                d1 = self._get_korean_display_name(str(data[0]))
                d2 = self._get_korean_display_name(str(data[1]))
                it.setText(f"{i + 1}. {d1}  vs  {d2}")

    def _sync_dual_pairs_with_selection(self, selected: list[str]):
        sel_set = set(selected)
        for i in range(self.list_dual_pairs.count() - 1, -1, -1):
            data = self.list_dual_pairs.item(i).data(Qt.ItemDataRole.UserRole)
            if not (isinstance(data, tuple) and len(data) == 2 and data[0] in sel_set and data[1] in sel_set):
                self.list_dual_pairs.takeItem(i)
        self._refresh_dual_pairs_display()

    def _ensure_signals_checked(self, raw_cols: list[str]):
        wanted = set(raw_cols)
        changed = False
        self._updating_list = True
        try:
            for i in range(self.list_signals.count()):
                it = self.list_signals.item(i)
                if it.data(Qt.ItemDataRole.UserRole) in wanted and it.checkState() != Qt.CheckState.Checked:
                    it.setCheckState(Qt.CheckState.Checked)
                    changed = True
        finally:
            self._updating_list = False
        if changed:
            self._update_selection_summary_and_combos()

    def _add_dual_pair(self, raw1: str | None = None, raw2: str | None = None) -> bool:
        if raw1 is None:
            raw1 = self.cb_dual_1.currentData()
        if raw2 is None:
            raw2 = self.cb_dual_2.currentData()
        if not raw1 or not raw2:
            QMessageBox.information(self, "선택 확인", "비교할 차량 데이터를 2개 이상 먼저 선택해 주세요.")
            return False
        raw1, raw2 = str(raw1), str(raw2)
        if raw1 == raw2:
            QMessageBox.warning(self, "동일 항목 확인", "좌축과 우축에 서로 다른 항목을 선택해 주세요.")
            return False

        existing = self._get_dual_pairs()
        if (raw1, raw2) in existing or (raw2, raw1) in existing:
            self.set_status("이미 비교 목록에 추가된 조합입니다.")
            return False

        it = QListWidgetItem()
        it.setData(Qt.ItemDataRole.UserRole, (raw1, raw2))
        self.list_dual_pairs.addItem(it)
        self._refresh_dual_pairs_display()
        self.list_dual_pairs.setCurrentItem(it)
        d1 = self._get_korean_display_name(raw1)
        d2 = self._get_korean_display_name(raw2)
        self.set_status(f"비교 차트 추가: {d1} vs {d2} (총 {self.list_dual_pairs.count()}개)")
        return True

    def _quick_add_dual_pair(self, kind1: str, kind2: str):
        all_cols = [str(self.list_signals.item(i).data(Qt.ItemDataRole.UserRole)) for i in range(self.list_signals.count())]
        if not all_cols:
            QMessageBox.information(self, "CSV 확인", "먼저 CSV 파일을 불러와 주세요.")
            return
        selected = self._get_selected_signals()
        c1 = find_signal_col(selected, kind1) or find_signal_col(all_cols, kind1)
        c2 = find_signal_col(selected, kind2) or find_signal_col(all_cols, kind2)
        kind_names = {"fuel": "연료소모율", "speed": "차량속도", "rpm": "엔진RPM"}
        if not c1 or not c2 or c1 == c2:
            QMessageBox.information(
                self,
                "항목 없음",
                f"현재 CSV에서 '{kind_names.get(kind1, kind1)}' 또는 '{kind_names.get(kind2, kind2)}' 항목을 찾지 못했습니다.\n"
                "좌측 목록에서 직접 선택 후 [+ 추가]를 눌러 주세요.",
            )
            return
        self._ensure_signals_checked([c1, c2])
        self._add_dual_pair(c1, c2)

    def _remove_dual_pair_item(self, item: QListWidgetItem):
        row = self.list_dual_pairs.row(item)
        if row >= 0:
            self.list_dual_pairs.takeItem(row)
            self._refresh_dual_pairs_display()

    def _remove_selected_dual_pair(self):
        rows = sorted({self.list_dual_pairs.row(it) for it in self.list_dual_pairs.selectedItems()}, reverse=True)
        for r in rows:
            self.list_dual_pairs.takeItem(r)
        self._refresh_dual_pairs_display()

    def _clear_dual_pairs(self):
        self.list_dual_pairs.clear()
        self.set_status("비교 차트 목록을 비웠습니다.")

    # ---------- VSB 파일 병합 ----------
    def _merge_vsb_files(self):
        if self._worker and self._worker.isRunning():
            return
        start_dir = self._vsb_start_dir()
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "병합할 VSB 파일 선택 (2개 이상)",
            start_dir,
            "Vehicle Spy VSB 파일 (*.vsb);;모든 파일 (*.*)",
        )
        if not files:
            return
        ordered = sorted(files, key=_natural_sort_key)
        dlg_start_dir = os.path.dirname(ordered[0]) if ordered else start_dir
        dlg = VSBMergeDialog(ordered, dlg_start_dir, self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        vsb_paths, out_vsb = dlg.get_result()
        self._last_merge_cloud_sync = (
            self._find_cloud_sync_for_path(out_vsb)
            or (self._find_cloud_sync_for_path(vsb_paths[0]) if vsb_paths else None)
        )

        self.tabs.setCurrentIndex(2)  # 실행 로그 탭 표시
        self.set_busy(True)
        self._worker = VSBMergeWorker(vsb_paths, out_vsb)
        self._worker.progress.connect(self.set_status)
        self._worker.log_msg.connect(self.log)
        self._worker.finished_ok.connect(self._on_merge_vsb_done)
        self._worker.failed.connect(self._on_worker_error)
        self._worker.start()

    def _on_merge_vsb_done(self, out_vsb: str, _total_msgs: int, file_count: int, out_mb: float):
        self.set_busy(False)
        self._set_vsb(out_vsb)
        self.show_toast(f"VSB {file_count}개 파일 병합 완료 ({out_mb:.1f} MB)", 3500)
        if out_vsb:
            sync_info = self._find_cloud_sync_for_path(out_vsb) or self._last_merge_cloud_sync
            if sync_info:
                # 병합 파일이 저장된 폴더도 클라우드 동기화 대상에 연결하여 이후 1~3단계까지 동일 드라이브 폴더로 유지
                if not self._find_cloud_sync_for_path(out_vsb):
                    self._register_cloud_sync(
                        os.path.dirname(os.path.abspath(out_vsb)),
                        sync_info["drive_folder_id"],
                        sync_info["drive_display_path"],
                    )
                self._upload_outputs_to_cloud_if_needed([out_vsb], "병합 VSB", fallback_sync=sync_info)

    # ---------- 클라우드 탐색기 실행 ----------
    @staticmethod
    def _cloud_exe_config_path() -> str:
        base = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
        cfg_dir = os.path.join(base, "VehicleDB_Analyzer")
        os.makedirs(cfg_dir, exist_ok=True)
        return os.path.join(cfg_dir, "cloud_explorer_path.txt")

    def _load_saved_cloud_exe_path(self) -> str:
        try:
            cfg = self._cloud_exe_config_path()
            if os.path.isfile(cfg):
                with open(cfg, "r", encoding="utf-8") as fh:
                    p = fh.read().strip()
                if p and os.path.isfile(p):
                    return os.path.abspath(p)
        except Exception:
            pass
        return ""

    def _save_cloud_exe_path(self, exe_path: str) -> None:
        try:
            cfg = self._cloud_exe_config_path()
            with open(cfg, "w", encoding="utf-8") as fh:
                fh.write(os.path.abspath(exe_path))
        except Exception:
            pass

    def _find_cloud_explorer_exe(self) -> str:
        """현재 폴더·상위 폴더·하위 폴더(VehicleDB_Analyzer 등)·PATH·저장 경로에서 CloudExplorer.exe를 탐색합니다."""
        candidates: list[str] = []

        # 1) 환경변수 / PATH / 사용자 지정 저장 경로 우선 확인
        env_p = (os.environ.get("CLOUD_EXPLORER_EXE") or "").strip()
        if env_p:
            candidates.append(env_p)
        which_p = shutil.which("CloudExplorer.exe")
        if which_p:
            candidates.append(which_p)

        bases: list[str] = []
        if getattr(sys, "frozen", False):
            bases.append(os.path.dirname(os.path.abspath(sys.executable)))
        bases.append(os.path.abspath(self.script_dir))
        try:
            bases.append(os.path.abspath(os.getcwd()))
        except OSError:
            pass

        rel_patterns = (
            os.path.join("Cloud_Explorer", "dist", "CloudExplorer", "CloudExplorer.exe"),
            os.path.join("CloudExplorer", "CloudExplorer.exe"),
            os.path.join("Cloud_Explorer", "CloudExplorer.exe"),
            os.path.join("VehicleDB_Analyzer", "Cloud_Explorer", "dist", "CloudExplorer", "CloudExplorer.exe"),
            os.path.join("VehicleDB_Analyzer", "CloudExplorer", "CloudExplorer.exe"),
            "CloudExplorer.exe",
        )

        visited_dirs: set[str] = set()
        for base in bases:
            cur = os.path.abspath(base)
            for _ in range(4):
                norm_cur = os.path.normcase(cur)
                if norm_cur not in visited_dirs:
                    visited_dirs.add(norm_cur)
                    for rel in rel_patterns:
                        candidates.append(os.path.join(cur, rel))
                parent = os.path.dirname(cur)
                if not parent or parent == cur:
                    break
                cur = parent

        # 2) 실행 폴더 직계 하위 폴더(폴더명이 바뀐 경우에도) 1단계 자동 스캔
        for base in bases:
            try:
                for entry in os.listdir(base):
                    sub = os.path.join(base, entry)
                    if not os.path.isdir(sub):
                        continue
                    candidates.append(
                        os.path.join(sub, "Cloud_Explorer", "dist", "CloudExplorer", "CloudExplorer.exe")
                    )
                    candidates.append(os.path.join(sub, "CloudExplorer", "CloudExplorer.exe"))
                    candidates.append(os.path.join(sub, "CloudExplorer.exe"))
            except OSError:
                pass

        # 3) 사용자 저장 경로 및 기본 폴백 경로
        saved_p = self._load_saved_cloud_exe_path()
        if saved_p:
            candidates.append(saved_p)
        candidates.append(
            r"G:\Cowork\Database\VehicleDB_Analyzer\Cloud_Explorer\dist\CloudExplorer\CloudExplorer.exe"
        )

        seen: set[str] = set()
        for path in candidates:
            if not path:
                continue
            ap = os.path.abspath(path)
            key = os.path.normcase(ap)
            if key in seen:
                continue
            seen.add(key)
            if os.path.isfile(ap):
                return ap
        return ""

    def _launch_cloud_explorer(self):
        exe_path = self._find_cloud_explorer_exe()
        if not exe_path:
            ans = QMessageBox.question(
                self,
                "CloudExplorer.exe 찾기",
                "CloudExplorer.exe 파일을 자동으로 찾지 못했습니다.\n"
                "CloudExplorer.exe 파일 위치를 직접 지정하시겠습니까?\n"
                "(한 번 지정하면 다음부터 자동으로 실행됩니다)",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes,
            )
            if ans != QMessageBox.StandardButton.Yes:
                return
            picked, _ = QFileDialog.getOpenFileName(
                self,
                "CloudExplorer.exe 선택",
                self.script_dir,
                "실행 파일 (CloudExplorer.exe);;모든 실행 파일 (*.exe)",
            )
            if not picked or not os.path.isfile(picked):
                return
            exe_path = os.path.abspath(picked)
            self._save_cloud_exe_path(exe_path)
        try:
            import subprocess
            exe_dir = os.path.dirname(exe_path)
            subprocess.Popen([exe_path, "--select-output", self._cloud_select_file], cwd=exe_dir)
            self.set_status(f"클라우드 탐색기 실행: {exe_path}")
            self.show_toast("클라우드 탐색기에서 폴더/파일을 선택한 뒤 [✔ 선택] 버튼을 누르세요.", 3500)
        except Exception as e:
            QMessageBox.critical(
                self,
                "클라우드 실행 오류",
                f"CloudExplorer.exe 실행 중 오류가 발생했습니다:\n{e}",
            )

    def _read_cloud_selection_ts(self) -> float:
        try:
            if os.path.isfile(self._cloud_select_file):
                with open(self._cloud_select_file, "r", encoding="utf-8") as fh:
                    data = json.load(fh)
                return float(data.get("timestamp", 0.0) or 0.0)
        except Exception:
            pass
        return 0.0

    def _poll_cloud_selection(self):
        if not os.path.isfile(self._cloud_select_file):
            return
        try:
            with open(self._cloud_select_file, "r", encoding="utf-8") as fh:
                payload = json.load(fh)
        except Exception:
            return
        ts = float(payload.get("timestamp", 0.0) or 0.0)
        if ts <= self._cloud_last_ts:
            return
        self._cloud_last_ts = ts
        self._apply_cloud_selection(payload)

    def _register_cloud_sync(self, local_root: str, drive_folder_id: str, drive_display_path: str):
        if not local_root or not drive_folder_id:
            return
        norm_root = os.path.normcase(os.path.abspath(local_root))
        self._cloud_sync_map[norm_root] = {
            "local_root": os.path.abspath(local_root),
            "drive_folder_id": drive_folder_id,
            "drive_display_path": drive_display_path or drive_folder_id,
        }

    def _find_cloud_sync_for_path(self, file_path: str) -> dict | None:
        if not file_path or not self._cloud_sync_map:
            return None
        norm_target = os.path.normcase(os.path.abspath(file_path))
        best_match: dict | None = None
        best_len = -1
        for norm_root, info in self._cloud_sync_map.items():
            if norm_target == norm_root or norm_target.startswith(norm_root + os.sep):
                if len(norm_root) > best_len:
                    best_len = len(norm_root)
                    best_match = info
        return best_match

    def _apply_cloud_selection(self, payload: dict):
        local_path = str(payload.get("local_path") or "").strip()
        raw_local_paths = [
            os.path.abspath(str(p))
            for p in (payload.get("local_paths") or [])
            if p and os.path.isfile(str(p))
        ]
        local_root = str(payload.get("local_root") or local_path).strip()
        is_folder = bool(payload.get("is_folder"))
        drive_folder_id = str(payload.get("drive_folder_id") or "").strip()
        drive_display_path = str(payload.get("drive_display_path") or "").strip()

        if not local_path or not os.path.exists(local_path):
            return

        self._register_cloud_sync(local_root, drive_folder_id, drive_display_path)

        applied_desc = ""
        if is_folder and os.path.isdir(local_path):
            vsb_files = _find_vsb_files_in_dir(local_path)
            blf_files = _find_blf_files_in_dir(local_path)
            if vsb_files:
                self._set_vsb_dir(local_path)
                applied_desc = f"VSB 폴더 ({len(vsb_files)}개)"
                if blf_files:
                    self._set_blf_dir(local_path)
                    applied_desc += f" + BLF 폴더 ({len(blf_files)}개)"
            elif blf_files:
                self._set_blf_dir(local_path)
                applied_desc = f"BLF 폴더 ({len(blf_files)}개)"
            else:
                self._set_vsb_dir(local_path)
                applied_desc = "폴더"
        elif len(raw_local_paths) > 1:
            c_vsb = [p for p in raw_local_paths if p.lower().endswith(".vsb")]
            c_blf = [p for p in raw_local_paths if p.lower().endswith(".blf")]
            c_csv = [p for p in raw_local_paths if p.lower().endswith(".csv")]
            parts_desc: list[str] = []
            if c_vsb:
                self._set_vsb_files(c_vsb)
                parts_desc.append(f"VSB {len(c_vsb)}개")
            if c_blf:
                self._set_blf_files(c_blf)
                parts_desc.append(f"BLF {len(c_blf)}개")
            if c_csv:
                self._set_csv_files(c_csv, load_cols=True)
                parts_desc.append(f"CSV {len(c_csv)}개")
            if not parts_desc:
                self._set_vsb_files(raw_local_paths)
                parts_desc.append(f"파일 {len(raw_local_paths)}개")
            applied_desc = " + ".join(parts_desc)
        elif os.path.isfile(local_path):
            ext = os.path.splitext(local_path)[1].lower()
            if ext == ".vsb":
                self._set_vsb(local_path)
                applied_desc = "VSB 파일"
            elif ext == ".blf":
                self._set_blf(local_path)
                applied_desc = "BLF 파일"
            elif ext == ".csv":
                self._set_csv(local_path, load_cols=True)
                applied_desc = "CSV 파일"
            else:
                self._set_vsb(local_path)
                applied_desc = "파일"

        self.log(
            f"[클라우드 선택] {applied_desc} 입력 완료: {drive_display_path or os.path.basename(local_path)}\n"
            f"  → 로컬 작업 경로: {local_path}\n"
            f"  → 변환 실행 시 출력 파일이 동일 구글 드라이브 폴더에 자동 저장됩니다."
        )
        self.set_status(f"☁️ 클라우드 선택 완료: {drive_display_path or os.path.basename(local_path)}")
        self.show_toast(
            f"☁️ 클라우드 {applied_desc} 입력 완료 (실행 시 동일 구글 드라이브 폴더에 자동 저장)",
            4000,
        )
        if self.isMinimized():
            self.showNormal()
        self.raise_()
        self.activateWindow()

    def _upload_outputs_to_cloud_if_needed(
        self,
        output_files: list[str],
        step_label: str,
        fallback_sync: dict | None = None,
    ):
        valid_files = [p for p in (output_files or []) if p and os.path.isfile(p)]
        if not valid_files:
            return
        sync_info = self._find_cloud_sync_for_path(valid_files[0]) or fallback_sync
        if not sync_info:
            return
        exe_path = self._find_cloud_explorer_exe()
        if not exe_path:
            self.log("[클라우드 자동 저장 오류] CloudExplorer.exe를 찾을 수 없어 업로드를 건너뜁니다.")
            return

        self._cloud_upload_queue.append((valid_files, step_label, sync_info))
        if self._cloud_upload_worker is None or not self._cloud_upload_worker.isRunning():
            self._start_next_cloud_upload()

    def _start_next_cloud_upload(self):
        if not self._cloud_upload_queue:
            return
        exe_path = self._find_cloud_explorer_exe()
        if not exe_path:
            self._cloud_upload_queue.clear()
            return
        files, step_label, sync_info = self._cloud_upload_queue.pop(0)
        if not sync_info:
            self._start_next_cloud_upload()
            return

        self._cloud_upload_worker = CloudUploadWorker(
            exe_path=exe_path,
            drive_folder_id=sync_info["drive_folder_id"],
            local_root=sync_info["local_root"],
            files=files,
            drive_display_path=sync_info["drive_display_path"],
            step_label=step_label,
        )
        self._cloud_upload_worker.progress.connect(self.set_status)
        self._cloud_upload_worker.log_msg.connect(self.log)
        self._cloud_upload_worker.finished_ok.connect(self._on_cloud_upload_done)
        self._cloud_upload_worker.failed.connect(self._on_cloud_upload_failed)
        self._cloud_upload_worker.start()

    def _on_cloud_upload_done(self, uploaded_count: int, drive_display_path: str, step_label: str):
        self.show_toast(
            f"☁️ 구글 드라이브 동일 폴더에 {step_label} {uploaded_count}개 자동 저장 완료!",
            4000,
        )
        self._start_next_cloud_upload()

    def _on_cloud_upload_failed(self, err_msg: str):
        self.log(f"[클라우드 자동 저장 실패] {err_msg}")
        QMessageBox.warning(
            self,
            "클라우드 자동 저장 실패",
            f"로컬 변환은 완료되었으나 구글 드라이브 업로드 중 오류가 발생했습니다:\n\n{err_msg}",
        )
        self._start_next_cloud_upload()

    # ---------- 동일 출력 파일 존재 시 한글 확인 팝업 ----------
    def _confirm_existing_outputs(
        self,
        input_files: list[str],
        out_ext: str,
        kind_label: str,
    ) -> list[str] | None:
        """변환 대상 중 저장 폴더에 동일한 출력 파일이 이미 있으면 건너뛰기/덮어쓰기/취소를 묻는다."""
        existing: list[tuple[str, str]] = []
        new_only: list[str] = []
        for in_path in input_files:
            out_path = os.path.splitext(in_path)[0] + out_ext
            if os.path.isfile(out_path):
                existing.append((in_path, out_path))
            else:
                new_only.append(in_path)

        if not existing:
            return input_files

        preview_lines = [f"• {os.path.basename(out_p)}" for _, out_p in existing[:8]]
        if len(existing) > 8:
            preview_lines.append(f"... 외 {len(existing) - 8}개")
        preview_txt = "\n".join(preview_lines)

        msg = QMessageBox(self)
        msg.setIcon(QMessageBox.Icon.Question)
        msg.setWindowTitle("동일한 파일이 이미 존재합니다")
        msg.setText(
            f"저장 폴더에 동일한 이름의 {kind_label} 파일이 이미 {len(existing)}개 존재합니다.\n"
            "기존 파일을 덮어쓰지 않고 건너뛸까요(건너뛰기)?"
        )
        msg.setInformativeText(
            f"[이미 존재하는 파일]\n{preview_txt}\n\n"
            "• [건너뛰기]: 기존 파일은 유지하고 없는 파일만 변환합니다.\n"
            "• [덮어쓰기]: 기존 파일을 새 변환 결과로 덮어씁니다.\n"
            "• [취소]: 변환 작업을 중단합니다."
        )
        btn_skip = msg.addButton("건너뛰기", QMessageBox.ButtonRole.AcceptRole)
        btn_overwrite = msg.addButton("덮어쓰기", QMessageBox.ButtonRole.DestructiveRole)
        btn_cancel = msg.addButton("취소", QMessageBox.ButtonRole.RejectRole)
        msg.setDefaultButton(btn_skip)
        msg.exec()

        clicked = msg.clickedButton()
        if clicked == btn_cancel or clicked is None:
            self.set_status("사용자가 변환을 취소했습니다.", 0)
            return None
        if clicked == btn_overwrite:
            self.log(f"[중복 파일 처리] 기존 {kind_label} {len(existing)}개 덮어쓰기 선택")
            return input_files
        # 건너뛰기 선택
        if not new_only:
            self.log(f"[중복 파일 처리] 대상 {len(existing)}개 모두 이미 존재하여 변환을 건너뛰었습니다.")
            QMessageBox.information(
                self,
                "변환 건너뛰기 완료",
                f"선택한 모든 {kind_label} 파일({len(existing)}개)이 저장 폴더에 이미 존재하여 변환을 건너뛰었습니다.",
            )
            return None
        self.log(f"[중복 파일 처리] 기존 {kind_label} {len(existing)}개 건너뛰기 → 신규 {len(new_only)}개만 변환")
        return new_only

    # ---------- ① VSB -> BLF 실행 ----------
    def _run_step0_blf(self):
        if self._worker and self._worker.isRunning():
            return
        vsb_paths = self._parse_multi_paths(self.ed_vsb.text())
        if not vsb_paths:
            QMessageBox.warning(self, "경로 확인", "변환할 .vsb 파일 또는 .vsb 폴더를 먼저 선택해 주세요.")
            return

        from_folder = False
        if len(vsb_paths) == 1 and os.path.isdir(vsb_paths[0]):
            vsb_files = _find_vsb_files_in_dir(vsb_paths[0])
            if not vsb_files:
                QMessageBox.warning(self, "VSB 없음", f"선택한 폴더에 .vsb 파일이 없습니다:\n{vsb_paths[0]}")
                return
            from_folder = True
        else:
            vsb_files = [os.path.abspath(p) for p in vsb_paths if os.path.isfile(p)]
            if not vsb_files:
                QMessageBox.warning(self, "경로 확인", "선택한 .vsb 파일 또는 폴더를 찾을 수 없습니다.")
                return

        vsb_files = self._confirm_existing_outputs(vsb_files, ".blf", "BLF")
        if not vsb_files:
            return

        self._step0_from_folder = from_folder
        if from_folder or len(vsb_files) > 1:
            self._step0_is_batch = True
            worker = VSBToBLFWorker(vsb_files, from_folder=True)
        else:
            self._step0_is_batch = False
            worker = VSBToBLFWorker(vsb_files[0], from_folder=False)

        self.tabs.setCurrentIndex(2)  # 실행 로그 탭 표시
        self.set_busy(True)
        self._worker = worker
        self._worker.progress.connect(self.set_status)
        self._worker.log_msg.connect(self.log)
        self._worker.finished_ok.connect(self._on_step0_done)
        self._worker.failed.connect(self._on_worker_error)
        self._worker.start()

    def _on_step0_done(self, out_blfs: list, _written: int, _skipped: int, _out_mb: float, failed_items: list):
        self.set_busy(False)
        is_batch = getattr(self, "_step0_is_batch", False) or len(out_blfs) > 1 or bool(failed_items)
        if out_blfs:
            if getattr(self, "_step0_from_folder", False):
                self._set_blf_dir(os.path.dirname(out_blfs[0]))
            elif len(out_blfs) > 1:
                self._set_blf_files(out_blfs)
            else:
                self._set_blf(out_blfs[0])
        if is_batch:
            if failed_items:
                fail_preview = "\n".join(f"- {os.path.basename(p)}: {msg}" for p, msg in failed_items[:10])
                if len(failed_items) > 10:
                    fail_preview += f"\n... 외 {len(failed_items) - 10}개"
                QMessageBox.warning(
                    self,
                    "일부 파일 변환 실패",
                    f"총 {len(out_blfs) + len(failed_items)}개 중 {len(out_blfs)}개 변환 완료, "
                    f"{len(failed_items)}개 실패했습니다.\n\n[실패 목록]\n{fail_preview}",
                )
            else:
                self.show_toast(f"VSB {len(out_blfs)}개 파일 → BLF 일괄 변환 완료", 3500)
        else:
            self.show_toast("BLF 파일로 변환 완료", 3000)
        if out_blfs:
            self._upload_outputs_to_cloud_if_needed(out_blfs, "BLF")

    # ---------- ② BLF -> CSV 실행 ----------
    def _run_step1_csv(self):
        if self._worker and self._worker.isRunning():
            return
        blf_paths = self._parse_multi_paths(self.ed_blf.text())
        dbc_dir = self.ed_dbc.text().strip()

        if not blf_paths:
            QMessageBox.warning(self, "경로 확인", "변환할 .blf 파일 또는 .blf 폴더를 먼저 선택해 주세요.")
            return
        if not dbc_dir or not os.path.isdir(dbc_dir):
            first_blf = blf_paths[0]
            base_dir = first_blf if os.path.isdir(first_blf) else os.path.dirname(first_blf)
            if base_dir and os.path.isdir(base_dir):
                self._auto_detect_dbc_for_dir(base_dir)
                dbc_dir = self.ed_dbc.text().strip()
        if not dbc_dir or not os.path.isdir(dbc_dir):
            QMessageBox.warning(self, "폴더 확인", ".dbc 파일이 들어있는 폴더를 선택해 주세요.")
            return

        dbc_paths = sorted(glob.glob(os.path.join(dbc_dir, "*.dbc")))
        if not dbc_paths:
            QMessageBox.warning(self, "DBC 없음", f"선택한 폴더에 .dbc 파일이 없습니다:\n{dbc_dir}")
            return

        if self.rb_100ms.isChecked():
            r_mode = "0.1"
        elif self.rb_500ms.isChecked():
            r_mode = "0.5"
        elif self.rb_1s.isChecked():
            r_mode = "1.0"
        else:
            r_mode = "raw"

        from_folder = False
        if len(blf_paths) == 1 and os.path.isdir(blf_paths[0]):
            blf_files = _find_blf_files_in_dir(blf_paths[0])
            if not blf_files:
                QMessageBox.warning(self, "BLF 없음", f"선택한 폴더에 .blf 파일이 없습니다:\n{blf_paths[0]}")
                return
            from_folder = True
        else:
            blf_files = [os.path.abspath(p) for p in blf_paths if os.path.isfile(p)]
            if not blf_files:
                QMessageBox.warning(self, "경로 확인", "선택한 .blf 파일 또는 폴더를 찾을 수 없습니다.")
                return

        blf_files = self._confirm_existing_outputs(blf_files, ".csv", "CSV")
        if not blf_files:
            return

        self._step1_from_folder = from_folder
        if from_folder or len(blf_files) > 1:
            self._step1_is_batch = True
            worker = BLFToCSVWorker(blf_files, dbc_paths, r_mode, from_folder=True)
        else:
            self._step1_is_batch = False
            worker = BLFToCSVWorker(blf_files[0], dbc_paths, r_mode, from_folder=False)

        self.tabs.setCurrentIndex(2)  # 실행 로그 탭 표시
        self.set_busy(True)
        self._worker = worker
        self._worker.progress.connect(self.set_status)
        self._worker.log_msg.connect(self.log)
        self._worker.finished_ok.connect(self._on_step1_done)
        self._worker.failed.connect(self._on_worker_error)
        self._worker.start()

    def _on_step1_done(self, out_csvs: list, _rows: int, _cols: int, _out_mb: float, _err_cnt: int, failed_items: list):
        self.set_busy(False)
        is_batch = getattr(self, "_step1_is_batch", False) or len(out_csvs) > 1 or bool(failed_items)
        if out_csvs:
            if getattr(self, "_step1_from_folder", False):
                self._set_csv_dir(os.path.dirname(out_csvs[0]), load_cols=True)
            elif len(out_csvs) > 1:
                self._set_csv_files(out_csvs, load_cols=True)
            else:
                self._set_csv(out_csvs[0], load_cols=True)
        if is_batch:
            if failed_items:
                fail_preview = "\n".join(f"- {os.path.basename(p)}: {msg}" for p, msg in failed_items[:10])
                if len(failed_items) > 10:
                    fail_preview += f"\n... 외 {len(failed_items) - 10}개"
                QMessageBox.warning(
                    self,
                    "일부 파일 변환 실패",
                    f"총 {len(out_csvs) + len(failed_items)}개 중 {len(out_csvs)}개 변환 완료, "
                    f"{len(failed_items)}개 실패했습니다.\n\n[실패 목록]\n{fail_preview}",
                )
            else:
                self.show_toast(f"BLF {len(out_csvs)}개 파일 → CSV 일괄 변환 완료", 3500)
        else:
            self.show_toast("CSV 파일로 변환 완료", 3000)
        if out_csvs:
            self._upload_outputs_to_cloud_if_needed(out_csvs, "CSV")

    # ---------- ② CSV -> 선택 항목 엑셀 생성 + 그래프 그리기 ----------
    def _run_step2_excel_and_chart(self):
        if self._worker and self._worker.isRunning():
            return
        csv_paths = self._parse_multi_paths(self.ed_csv.text())
        if not csv_paths:
            QMessageBox.warning(self, "CSV 확인", "먼저 ② BLF → CSV 변환을 실행하거나 기존 CSV 파일 또는 폴더를 선택해 주세요.")
            return

        if len(csv_paths) == 1 and os.path.isdir(csv_paths[0]):
            csv_files = _find_csv_files_in_dir(csv_paths[0])
            if not csv_files:
                QMessageBox.warning(self, "CSV 없음", f"선택한 폴더에 .csv 파일이 없습니다:\n{csv_paths[0]}")
                return
            from_folder = True
        else:
            csv_files = [os.path.abspath(p) for p in csv_paths if os.path.isfile(p)]
            if not csv_files:
                QMessageBox.warning(self, "CSV 확인", "선택한 .csv 파일 또는 폴더를 찾을 수 없습니다.")
                return
            from_folder = len(csv_files) > 1

        csv_files = self._confirm_existing_outputs(csv_files, ".xlsx", "엑셀(XLSX)")
        if not csv_files:
            return

        csv_input: str | list[str] = csv_files if (from_folder or len(csv_files) > 1) else csv_files[0]
        from_folder = from_folder or len(csv_files) > 1

        selected = self._get_selected_signals()
        if from_folder and self.active_core_preset_signals:
            # 핵심 항목 프리셋이 활성화된 상태에서 폴더 일괄 변환 시 프리셋 기준 전체 항목 전달
            selected = list(dict.fromkeys(list(self.active_core_preset_signals) + selected))
        if not selected:
            QMessageBox.warning(self, "항목 선택 확인", "엑셀과 그래프로 만들 차량 데이터를 1개 이상 선택해 주세요.")
            return

        agg_mode = "raw"
        for rb, mode in self._agg_radio_map:
            if rb.isChecked():
                agg_mode = mode
                break
        dual_pairs: list[tuple[str, str]] = []
        if self.chk_dual.isChecked() and len(selected) >= 2:
            listed = self._get_dual_pairs()
            if listed:
                dual_pairs = [p for p in listed if p[0] in selected and p[1] in selected and p[0] != p[1]]
            else:
                d1 = self.cb_dual_1.currentData()
                d2 = self.cb_dual_2.currentData()
                if d1 and d2 and d1 != d2:
                    dual_pairs = [(str(d1), str(d2))]

        self._ensure_dbc_units_loaded()
        display_name_map = {col: self._get_korean_display_name(col) for col in selected}

        self.set_busy(True)
        self._worker = CSVToExcelChartWorker(
            csv_path=csv_input,
            time_col=self.time_col,
            selected_cols=selected,
            agg_mode=agg_mode,
            dual_axis_pair=dual_pairs[0] if dual_pairs else None,
            include_summary=True,
            display_name_map=display_name_map,
            dbc_units=self.dbc_units,
            dual_axis_pairs=dual_pairs,
            from_folder=from_folder,
            dbc_hint=self.ed_dbc.text().strip(),
        )
        self._worker.progress.connect(self.set_status)
        self._worker.log_msg.connect(self.log)
        self._worker.finished_ok.connect(self._on_step2_done)
        self._worker.failed.connect(self._on_worker_error)
        self._worker.start()

    def _on_step2_done(self, result: dict):
        self.xlsx_path = result["xlsx_path"]
        sim_xlsx_path = result.get("sim_xlsx_path")
        self.set_busy(False)
        self._render_in_app_charts(result)
        self._populate_stats_table(result)
        self.tabs.setCurrentIndex(0)  # 그래프 미리보기 탭 자동 전환
        if result.get("batch_mode"):
            out_xlsxs = result.get("out_xlsxs") or [self.xlsx_path]
            failed_items = result.get("failed_items") or []
            upload_files = list(out_xlsxs)
            if sim_xlsx_path and os.path.isfile(sim_xlsx_path):
                upload_files.append(sim_xlsx_path)
            if failed_items:
                fail_preview = "\n".join(f"- {os.path.basename(p)}: {msg}" for p, msg in failed_items[:10])
                if len(failed_items) > 10:
                    fail_preview += f"\n... 외 {len(failed_items) - 10}개"
                QMessageBox.warning(
                    self,
                    "일부 파일 변환 실패",
                    f"총 {len(out_xlsxs) + len(failed_items)}개 중 {len(out_xlsxs)}개 엑셀 변환 완료, "
                    f"{len(failed_items)}개 실패했습니다.\n\n[실패 목록]\n{fail_preview}",
                )
            else:
                self.show_toast(
                    f"CSV {len(out_xlsxs)}개 파일 → 엑셀·전동화 시뮬레이션 일괄 변환 완료", 3500
                )
            self._upload_outputs_to_cloud_if_needed(upload_files, "엑셀(차트·통계·전동화시뮬레이션)")
        else:
            self.show_toast("엑셀 그래프 및 전동화 시뮬레이션 생성 완료", 3000)
            upload_files = [p for p in (self.xlsx_path, sim_xlsx_path) if p and os.path.isfile(p)]
            if upload_files:
                self._upload_outputs_to_cloud_if_needed(upload_files, "엑셀(차트·통계·전동화시뮬레이션)")

    def _on_worker_error(self, err_msg: str):
        self.set_busy(False)
        self.log(f"  [오류] {err_msg}")
        self.set_status(f"오류 발생: {err_msg}", 0)
        QMessageBox.critical(self, "오류 발생", err_msg)

    # ---------- 앱 내 그래프 & 통계 렌더링 ----------
    def _draw_empty_chart_placeholder(self):
        self.figure.clear()
        ax = self.figure.add_subplot(111)
        ax.set_axis_off()
        ax.text(
            0.5,
            0.5,
            "좌측에서 차량 데이터를 선택하고\n[③ 엑셀 생성 + 그래프 그리기]를 클릭하면\n이곳에 시계열 그래프가 표시됩니다.",
            ha="center",
            va="center",
            fontsize=11,
            color="#64748B",
        )
        self.canvas.setMinimumHeight(380)
        self.canvas.draw()

    def _render_in_app_charts(self, result: dict):
        summary: pd.DataFrame = result["summary_df"]
        time_label: str = result["time_label"]
        col_meta = result["col_meta"]
        dual_labels_list = result.get("dual_labels_list")
        if dual_labels_list is None:
            single_dual = result.get("dual_labels")
            dual_labels_list = [single_dual] if single_dual else []

        n_plots = len(col_meta) + len(dual_labels_list)
        # 개별 그래프 높이 80% 증대 (2.9 -> 5.22 in) + 다음 그래프와의 간격 2배 증대
        per_plot_h = 2.9 * 1.8
        gap_h = 0.65
        fig_height_in = max(per_plot_h, n_plots * per_plot_h + max(0, n_plots - 1) * gap_h)

        self.figure.clear()
        self.figure.set_size_inches(8.5, fig_height_in, forward=True)
        self.canvas.setMinimumHeight(int(fig_height_in * 96))

        x = summary[time_label].values
        axes = self.figure.subplots(n_plots, 1, squeeze=False)

        for idx, (_, disp, _, _, color_hex) in enumerate(col_meta):
            ax = axes[idx][0]
            y = summary[disp].values
            ax.plot(x, y, color=f"#{color_hex}", linewidth=1.4)
            ax.set_title(disp, fontsize=11, fontweight="bold", color="#0F172A", loc="left", pad=8)
            ax.set_ylabel(disp, fontsize=9.5)
            ax.set_xlabel(time_label, fontsize=9)
            ax.grid(True, linestyle="--", alpha=0.35)
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)

        for d_idx, (disp1, disp2, color1, color2) in enumerate(dual_labels_list):
            ax1 = axes[len(col_meta) + d_idx][0]
            ax2 = ax1.twinx()

            l1, = ax1.plot(x, summary[disp1].values, color=f"#{color1}", linewidth=1.4, label=disp1)
            l2, = ax2.plot(x, summary[disp2].values, color=f"#{color2}", linewidth=1.4, alpha=0.85, label=disp2)

            ax1.set_title(f"{disp1} vs {disp2} (2중 축)", fontsize=11, fontweight="bold", color="#0F172A", loc="left", pad=8)
            ax1.set_xlabel(time_label, fontsize=9.5, fontweight="bold", color="#1F2937")
            ax1.set_ylabel(disp1, fontsize=9.5, fontweight="bold", color=f"#{color1}")
            ax2.set_ylabel(disp2, fontsize=9.5, fontweight="bold", color=f"#{color2}")
            ax1.tick_params(axis="y", labelcolor=f"#{color1}")
            ax2.tick_params(axis="y", labelcolor=f"#{color2}")
            ax1.grid(True, linestyle="--", alpha=0.35)
            ax1.spines["top"].set_visible(False)
            ax2.spines["top"].set_visible(False)
            ax1.legend([l1, l2], [disp1, disp2], loc="upper right", fontsize=8.5, frameon=True)

        self.figure.tight_layout(pad=2.0, h_pad=3.2)
        self.canvas.draw()

    def _populate_stats_table(self, result: dict):
        stats_rows = result["stats_rows"]
        idle_summary = result["idle_summary"]
        total_span_s = result["total_span_s"]
        self.last_fuel_metrics = result.get("fuel_metrics")

        if idle_summary:
            self.lbl_idle_banner.setText(
                f"총 측정 구간: {total_span_s:,.1f}초 ({total_span_s / 60:.1f}분)\n{idle_summary}"
            )
        else:
            self.lbl_idle_banner.setText(
                f"총 측정 구간: {total_span_s:,.1f}초 ({total_span_s / 60:.1f}분) | 선택 항목 {len(stats_rows)}개 요약 완료"
            )

        self.tbl_stats.setRowCount(len(stats_rows))
        for r, st in enumerate(stats_rows):
            vals = [
                st["name"],
                f"{st['min']:.2f}",
                f"{st['mean']:.2f}",
                f"{st['max']:.2f}",
                f"{st['std']:.2f}",
                st["unit"],
            ]
            for c, txt in enumerate(vals):
                item = QTableWidgetItem(txt)
                if c == 0:
                    item.setTextAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
                elif c == 5:
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                else:
                    item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                if c in (2, 3):
                    item.setForeground(QColor("#1D4ED8"))
                self.tbl_stats.setItem(r, c, item)
        self.tbl_stats.setMinimumHeight(min(320, max(150, 34 + len(stats_rows) * 29)))

        # 데이터 특성에 맞춰 기준 연료소모율 및 최적 절감 산정 기준 자동 설정
        m = self.last_fuel_metrics or {}
        if m.get("has_fuel") and m.get("total_dt", 0) > 0:
            avg_lh = float(m["fuel_l"]) / (float(m["total_dt"]) / 3600.0)
            self.lbl_est_fuel_rate.setText("기준 연료소모율(실측):")
            self.sp_est_fuel_rate.blockSignals(True)
            self.sp_est_fuel_rate.setValue(max(0.1, round(avg_lh, 2)))
            self.sp_est_fuel_rate.blockSignals(False)
            self.sp_est_fuel_rate.setEnabled(False)
        else:
            self.lbl_est_fuel_rate.setText("기준 연료소모율(추정):")
            self.sp_est_fuel_rate.setEnabled(True)

        # 현재 선택된 모드가 데이터와 맞지 않으면 가용한 최적 모드로 자동 전환
        cur_mode = self.cb_saving_mode.currentData()
        target_mode = cur_mode
        if cur_mode == "idle" and not m.get("has_idle"):
            if m.get("has_motor"):
                target_mode = "motor"
            else:
                target_mode = "pct"
        elif cur_mode == "motor" and not m.get("has_motor"):
            target_mode = "idle" if m.get("has_idle") else "pct"

        if target_mode != cur_mode:
            idx = self.cb_saving_mode.findData(target_mode)
            if idx >= 0:
                self.cb_saving_mode.setCurrentIndex(idx)
                return

        self._recalc_fuel_and_co2()

    # ---------- 연료비 절감 & CO2 감축량 계산 로직 ----------
    def _on_fuel_type_changed(self, _idx: int):
        data = self.cb_fuel_type.currentData()
        if not data:
            return
        ftype, default_price, default_co2 = data
        if ftype != "custom":
            self.sp_fuel_price.blockSignals(True)
            self.sp_co2_factor.blockSignals(True)
            self.sp_fuel_price.setValue(default_price)
            self.sp_co2_factor.setValue(default_co2)
            self.sp_fuel_price.blockSignals(False)
            self.sp_co2_factor.blockSignals(False)
        self._recalc_fuel_and_co2()

    def _on_saving_mode_changed(self, _idx: int):
        mode = self.cb_saving_mode.currentData()
        self.sp_saving_param.blockSignals(True)
        if mode == "idle":
            self.lbl_saving_param.setText("공회전 절감 비율:")
            self.sp_saving_param.setRange(0.0, 100.0)
            self.sp_saving_param.setDecimals(1)
            self.sp_saving_param.setSingleStep(5.0)
            self.sp_saving_param.setValue(100.0)
            self.sp_saving_param.setSuffix(" %")
        elif mode == "motor":
            self.lbl_saving_param.setText("전기구동 대체 비율:")
            self.sp_saving_param.setRange(0.0, 100.0)
            self.sp_saving_param.setDecimals(1)
            self.sp_saving_param.setSingleStep(5.0)
            self.sp_saving_param.setValue(100.0)
            self.sp_saving_param.setSuffix(" %")
        elif mode == "pct":
            self.lbl_saving_param.setText("목표 연료 절감률:")
            self.sp_saving_param.setRange(0.0, 100.0)
            self.sp_saving_param.setDecimals(1)
            self.sp_saving_param.setSingleStep(1.0)
            self.sp_saving_param.setValue(15.0)
            self.sp_saving_param.setSuffix(" %")
        else:
            self.lbl_saving_param.setText("기존 기준 연비:")
            self.sp_saving_param.setRange(0.5, 50.0)
            self.sp_saving_param.setDecimals(2)
            self.sp_saving_param.setSingleStep(0.5)
            self.sp_saving_param.setValue(4.0)
            self.sp_saving_param.setSuffix(" km/L")
        self.sp_saving_param.blockSignals(False)
        self._recalc_fuel_and_co2()

    def _compute_eco_numbers(self) -> dict | None:
        m = self.last_fuel_metrics
        if not m or m.get("total_dt", 0) <= 0:
            return None

        price = float(self.sp_fuel_price.value())
        co2_factor = float(self.sp_co2_factor.value())
        daily_hrs = float(self.sp_daily_hours.value())
        annual_days = int(self.sp_annual_days.value())
        mode = self.cb_saving_mode.currentData()
        param = float(self.sp_saving_param.value())
        est_rate_lh = float(self.sp_est_fuel_rate.value())

        total_dt = float(m["total_dt"])
        dist_km = float(m["dist_km"])
        is_measured_fuel = bool(m.get("has_fuel"))
        if is_measured_fuel:
            fuel_l = float(m["fuel_l"])
            idle_fuel = float(m["idle_fuel"])
            fuel_source_note = f"실측({m.get('fuel_col') or 'EngFuelRate'})"
        else:
            fuel_l = est_rate_lh * (total_dt / 3600.0)
            idle_fuel = est_rate_lh * (float(m.get("idle_sec", 0.0)) / 3600.0)
            fuel_source_note = f"추정 기준 {est_rate_lh:.2f} L/h"

        annual_mult = (daily_hrs * 3600.0 / total_dt) * annual_days

        avg_lh = fuel_l / (total_dt / 3600.0)
        fuel_cost = fuel_l * price
        co2_kg = fuel_l * co2_factor

        # 절감 연료량 산정
        if mode == "idle":
            if m.get("has_idle") or (m.get("idle_sec", 0.0) > 0):
                saved_fuel_l = idle_fuel * (param / 100.0)
                note = f"공회전 연료({idle_fuel:.2f} L)의 {param:.1f}% 절감"
            else:
                saved_fuel_l = 0.0
                note = "차량속도·엔진RPM 포함 시 공회전 자동 산정"
        elif mode == "motor":
            if m.get("has_motor"):
                motor_pct = float(m.get("motor_pct", 0.0))
                motor_sec = float(m.get("motor_sec", 0.0))
                saved_fuel_l = fuel_l * (motor_pct / 100.0) * (param / 100.0)
                note = f"모터 구동 {motor_pct:.1f}%({motor_sec:,.0f}초) × {param:.0f}% 대체"
            else:
                saved_fuel_l = 0.0
                note = "모터속도 시그널 포함 시 자동 산정"
        elif mode == "pct":
            saved_fuel_l = fuel_l * (param / 100.0)
            note = f"총 연료의 {param:.1f}% 절감 적용"
        else:
            if m.get("has_speed") and dist_km > 0 and param > 0:
                baseline_fuel = dist_km / param
                saved_fuel_l = max(0.0, baseline_fuel - fuel_l)
                cur_fe = dist_km / fuel_l if fuel_l > 0 else 0.0
                note = f"기준 {param:.2f} → 실측 {cur_fe:.2f} km/L 비교"
            else:
                saved_fuel_l = 0.0
                note = "차량속도(주행거리) 포함 시 연비 비교 가능"

        saving_rate_pct = (saved_fuel_l / fuel_l * 100.0) if fuel_l > 0 else 0.0
        saved_cost = saved_fuel_l * price
        saved_co2_kg = saved_fuel_l * co2_factor

        annual_fuel_l = fuel_l * annual_mult
        annual_cost = fuel_cost * annual_mult
        annual_co2_kg = co2_kg * annual_mult

        annual_saved_fuel_l = saved_fuel_l * annual_mult
        annual_saved_cost = saved_cost * annual_mult
        annual_saved_co2_kg = saved_co2_kg * annual_mult
        pine_trees = annual_saved_co2_kg / 6.6

        return {
            "price": price,
            "co2_factor": co2_factor,
            "daily_hrs": daily_hrs,
            "annual_days": annual_days,
            "mode": mode,
            "param": param,
            "total_dt": total_dt,
            "annual_mult": annual_mult,
            "avg_lh": avg_lh,
            "fuel_l": fuel_l,
            "fuel_cost": fuel_cost,
            "co2_kg": co2_kg,
            "saved_fuel_l": saved_fuel_l,
            "saving_rate_pct": saving_rate_pct,
            "saved_cost": saved_cost,
            "saved_co2_kg": saved_co2_kg,
            "annual_fuel_l": annual_fuel_l,
            "annual_cost": annual_cost,
            "annual_co2_kg": annual_co2_kg,
            "annual_saved_fuel_l": annual_saved_fuel_l,
            "annual_saved_cost": annual_saved_cost,
            "annual_saved_co2_kg": annual_saved_co2_kg,
            "pine_trees": pine_trees,
            "note": note,
            "is_measured_fuel": is_measured_fuel,
            "fuel_source_note": fuel_source_note,
        }

    def _recalc_fuel_and_co2(self):
        eco = self._compute_eco_numbers()
        if eco is None:
            self.btn_export_eco_xlsx.setEnabled(False)
            placeholder_rows = [
                ("누적 연료 소비량", "-", "-", "[③ 엑셀 생성 + 그래프 그리기] 실행 후 자동 계산"),
                ("총 연료비", "-", "-", "연료량 × 연료 단가"),
                ("총 CO₂ 배출량", "-", "-", "연료량 × CO₂ 배출계수"),
                ("절감 연료량", "-", "-", "공회전 / 전기구동 / 절감률 / 기준연비 기준"),
                ("연료비 절감액", "-", "-", "절감 연료량 × 연료 단가"),
                ("CO₂ 감축량", "-", "-", "절감 연료량 × CO₂ 배출계수 (소나무 환산)"),
            ]
            self.tbl_eco.setRowCount(len(placeholder_rows))
            for r, row_vals in enumerate(placeholder_rows):
                for c, txt in enumerate(row_vals):
                    it = QTableWidgetItem(txt)
                    it.setTextAlignment(
                        (Qt.AlignmentFlag.AlignLeft if c in (0, 3) else Qt.AlignmentFlag.AlignCenter)
                        | Qt.AlignmentFlag.AlignVCenter
                    )
                    it.setForeground(QColor("#64748B"))
                    self.tbl_eco.setItem(r, c, it)
            return

        self.btn_export_eco_xlsx.setEnabled(bool(self.xlsx_path and os.path.isfile(self.xlsx_path)))
        rows_data = [
            (
                "누적 연료 소비량",
                f"{eco['fuel_l']:,.2f} L",
                f"{eco['annual_fuel_l']:,.1f} L/년",
                f"평균 {eco['avg_lh']:.2f} L/h ({eco['fuel_source_note']})",
                False,
            ),
            (
                "총 연료비",
                f"{eco['fuel_cost']:,.0f} 원",
                f"{eco['annual_cost']:,.0f} 원/년",
                f"연 {eco['annual_cost'] / 10000:,.1f} 만원",
                False,
            ),
            (
                "총 CO₂ 배출량",
                f"{eco['co2_kg']:,.2f} kg",
                f"{eco['annual_co2_kg']:,.1f} kg/년",
                f"연 {eco['annual_co2_kg'] / 1000:,.2f} tCO₂",
                False,
            ),
            (
                "절감 연료량",
                f"{eco['saved_fuel_l']:,.2f} L",
                f"{eco['annual_saved_fuel_l']:,.1f} L/년",
                f"절감률 {eco['saving_rate_pct']:.1f}% ({eco['note']})",
                True,
            ),
            (
                "연료비 절감액",
                f"{eco['saved_cost']:,.0f} 원",
                f"{eco['annual_saved_cost']:,.0f} 원/년",
                f"연 {eco['annual_saved_cost'] / 10000:,.1f} 만원 절감",
                True,
            ),
            (
                "CO₂ 감축량",
                f"{eco['saved_co2_kg']:,.2f} kg",
                f"{eco['annual_saved_co2_kg']:,.1f} kg/년",
                f"연 {eco['annual_saved_co2_kg'] / 1000:,.2f} tCO₂ (소나무 약 {eco['pine_trees']:,.0f}그루)",
                True,
            ),
        ]

        self.tbl_eco.setRowCount(len(rows_data))
        for r, (name, meas, annual, note, highlight) in enumerate(rows_data):
            for c, txt in enumerate((name, meas, annual, note)):
                it = QTableWidgetItem(txt)
                if c in (0, 3):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
                else:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                if highlight:
                    it.setBackground(QColor("#ECFDF5"))
                    it.setForeground(QColor("#047857" if c in (1, 2, 3) else "#065F46"))
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
                self.tbl_eco.setItem(r, c, it)

    def _export_eco_sheet_to_excel(self):
        eco = self._compute_eco_numbers()
        if not eco or not self.xlsx_path or not os.path.isfile(self.xlsx_path):
            QMessageBox.warning(self, "저장 불가", "먼저 [③ 엑셀 생성 + 그래프 그리기]를 실행해 엑셀 파일을 생성해 주세요.")
            return
        try:
            wb = openpyxl.load_workbook(self.xlsx_path)
            sheet_name = "연료비·CO2분석"
            if sheet_name in wb.sheetnames:
                del wb[sheet_name]
            ws = wb.create_sheet(title=sheet_name)
            ws.views.sheetView[0].showGridLines = False

            navy_fill = PatternFill("solid", fgColor="1C2541")
            hl_fill = PatternFill("solid", fgColor="EFF6FF")
            green_fill = PatternFill("solid", fgColor="ECFDF5")
            white_f = Font(name="Malgun Gothic", size=11, bold=True, color="FFFFFF")
            bold_f = Font(name="Malgun Gothic", size=10, bold=True, color="1F2937")
            green_b = Font(name="Malgun Gothic", size=10, bold=True, color="047857")
            body_f = Font(name="Malgun Gothic", size=10, color="1F2937")
            thin = Side(border_style="thin", color="CBD5E1")
            bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

            # 맨 상측(1행), 좌측(A열)에 여백 1줄씩 확보
            ws.row_dimensions[1].height = 14
            ws.column_dimensions["A"].width = 3.5

            ws.merge_cells("B2:E2")
            ws["B2"] = "■ 연료비 절감 및 CO₂ 감축량 분석 리포트"
            ws["B2"].font = white_f
            ws["B2"].fill = navy_fill
            ws["B2"].alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[2].height = 28

            # 1. 입력 조건 (수식 참조용, B4~E12)
            ws["B4"] = "1. 분석 입력 조건"
            ws["B4"].font = bold_f
            params = [
                ("측정 시간 (초)", round(eco["total_dt"], 2), "#,##0.0", "실측 로그 기준"),
                ("연료 종류", self.cb_fuel_type.currentText(), "@", "선택 연료"),
                ("연료 단가 (원/L)", eco["price"], "#,##0", "사용자 설정 단가"),
                ("CO₂ 배출계수 (kg/L)", eco["co2_factor"], "0.00", "경유 2.58 / 휘발유 2.10 / LPG 1.87"),
                ("일일 운행시간 (시간/일)", eco["daily_hrs"], "0.0", "연간 환산 기준"),
                ("연간 운행일수 (일/년)", eco["annual_days"], "#,##0", "연간 환산 기준"),
                ("연간 환산 배수", "=((C9*3600)/C5)*C10", "#,##0.00", "(일일운행시간 × 3600 ÷ 측정시간) × 연간운행일수"),
                ("절감 산정 기준", self.cb_saving_mode.currentText(), "@", eco["note"]),
            ]
            for idx, (label, val, fmt, note) in enumerate(params, start=5):
                c1 = ws.cell(idx, 2, label)
                c2 = ws.cell(idx, 3, val)
                c3 = ws.cell(idx, 4, note)
                ws.merge_cells(start_row=idx, start_column=4, end_row=idx, end_column=5)
                c1.font = bold_f; c1.fill = hl_fill; c1.alignment = Alignment(horizontal="left", vertical="center")
                c2.font = body_f; c2.number_format = fmt; c2.alignment = Alignment(horizontal="right", vertical="center")
                c3.font = body_f; c3.alignment = Alignment(horizontal="left", vertical="center")
                for col_i in range(2, 6):
                    ws.cell(idx, col_i).border = bdr
                ws.row_dimensions[idx].height = 21

            # 2. 계산 결과 (엑셀 수식 연동, B14~E23)
            ws["B14"] = "2. 연료비 절감 및 CO₂ 감축 계산 결과 (엑셀 수식 자동 연동)"
            ws["B14"].font = bold_f
            res_headers = ["분석 항목", "측정 구간 실측", "연간 환산 (예상)", "적용 수식 / 비고"]
            for ci, h in enumerate(res_headers, start=2):
                c = ws.cell(15, ci, h)
                c.font = white_f; c.fill = navy_fill; c.alignment = Alignment(horizontal="center", vertical="center"); c.border = bdr
            ws.row_dimensions[15].height = 23

            result_rows = [
                ("누적 연료 소비량 (L)", round(eco["fuel_l"], 4), "=C16*$C$11", f"연료 산정: {eco['fuel_source_note']}", "#,##0.00", False),
                ("총 연료비 (원)", "=C16*$C$7", "=D16*$C$7", "연료량 × 연료단가", "#,##0", False),
                ("총 CO₂ 배출량 (kg)", "=C16*$C$8", "=D16*$C$8", "연료량 × CO₂배출계수", "#,##0.00", False),
                ("절감 연료량 (L)", round(eco["saved_fuel_l"], 4), "=C19*$C$11", eco["note"], "#,##0.00", True),
                ("연료비 절감액 (원)", "=C19*$C$7", "=D19*$C$7", "절감 연료량 × 연료단가", "#,##0", True),
                ("CO₂ 감축량 (kg)", "=C19*$C$8", "=D19*$C$8", "절감 연료량 × CO₂배출계수", "#,##0.00", True),
                ("CO₂ 감축량 (tCO₂)", "=C21/1000", "=D21/1000", "CO₂감축량(kg) ÷ 1,000", "#,##0.000", True),
                ("소나무 식재 효과 (그루)", "=C21/6.6", "=D21/6.6", "CO₂감축량(kg) ÷ 6.6 (30년생 기준)", "#,##0.0", True),
            ]
            for offset, (title, meas_val, ann_formula, formula_note, num_fmt, is_hl) in enumerate(result_rows):
                r = 16 + offset
                c1 = ws.cell(r, 2, title)
                c2 = ws.cell(r, 3, meas_val)
                c3 = ws.cell(r, 4, ann_formula)
                c4 = ws.cell(r, 5, formula_note)
                c1.font = green_b if is_hl else bold_f
                c2.font = green_b if is_hl else body_f
                c3.font = green_b if is_hl else body_f
                c4.font = body_f
                c2.number_format = num_fmt; c2.alignment = Alignment(horizontal="right", vertical="center")
                c3.number_format = num_fmt; c3.alignment = Alignment(horizontal="right", vertical="center")
                c4.alignment = Alignment(horizontal="left", vertical="center")
                for col_i in range(2, 6):
                    cell = ws.cell(r, col_i)
                    cell.border = bdr
                    if is_hl:
                        cell.fill = green_fill
                ws.row_dimensions[r].height = 22

            ws.column_dimensions["B"].width = 26
            ws.column_dimensions["C"].width = 30
            ws.column_dimensions["D"].width = 24
            ws.column_dimensions["E"].width = 42

            wb.save(self.xlsx_path)
            self.log(f"  => 엑셀 '{sheet_name}' 시트 저장 완료: {self.xlsx_path}")
            self.show_toast("엑셀 파일이 업데이트되었음", 3000)
            self._upload_outputs_to_cloud_if_needed([self.xlsx_path], "엑셀(연료비·CO2분석)")
        except Exception as e:
            QMessageBox.critical(self, "저장 오류", f"엑셀 저장 중 오류가 발생했습니다:\n{e}")


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    win = BLFAnalyzerWindow()
    win.showMaximized()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
