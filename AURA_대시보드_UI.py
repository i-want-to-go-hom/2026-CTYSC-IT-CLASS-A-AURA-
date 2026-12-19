from __future__ import annotations

import io
import base64
import mimetypes
import tempfile
import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import streamlit.components.v1 as components

import json
import math
import os
import re
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from urllib import error, request

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel


APP_TITLE = "AURA by 2026 CTYSC"
DEFAULT_OPENAI_MODEL = "gpt-5"
DEFAULT_GEMINI_MODEL = "gemini-3.6-flash"
DEFAULT_CLAUDE_MODEL = "claude-sonnet-4-6"

FIELD_NAMES = [
    "bpm",
    "resting_heart_rate",
    "walking_heart_rate_avg",
    "hrv",
    "sleep_duration",
    "sleep_efficiency",
    "rem_sleep",
    "steps",
    "activity_minutes",
    "sedentary_minutes",
    "calories_burned",
    "skin_temp_deviation",
    "self_report",
]

DISPLAY_NAMES = {
    "bpm": "평균 심박수",
    "resting_heart_rate": "휴식기 심박수",
    "walking_heart_rate_avg": "걷기 심박수 평균",
    "hrv": "HRV",
    "sleep_duration": "수면시간",
    "sleep_efficiency": "수면효율",
    "rem_sleep": "REM 수면",
    "steps": "걸음 수",
    "activity_minutes": "고·중·저강도 활동시간",
    "sedentary_minutes": "좌식시간",
    "calories_burned": "소모 칼로리",
    "skin_temp_deviation": "피부온도 편차",
    "self_report": "자기보고",
}

HIGHER_IS_WORSE = {
    "bpm",
    "resting_heart_rate",
    "walking_heart_rate_avg",
    "sedentary_minutes",
}
LOWER_IS_WORSE = {
    "hrv",
    "sleep_duration",
    "sleep_efficiency",
    "rem_sleep",
    "steps",
    "activity_minutes",
    "calories_burned",
}
DEVIATION_IS_WORSE = {"skin_temp_deviation"}

MOOD_BURDEN = {
    "tense": 1.0,
    "tired": 0.75,
    "sad": 1.0,
    "calm": 0.0,
    "happy": 0.0,
}


@dataclass
class DailyRecord:
    date: str
    bpm: Optional[float]
    resting_heart_rate: Optional[float]
    walking_heart_rate_avg: Optional[float]
    hrv: Optional[float]
    sleep_duration: Optional[float]
    sleep_efficiency: Optional[float]
    rem_sleep: Optional[float]
    steps: Optional[float]
    activity_minutes: Optional[float]
    sedentary_minutes: Optional[float]
    calories_burned: Optional[float]
    skin_temp_deviation: Optional[float]
    self_report: Optional[str]


@dataclass
class AnalysisResult:
    person_name: str
    previous_date: str
    current_date: str
    stress_change_score: float
    mood_change_score: float
    sleep_health_change_score: float
    total_change_score: float
    data_completeness: float
    changes: Dict[str, Optional[float]]
    risks: Dict[str, Optional[float]]
    previous_record: DailyRecord
    current_record: DailyRecord


def clamp(value: float, low: float = 0.0, high: float = 100.0) -> float:
    return max(low, min(high, value))


def clean_text(value) -> str:
    return "" if value is None else str(value).strip()


def safe_float(value) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "")
    if not text:
        return None
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    return float(match.group()) if match else None


def parse_duration_minutes(value) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip()
    if not text:
        return None

    hour_match = re.search(r"(\d+(?:\.\d+)?)\s*시간", text)
    minute_match = re.search(r"(\d+(?:\.\d+)?)\s*분", text)

    hours = float(hour_match.group(1)) if hour_match else 0.0
    minutes = float(minute_match.group(1)) if minute_match else 0.0

    if hour_match or minute_match:
        return hours * 60.0 + minutes

    return safe_float(text)


def parse_sleep_hours(value) -> Optional[float]:
    minutes = parse_duration_minutes(value)
    return None if minutes is None else minutes / 60.0


def parse_efficiency(value) -> Optional[float]:
    number = safe_float(value)
    if number is None:
        return None
    if 0 <= number <= 1:
        return number * 100.0
    return number


def parse_date(value, workbook_epoch) -> Optional[str]:
    if value is None:
        return None

    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")

    if isinstance(value, (int, float)):
        try:
            parsed = from_excel(value, workbook_epoch)
            return parsed.strftime("%Y-%m-%d")
        except Exception:
            return None

    text = str(value).strip()
    for date_format in ("%Y-%m-%d", "%Y.%m.%d", "%Y/%m/%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, date_format).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def percent_change(previous: Optional[float], current: Optional[float]) -> Optional[float]:
    if previous is None or current is None or abs(previous) < 1e-9:
        return None
    return (current - previous) / abs(previous) * 100.0


def risk_from_change(field_name: str, change: Optional[float]) -> Optional[float]:
    if change is None:
        return None

    if field_name in HIGHER_IS_WORSE:
        harmful = max(0.0, change)
    elif field_name in LOWER_IS_WORSE:
        harmful = max(0.0, -change)
    elif field_name in DEVIATION_IS_WORSE:
        harmful = abs(change)
    else:
        return None

    return clamp(harmful / 30.0, 0.0, 1.0)


def weighted_average(items: List[Tuple[Optional[float], float]]) -> Optional[float]:
    usable = [(value, weight) for value, weight in items if value is not None and weight > 0]
    if not usable:
        return None
    total_weight = sum(weight for _, weight in usable)
    return sum(float(value) * weight for value, weight in usable) / total_weight


def weighted_score(items: List[Tuple[Optional[float], float]]) -> float:
    value = weighted_average(items)
    return 0.0 if value is None else clamp(value * 100.0)


def mood_risk(previous: Optional[str], current: Optional[str]) -> Optional[float]:
    if current is None:
        return None

    current_score = MOOD_BURDEN.get(current.strip().lower())
    if current_score is None:
        return None

    if previous is None:
        return current_score

    previous_score = MOOD_BURDEN.get(previous.strip().lower())
    if previous_score is None:
        return current_score

    return clamp(max(0.0, current_score - previous_score), 0.0, 1.0)


def read_watch_excel(path: Path) -> Tuple[str, List[DailyRecord]]:
    workbook = load_workbook(path, data_only=True, read_only=True)
    sheet = workbook.active

    person_name = clean_text(sheet["N2"].value) or path.stem
    records: List[DailyRecord] = []

                                        
                                              
                               
    max_row = sheet.max_row
    if max_row is None:
        try:
            sheet.calculate_dimension(force=True)
            max_row = sheet.max_row
        except TypeError:
            sheet.calculate_dimension()
            max_row = sheet.max_row

    if max_row is None:
                                        
        max_row = sum(1 for _ in sheet.iter_rows(values_only=True))

                                     
                                                  
    for row_number in range(1, max_row + 1):
        values = [sheet.cell(row=row_number, column=column).value for column in range(1, 15)]

        date_text = parse_date(values[0], workbook.epoch)
        if not date_text:
            continue

        record = DailyRecord(
            date=date_text,
            bpm=safe_float(values[1]),
            resting_heart_rate=safe_float(values[2]),
            walking_heart_rate_avg=safe_float(values[3]),
            hrv=safe_float(values[4]),
            sleep_duration=parse_sleep_hours(values[5]),
            sleep_efficiency=parse_efficiency(values[6]),
            rem_sleep=parse_sleep_hours(values[7]),
            steps=safe_float(values[8]),
            activity_minutes=parse_duration_minutes(values[9]),
            sedentary_minutes=parse_duration_minutes(values[10]),
            calories_burned=safe_float(values[11]),
            skin_temp_deviation=safe_float(values[12]),
            self_report=clean_text(values[13]).lower() or None,
        )
        records.append(record)

    if len(records) < 2:
        raise ValueError(
            "분석하려면 데이터 행이 최소 2개 필요합니다.\n"
            "6행부터 날짜별 데이터를 입력했는지 확인하세요."
        )

    records.sort(key=lambda record: record.date)
    return person_name, records


def analyze(person_name: str, previous: DailyRecord, current: DailyRecord) -> AnalysisResult:
    numeric_fields = [
        "bpm",
        "resting_heart_rate",
        "walking_heart_rate_avg",
        "hrv",
        "sleep_duration",
        "sleep_efficiency",
        "rem_sleep",
        "steps",
        "activity_minutes",
        "sedentary_minutes",
        "calories_burned",
        "skin_temp_deviation",
    ]

    changes = {
        field: percent_change(getattr(previous, field), getattr(current, field))
        for field in numeric_fields
    }

                                            
    previous_temp = previous.skin_temp_deviation
    current_temp = current.skin_temp_deviation

    if previous_temp is None or current_temp is None:
        changes["skin_temp_deviation"] = None
    else:
        changes["skin_temp_deviation"] = abs(current_temp - previous_temp)

    risks = {
        field: risk_from_change(field, changes[field])
        for field in numeric_fields
    }

                                    
    temp_difference = changes["skin_temp_deviation"]
    if temp_difference is None:
        risks["skin_temp_deviation"] = None
    else:
        risks["skin_temp_deviation"] = clamp(temp_difference / 0.5, 0.0, 1.0)
    risks["self_report"] = mood_risk(previous.self_report, current.self_report)

    cardiac = weighted_average([
        (risks["hrv"], 0.40),
        (risks["resting_heart_rate"], 0.30),
        (risks["bpm"], 0.15),
        (risks["walking_heart_rate_avg"], 0.15),
    ])

    sleep_burden = weighted_average([
        (risks["sleep_duration"], 0.45),
        (risks["sleep_efficiency"], 0.35),
        (risks["rem_sleep"], 0.20),
    ])

    activity_burden = weighted_average([
        (risks["steps"], 0.35),
        (risks["activity_minutes"], 0.35),
        (risks["sedentary_minutes"], 0.20),
        (risks["calories_burned"], 0.10),
    ])

    temperature_burden = risks["skin_temp_deviation"]
    self_report_burden = risks["self_report"]

    stress_score = weighted_score([
        (cardiac, 30),
        (sleep_burden, 30),
        (activity_burden, 25),
        (temperature_burden, 15),
    ])

    mood_score = weighted_score([
        (activity_burden, 25),
        (sleep_burden, 25),
        (cardiac, 20),
        (temperature_burden, 10),
        (self_report_burden, 20),
    ])

    sleep_changes = [
        changes["sleep_duration"],
        changes["sleep_efficiency"],
        changes["rem_sleep"],
    ]
    usable_sleep = [value for value in sleep_changes if value is not None]
    sleep_health_change_score = 50.0
    if usable_sleep:
        average_change = sum(usable_sleep) / len(usable_sleep)
        sleep_health_change_score = clamp(50.0 + average_change / 30.0 * 50.0)

    total_change_score = (
        stress_score * 0.45
        + mood_score * 0.40
        + (100.0 - sleep_health_change_score) * 0.15
    )

    current_values = [
        current.bpm,
        current.resting_heart_rate,
        current.walking_heart_rate_avg,
        current.hrv,
        current.sleep_duration,
        current.sleep_efficiency,
        current.rem_sleep,
        current.steps,
        current.activity_minutes,
        current.sedentary_minutes,
        current.calories_burned,
        current.skin_temp_deviation,
        current.self_report,
    ]
    completeness = sum(value is not None for value in current_values) / len(current_values) * 100.0

    return AnalysisResult(
        person_name=person_name,
        previous_date=previous.date,
        current_date=current.date,
        stress_change_score=round(stress_score, 1),
        mood_change_score=round(mood_score, 1),
        sleep_health_change_score=round(sleep_health_change_score, 1),
        total_change_score=round(total_change_score, 1),
        data_completeness=round(completeness, 1),
        changes={
            **{
                field: None if value is None else round(value, 2)
                for field, value in changes.items()
            },
            "self_report": None,
        },
        risks={
            field: None if value is None else round(value, 3)
            for field, value in risks.items()
        },
        previous_record=previous,
        current_record=current,
    )


def post_json(url: str, headers: Dict[str, str], payload: Dict, timeout: int = 120) -> Dict:
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req = request.Request(url, data=body, headers=headers, method="POST")
    try:
        with request.urlopen(req, timeout=timeout) as response:
            return json.loads(response.read().decode("utf-8"))
    except error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"API HTTP 오류 {exc.code}\n{detail}") from exc
    except error.URLError as exc:
        raise RuntimeError(f"네트워크 연결 오류\n{exc.reason}") from exc


def call_openai(api_key: str, model: str, prompt: str) -> str:
    response = post_json(
        "https://api.openai.com/v1/responses",
        {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        },
        {"model": model, "input": prompt, "store": False},
    )

    if isinstance(response.get("output_text"), str) and response["output_text"].strip():
        return response["output_text"].strip()

    texts: List[str] = []
    for output in response.get("output", []):
        if not isinstance(output, dict):
            continue
        for content in output.get("content", []):
            if isinstance(content, dict) and isinstance(content.get("text"), str):
                texts.append(content["text"])

    if not texts:
        raise RuntimeError("GPT 응답에서 텍스트를 찾지 못했습니다.")
    return "\n".join(texts).strip()


def call_gemini(api_key: str, model: str, prompt: str) -> str:
    response = post_json(
        f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
        {
            "x-goog-api-key": api_key,
            "Content-Type": "application/json",
        },
        {
            "contents": [{"parts": [{"text": prompt}]}],
            "generationConfig": {"temperature": 0.2, "maxOutputTokens": 1400},
        },
    )

    candidates = response.get("candidates", [])
    if not candidates:
        raise RuntimeError("Gemini 응답을 찾지 못했습니다.")

    parts = candidates[0].get("content", {}).get("parts", [])
    text = "\n".join(
        part.get("text", "")
        for part in parts
        if isinstance(part, dict)
    ).strip()

    if not text:
        raise RuntimeError("Gemini 응답에서 텍스트를 찾지 못했습니다.")
    return text


def call_claude(api_key: str, model: str, prompt: str) -> str:
    response = post_json(
        "https://api.anthropic.com/v1/messages",
        {
            "x-api-key": api_key,
            "anthropic-version": "2023-06-01",
            "Content-Type": "application/json",
        },
        {
            "model": model,
            "max_tokens": 1400,
            "temperature": 0.2,
            "messages": [{"role": "user", "content": prompt}],
        },
    )

    text = "\n".join(
        block.get("text", "")
        for block in response.get("content", [])
        if isinstance(block, dict) and block.get("type") == "text"
    ).strip()

    if not text:
        raise RuntimeError("Claude 응답에서 텍스트를 찾지 못했습니다.")
    return text


def result_context(result: AnalysisResult) -> str:
    changes = sorted(
        [
            (field, value)
            for field, value in result.changes.items()
            if value is not None
        ],
        key=lambda item: abs(item[1]),
        reverse=True,
    )

    change_text = "\n".join(
        (
            f"- {DISPLAY_NAMES[field]}: {value:.2f}℃"
            if field == "skin_temp_deviation"
            else f"- {DISPLAY_NAMES[field]}: {value:+.2f}%"
        )
        for field, value in changes
    )

    return f"""
[분석 대상]
- 이름: {result.person_name}
- 비교 날짜: {result.previous_date} → {result.current_date}

[변화 점수]
- 스트레스 변화 지수: {result.stress_change_score}점
- 정서 부담 변화 지수: {result.mood_change_score}점
- 수면건강 변화 점수: {result.sleep_health_change_score}점
- 데이터 완성도: {result.data_completeness}%

[자기보고]
- 이전: {result.previous_record.self_report}
- 현재: {result.current_record.self_report}

[항목별 변화율]
{change_text}

주의:
이 결과는 전날 대비 변화를 계산한 연구용 지표이며 의료 진단이 아니다.
자료에 없는 원인을 사실처럼 단정하지 않는다.
""".strip()


def level_text(score: float) -> str:
    if score < 25:
        return "변화가 작음"
    if score < 50:
        return "일부 변화가 나타남"
    if score < 75:
        return "주의해서 추세를 볼 필요가 있음"
    return "여러 지표에서 큰 변화가 나타남"



                                                                               
                                  
                                                                               
def make_excel_template() -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "웨어러블 기록"
    ws["N2"] = "이름 입력"
    ws["A2"] = "AURA 웨어러블 기록 양식"
    ws["A2"].font = Font(bold=True, size=14, color="FFFFFF")
    ws["A2"].fill = PatternFill("solid", fgColor="071C35")
    ws.merge_cells("A2:M2")
    headers = ["날짜", "평균 심박수(bpm)", "휴식기 심박수(bpm)", "걷기 심박수 평균(bpm)",
               "HRV(ms)", "수면시간", "수면효율(%)", "REM 수면", "걸음 수",
               "활동시간(분)", "좌식시간(분)", "소모 칼로리", "피부온도 편차(℃)", "자기보고"]
    for col, value in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=value)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0A2A50")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    units = ["YYYY-MM-DD", "숫자", "숫자", "숫자", "숫자", "예: 7시간 30분 또는 7.5", "0~100", "예: 1시간 30분 또는 1.5", "숫자", "분", "분", "숫자", "숫자", "happy/calm/tense/tired/sad"]
    for col, value in enumerate(units, 1):
        ws.cell(row=5, column=col, value=value).font = Font(italic=True, color="666666", size=9)
    for row in (6, 7):
        for col in range(1, 15):
            ws.cell(row=row, column=col, value=None)
    ws.freeze_panes = "A6"
    ws.row_dimensions[4].height = 36
    for col, width in enumerate([15, 18, 20, 23, 12, 18, 15, 18, 13, 17, 15, 15, 18, 24], 1):
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.sheet_view.showGridLines = False
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def load_excel_bytes(file_bytes: bytes, filename: str):
    suffix = Path(filename).suffix or ".xlsx"
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(file_bytes)
        temp_path = Path(tmp.name)
    try:
        person, recs = read_watch_excel(temp_path)
    finally:
        temp_path.unlink(missing_ok=True)
    if person == temp_path.stem:
        person = Path(filename).stem
    return person, recs



def get_logo_path() -> Optional[Path]:
    """앱 코드와 같은 폴더에 있는 AURA 로고 파일을 찾습니다."""
    base_dir = Path(__file__).resolve().parent
    for filename in ("로고.webp", "로고.png", "logo.webp", "logo.png"):
        candidate = base_dir / filename
        if candidate.is_file():
            return candidate
    return None


def get_repository_template_path() -> Path:
    """Streamlit Cloud가 GitHub 저장소를 내려받은 앱 폴더에서 엑셀 양식을 찾습니다."""
    base_dir = Path(__file__).resolve().parent
    candidates = [
        base_dir / "애플워치 측정 목록.xlsx",
        base_dir / "애플워치 측정 목록.xlsm",
        base_dir / "애플워치 측정 목록",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    raise FileNotFoundError(
        "GitHub 저장소의 앱 파일과 같은 폴더에서 '애플워치 측정 목록.xlsx' 파일을 찾지 못했습니다. "
        "엑셀 파일을 app.py와 같은 폴더(저장소 루트)에 올려 주세요."
    )


def load_repository_template():
    """GitHub 저장소에 포함된 애플워치 측정 목록을 읽어 분석 데이터로 적용합니다."""
    template_path = get_repository_template_path()
    excel_bytes = template_path.read_bytes()
    apply_uploaded_excel(excel_bytes, template_path.name)
    return template_path, excel_bytes

def apply_uploaded_excel(file_bytes: bytes, filename: str):
    person, recs = load_excel_bytes(file_bytes, filename)
    st.session_state.person_name = person
    st.session_state.records = recs
    st.session_state.uploaded_name = filename
    st.session_state.last_result = None
    st.session_state.last_report = ""
    st.session_state.last_solution = ""
    st.session_state.debate = ""


                                                                               
                                                   
                                                                               

st.set_page_config(page_title=APP_TITLE, page_icon=None, layout="centered", initial_sidebar_state="expanded")

st.markdown("""
<style>
.stApp { background: #F4F7FB; }
section[data-testid="stSidebar"] {
    background: #071C35;
}
section[data-testid="stSidebar"] > div {
    padding-top: 1.2rem;
}
section[data-testid="stSidebar"] [data-testid="stImage"] {
    margin: 0 auto 0.35rem auto;
}
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3,
section[data-testid="stSidebar"] span { color: #FFFFFF !important; }
.aura-header { display:flex; align-items:center; justify-content:space-between; gap:24px; background:#050B14; padding:25px 30px; border-radius:15px; color:white; margin-bottom:22px; }
.aura-header-copy { min-width:0; }
.aura-header h1 { color:white; margin:0; font-size:30px; }
.aura-header p { color:#DCE8F5; margin:7px 0 0 0; }
.aura-header .copyright { color:#AAB8C8; font-size:11px; margin-top:10px; letter-spacing:.2px; }
.aura-header-logo { width:86px; max-height:86px; object-fit:contain; flex:0 0 auto; }
@media (max-width:768px) { .aura-header { padding:18px 17px; } .aura-header-logo { width:64px; max-height:64px; } }
div[data-testid="stMetric"] { background: white; border: 1px solid #E3EAF2; padding: 15px; border-radius: 12px; }

/* 버튼 글씨는 기본 상태에서도 항상 보이게 하고, 선택 메뉴는 차분한 테두리로만 표시 */
section[data-testid="stSidebar"] [data-testid="stButton"] button {
    width: 100%;
    min-height: 44px;
    color: #F4F7FB !important;
    background: #102B47 !important;
    border: 1px solid #52677D !important;
    border-radius: 9px !important;
    opacity: 1 !important;
    box-shadow: none !important;
}
section[data-testid="stSidebar"] [data-testid="stButton"] button p,
section[data-testid="stSidebar"] [data-testid="stButton"] button span {
    color: #F4F7FB !important;
    opacity: 1 !important;
}
section[data-testid="stSidebar"] [data-testid="stButton"] button[kind="primary"] {
    color: #FFFFFF !important;
    background: #193651 !important;
    border: 2px solid #C3D0DC !important;
    font-weight: 700 !important;
}
section[data-testid="stSidebar"] [data-testid="stButton"] button:hover,
section[data-testid="stSidebar"] [data-testid="stButton"] button:focus,
section[data-testid="stSidebar"] [data-testid="stButton"] button:active {
    color: #FFFFFF !important;
    background: #193651 !important;
    border-color: #C3D0DC !important;
    opacity: 1 !important;
    outline: none !important;
}
.stButton>button, .stDownloadButton>button { border-radius: 9px; font-weight: 600; }

/* 모바일 화면 최적화 */
@media (max-width: 768px) {
    .block-container {
        padding: 0.8rem 0.85rem 2rem 0.85rem !important;
        max-width: 100% !important;
    }
    .aura-header {
        padding: 18px 17px;
        border-radius: 12px;
        margin-bottom: 16px;
    }
    .aura-header h1 { font-size: 25px; }
    .aura-header p { font-size: 13px; line-height: 1.5; }
    div[data-testid="stHorizontalBlock"] {
        flex-direction: column !important;
        gap: 0.55rem !important;
    }
    div[data-testid="stHorizontalBlock"] > div[data-testid="column"] {
        width: 100% !important;
        min-width: 100% !important;
        flex: 1 1 100% !important;
    }
    div[data-testid="stMetric"] {
        padding: 10px 12px;
        margin-bottom: 4px;
    }
    div[data-testid="stMetricLabel"] { font-size: 0.82rem; }
    div[data-testid="stMetricValue"] { font-size: 1.35rem; }
    .stButton>button, .stDownloadButton>button {
        width: 100%;
        min-height: 46px;
        white-space: normal;
    }
    div[data-testid="stFileUploader"] section {
        padding: 0.8rem !important;
    }
    div[data-testid="stDataFrame"], div[data-testid="stTable"] {
        max-width: 100%;
        overflow-x: auto;
    }
    h1 { font-size: 1.65rem !important; }
    h2 { font-size: 1.35rem !important; }
    h3 { font-size: 1.15rem !important; }
    [data-testid="stSidebar"] { min-width: 0; }
}
</style>
""", unsafe_allow_html=True)

                                           
_header_logo_html = ""
_header_logo_path = get_logo_path()
if _header_logo_path:
    _logo_mime = mimetypes.guess_type(_header_logo_path.name)[0] or "image/png"
    _logo_b64 = base64.b64encode(_header_logo_path.read_bytes()).decode("ascii")
    _header_logo_html = f'<img class="aura-header-logo" src="data:{_logo_mime};base64,{_logo_b64}" alt="AURA 로고">'
st.markdown(
    '<div class="aura-header">'
    '<div class="aura-header-copy"><h1>AURA</h1>'
    '<p>청소년 생체신호 변화 분석</p>'
    '<div class="copyright">© CTYSC AURA TEAM</div></div>'
    f'{_header_logo_html}</div>',
    unsafe_allow_html=True,
)

                                                  
if "aura_page" not in st.session_state:
    st.session_state.aura_page = "대시보드"

with st.sidebar:
    logo_path = get_logo_path()

    if logo_path:
        st.image(str(logo_path), width=145)
    else:
        st.markdown("## AURA")
        st.caption("로고 파일을 앱 코드와 같은 폴더에 넣어 주세요.")

    st.markdown("## AURA 메뉴")

    menu_items = [
        "대시보드",
        "데이터 분석",
        "AI 협업",
        "보고서",
        "API 연결",
        "양식 파일 다운로드",
        "프로그램 소개"
    ]

    for menu_item in menu_items:
        if st.button(
            menu_item,
            key=f"menu_{menu_item}",
            use_container_width=True,
            type="primary" if st.session_state.aura_page == menu_item else "secondary",
        ):
            st.session_state.aura_page = menu_item
            st.session_state.aura_collapse_sidebar = True
            st.rerun()

    st.markdown("---")
    st.caption("AURA는 웨어러블 기록을 바탕으로 변화를 살펴보는 연구용 보조 도구입니다.")



if st.session_state.get("aura_collapse_sidebar", False):

    # 실행할 때마다 고유 번호를 만들어 JavaScript를 새로 실행
    if "aura_collapse_attempt" not in st.session_state:
        st.session_state.aura_collapse_attempt = 0

    st.session_state.aura_collapse_attempt += 1
    collapse_id = st.session_state.aura_collapse_attempt

    components.html(
        f"""
        <script>
        (() => {{
            const doc = window.parent.document;
            let attempts = 0;
            let finished = false;

            const closeSidebar = () => {{
                if (finished) return;

                attempts++;

                const sidebar = doc.querySelector(
                    '[data-testid="stSidebar"]'
                );

                if (!sidebar) return;

                const isVisible =
                    sidebar.getBoundingClientRect().width > 0;

                if (!isVisible) {{
                    finished = true;
                    return;
                }}

                const buttons = Array.from(
                    doc.querySelectorAll('button')
                );

                const closeButton = buttons.find((button) => {{
                    const testId =
                        button.getAttribute('data-testid') || '';

                    const label = (
                        (button.getAttribute('aria-label') || '') +
                        ' ' +
                        (button.getAttribute('title') || '')
                    ).toLowerCase();

                    return (
                        testId === 'stSidebarCollapseButton' ||
                        label.includes('collapse') ||
                        label.includes('close sidebar') ||
                        label.includes('사이드바 닫기')
                    );
                }});

                if (closeButton) {{
                    closeButton.click();
                    finished = true;
                    return;
                }}

                if (attempts >= 20) {{
                    finished = true;
                }}
            }};

            const timer = setInterval(() => {{
                closeSidebar();

                if (finished || attempts >= 20) {{
                    clearInterval(timer);
                }}
            }}, 1);

        }})();
        </script>

        <!-- 실행 번호: {collapse_id} -->
        """,
        height=0
    )

    st.session_state.aura_collapse_sidebar = False



page = st.session_state.aura_page

if "records" not in st.session_state: st.session_state.records = []
if "person_name" not in st.session_state: st.session_state.person_name = "-"
if "last_result" not in st.session_state: st.session_state.last_result = None
if "last_report" not in st.session_state: st.session_state.last_report = ""
if "last_solution" not in st.session_state: st.session_state.last_solution = ""
if "debate" not in st.session_state: st.session_state.debate = ""
if "uploaded_name" not in st.session_state: st.session_state.uploaded_name = ""

                                                         
if page == "양식 파일 다운로드":
    st.subheader("AURA 엑셀 파일 다운로드")

    st.markdown("##### 양식 파일")
    st.write("빈 양식을 내려받아 N2 셀에 이름을 입력하고, 6행부터 날짜별 웨어러블 기록을 작성하세요.")
    blank_template_path = Path(__file__).resolve().parent / "AURA_웨어러블_기록_양식.xlsx"

    if blank_template_path.is_file():
        st.download_button(
            "양식 파일 다운로드",
            data=blank_template_path.read_bytes(),
            file_name=blank_template_path.name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_blank_template",
            use_container_width=True,
        )
    else:
        st.warning("빈 양식 파일을 찾지 못했습니다. AURA_웨어러블_기록_양식.xlsx를 app.py와 같은 폴더에 올려 주세요.")
        st.download_button(
            "양식 파일 다운로드",
            data=b"",
            key="download_blank_template_missing",
            disabled=True,
            use_container_width=True,
        )

    st.markdown("---")
    st.markdown("##### 분석용 실측 데이터 (김0웅학생 실측기록)")
    st.write("작성 방법과 분석 기능을 확인할 수 있는 기존 애플워치 측정 기록입니다.")
    try:
        example_path = get_repository_template_path()
        example_mime = (
            "application/vnd.ms-excel.sheet.macroEnabled.12"
            if example_path.suffix.lower() == ".xlsm"
            else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        st.download_button(
            "분석용 실측 데이터 다운로드",
            data=example_path.read_bytes(),
            file_name=example_path.name,
            mime=example_mime,
            key="download_example_file",
            use_container_width=True,
        )
    except FileNotFoundError:
        st.warning("저장소에서 분석용 실측 데이터 파일을 찾지 못했습니다. 기존 애플워치 측정 목록.xlsx를 확인하세요.")
        st.download_button(
            "분석용 실측 데이터 다운로드",
            data=b"",
            key="download_example_file_missing",
            disabled=True,
            use_container_width=True,
        )

    st.caption("작성한 양식 또는 분석용 실측 데이터는 '데이터 분석' 페이지에서 업로드할 수 있습니다.")
    st.markdown("---")


records = st.session_state.records
if page == "프로그램 소개":
    selected_date = None
    previous = current = None
elif records:
    df = pd.DataFrame([{
        "날짜": r.date, "평균 심박수": r.bpm, "휴식기 심박수": r.resting_heart_rate,
        "걷기 심박수 평균": r.walking_heart_rate_avg, "HRV": r.hrv,
        "수면시간(h)": r.sleep_duration, "수면효율(%)": r.sleep_efficiency,
        "REM 수면(h)": r.rem_sleep, "걸음 수": r.steps,
        "활동시간(분)": r.activity_minutes, "좌식시간(분)": r.sedentary_minutes,
        "소모 칼로리": r.calories_burned, "피부온도 편차": r.skin_temp_deviation,
        "자기보고": r.self_report or ""
    } for r in records])
    name = st.session_state.person_name
    masked_name = name[0] + "○" + name[2:] if len(name) >= 3 else name
    st.caption(f"분석대상 : {masked_name} 님 · 총 {len(records)}일")
    with st.expander("불러온 전체 데이터 보기", expanded=(page == "데이터 분석")):
        st.dataframe(df, use_container_width=True, hide_index=True)

    date_options = [r.date for r in records[1:]]
    default_index = len(date_options)-1
    selected_date = st.selectbox("분석할 날짜", date_options, index=default_index, key="aura_selected_date")
    selected_idx = next(i for i, r in enumerate(records) if r.date == selected_date)
    previous, current = records[selected_idx-1], records[selected_idx]
else:
    st.info("먼저 위의 엑셀 업로드 칸에 웨어러블 기록 파일을 업로드하세요. 양식 파일과 분석용 실측 데이터는 '양식 파일 다운로드' 페이지에서 받을 수 있습니다.")
    selected_date = None
    previous = current = None


def build_report(result: AnalysisResult) -> str:
    lines = ["="*68, "애플워치 생체신호 변화 기반 정신건강 모니터링 보고서", "="*68,
        f"이름: {result.person_name}", f"비교 날짜: {result.previous_date} → {result.current_date}", "",
        "[점수]", f"- 스트레스 변화 지수: {result.stress_change_score}점",
        f"- 정서 부담 변화 지수: {result.mood_change_score}점",
        f"- 수면건강 변화 점수: {result.sleep_health_change_score}점",
        f"- 데이터 완성도: {result.data_completeness}%", "", "[주요 변화]"]
    for field, value in sorted([(k,v) for k,v in result.changes.items() if v is not None], key=lambda x: abs(x[1]), reverse=True):
        lines.append(f"- {DISPLAY_NAMES[field]}: {value:.2f}℃" if field == "skin_temp_deviation" else f"- {DISPLAY_NAMES[field]}: {value:+.2f}%")
    lines += ["", "[자기보고]", f"- 전날: {result.previous_record.self_report or '자료 없음'}", f"- 오늘: {result.current_record.self_report or '자료 없음'}", "",
        "[주의]", "본 결과는 전날 대비 생체신호 변화량을 계산한 연구용 참고 자료입니다.", "질환이나 정신건강 상태를 진단하는 결과가 아닙니다."]
    return "\n".join(lines)


def render_result(result: AnalysisResult):
    st.markdown(f"#### {result.person_name} · {result.previous_date} → {result.current_date}")
    cols = st.columns(4)
    cols[0].metric("스트레스 변화 지수", f"{result.stress_change_score:.1f}점")
    cols[1].metric("정서 부담 변화 지수", f"{result.mood_change_score:.1f}점")
    cols[2].metric("수면건강 변화 점수", f"{result.sleep_health_change_score:.1f}점")
    cols[3].metric("데이터 완성도", f"{result.data_completeness:.0f}%")
    st.caption("수면건강 변화 점수: 50점은 전날과 비슷함, 50점 초과는 수면 지표 개선, 50점 미만은 악화를 의미합니다.")
    rows=[]
    for field, value in result.changes.items():
        if field == "self_report": continue
        rows.append({"항목": DISPLAY_NAMES[field], "변화": "자료 없음" if value is None else (f"{value:.2f}℃" if field == "skin_temp_deviation" else f"{value:+.2f}%"), "악화 위험도": "자료 없음" if result.risks.get(field) is None else f"{result.risks[field]:.3f}"})
    st.markdown("##### 항목별 변화 및 악화 위험도")
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    st.markdown("##### 자기보고 변화")
    a,b=st.columns(2); a.write(f"전날: {result.previous_record.self_report or '자료 없음'}"); b.write(f"오늘: {result.current_record.self_report or '자료 없음'}")


def call_ai(name, key, model, prompt):
    if name == "GPT": return call_openai(key, model, prompt)
    if name == "Gemini": return call_gemini(key, model, prompt)
    if name == "Claude": return call_claude(key, model, prompt)
    raise ValueError(f"지원하지 않는 AI입니다: {name}")


def run_collaboration(result, ais):
    context = result_context(result)
    safe_rule = ("대상 사용자는 청소년이다. 쉬운 한국어로 작성하고 학교생활, 공부, 친구관계, 수면, 스마트폰 사용, 가벼운 운동 등 실제로 조절할 수 있는 생활요인을 중심으로 제안하라. 의료 진단이나 치료 지시를 하지 말고, 위험하거나 심각한 상태가 의심될 때는 보호자·담임교사·상담교사·보건교사 등 믿을 수 있는 성인에게 도움을 요청하도록 안내하라. 데이터에 없는 원인을 사실처럼 단정하지 마라. ")
    progress = st.progress(0, text="AI 협업 준비 중...")
    log=[]
    if len(ais)==1:
        name,key,model=ais[0]
        progress.progress(45,text=f"{name} 단독 분석 중...")
        final=call_ai(name,key,model,safe_rule+"아래 계산 결과를 바탕으로 최종 사용자 보고서를 작성하라. 점수 요약, 중요한 변화 요인, 자기보고와 생체신호의 관계, 오늘 실천할 생활관리 방법 3~5개, 데이터 한계와 의료 진단이 아니라는 주의문을 포함하라.\n\n"+context)
        log=[f"[{name} 단독 분석]\n{final}"]
        solution=final
    else:
        first_name,first_key,first_model=ais[0]
        progress.progress(20,text=f"1차 분석: {first_name}")
        first=call_ai(first_name,first_key,first_model,safe_rule+"아래 계산 결과만 근거로 중요한 변화 요인 2~4개를 분석하라. 수치와 자기보고가 일치하는지도 살펴라. 질병을 진단하지 마라.\n\n"+context)
        log.append(f"[{first_name} 1차 분석]\n{first}")
        reviews=[]
        for idx,(name,key,model) in enumerate(ais[1:], start=1):
            progress.progress(20+idx*25,text=f"검토·보완: {name}")
            review=call_ai(name,key,model,safe_rule+f"아래 계산 결과와 {first_name}의 분석을 검토하라. 타당한 부분, 빠진 지표, 과도한 단정을 구분하고 실천 가능한 생활관리 방법 3~5개를 제안하라.\n\n"+context+f"\n\n[{first_name} 1차 분석]\n{first}")
            reviews.append((name,key,model,review)); log.append(f"[{name} 검토·보완]\n{review}")
        progress.progress(85,text="최종 보고서 통합 중...")
        review_text="\n\n".join(f"[{n} 검토]\n{t}" for n,_,_,t in reviews)
        final=call_ai(first_name,first_key,first_model,safe_rule+"아래 분석과 검토 의견을 통합해 최종 사용자 보고서를 작성하라. 점수 요약, AI 의견 차이, 합의된 변화 요인, 우선순위 생활관리 방법, 데이터 한계와 주의문을 포함하라.\n\n"+context+f"\n\n[{first_name} 1차 분석]\n{first}\n\n"+review_text)
        solution=final
        log.append(f"[{first_name} 최종 통합]\n{final}")
    progress.progress(100,text="AI 협업 완료")
    return "\n\n".join(log), final, solution



                                                
openai_key = st.session_state.get("aura_openai_key", os.getenv("OPENAI_API_KEY", ""))
openai_model = st.session_state.get("aura_openai_model", DEFAULT_OPENAI_MODEL)
gemini_key = st.session_state.get("aura_gemini_key", os.getenv("GEMINI_API_KEY", ""))
gemini_model = st.session_state.get("aura_gemini_model", DEFAULT_GEMINI_MODEL)
claude_key = st.session_state.get("aura_claude_key", os.getenv("ANTHROPIC_API_KEY", ""))
claude_model = st.session_state.get("aura_claude_model", DEFAULT_CLAUDE_MODEL)

              
if page == "프로그램 소개":
    st.subheader("프로그램 소개")
    st.markdown("### AURA")
    st.markdown("**Artificial intelligence Understanding Resilience Assistant**")
    st.caption("인공지능 기반 회복탄력성 이해 및 지원 도구")
    st.write(
        "AURA는 웨어러블 기기의 생체신호와 자기보고 감정을 분석하고, "
        "여러 생성형 AI의 협업을 통해 청소년의 생활관리를 지원하기 위해 개발한 연구용 프로그램입니다."
    )

    st.markdown("#### 1. 연구 및 개발 목적")
    st.write(
        "청소년이 자신의 신체·정서 변화를 쉽게 이해할 수 있도록 개인별 기록을 비교하고, "
        "여러 AI가 분석 결과를 검토·보완하는 시스템을 구현하고자 하였습니다."
    )

    st.markdown("#### 2. 개발 과정")
    st.markdown("""
1. **데이터 수집 및 정리** — 웨어러블 기기로 수집한 2026년 7월 8일부터 7월 21일까지 14일간의 생체신호와 감정 정보를 엑셀 형식으로 정리
2. **분석 알고리즘 설계** — 선택한 기록과 직전 기록을 비교하고, 지표별 변화량 및 영역별 가중치를 적용
3. **다중 AI 협업 구현** — Chat GPT, Gemini, Claude의 API를 연동하여 분석·검토·통합 과정 구성
4. **프로그램 개발** — Python 기반으로 데이터 입력, 시각화, 분석 및 보고서 저장 기능 구현
5. **웹 애플리케이션 전환** — Streamlit 기반으로 재구성하고 GitHub와 연계하여 온라인 배포
    """)

    st.markdown("#### 3. 생체신호 분석 알고리즘")
    st.write(
        "심혈관, 수면, 신체활동, 피부온도 및 자기보고 감정 정보를 활용합니다. "
        "개인별 차이를 고려하여 직전 기록과의 상대적 변화를 분석하며, 결측값은 계산에서 제외합니다."
    )
    st.markdown("""
- **스트레스 변화 지수**: 심혈관·수면·활동·피부온도 변화 종합
- **정서 부담 변화 지수**: 생체신호 변화와 자기보고 감정 반영
- **수면건강 변화 점수**: 수면시간·수면효율·REM 수면시간의 변화 반영
    """)
    st.caption("각 지수는 연구에서 설계한 계산 규칙에 따른 값입니다.")

    st.markdown("#### 4. 생성형 AI 협업 구조")
    st.markdown("**Chat GPT 1차 분석 → Gemini·Claude 검토 및 보완 → Chat GPT 최종 보고서 통합**")
    st.write(
        "웹 버전에서 세 AI를 모두 사용하는 경우의 흐름입니다. "
        "연결된 AI 수에 따라 단독 분석 또는 다중 AI 협업을 수행하며, "
        "원본 계산 결과와 검토 의견을 바탕으로 생활관리 보고서를 작성합니다."
    )

    st.markdown("#### 5. 개발 기술")
    st.markdown("""
| 구분 | 활용 기술 |
| --- | --- |
| 프로그래밍 | Python |
| 데이터 처리 | pandas, openpyxl |
| 웹 인터페이스 | Streamlit |
| AI 연동 | Chat GPT, Gemini, Claude API |
| 코드 관리 및 배포 | GitHub, Streamlit Community Cloud |
    """)

    st.info(
        "AURA는 정신건강 진단이나 치료를 위한 프로그램이 아닙니다. "
        "산출 지수의 임상적 타당성과 다중 AI 협업의 정확도는 추가 검증이 필요합니다."
    )

elif page == "대시보드":
    st.subheader("대시보드")
    if records:
        latest=records[-1]
        c=st.columns(4)
        c[0].metric("최근 날짜", latest.date)
        c[1].metric("평균 심박수", "자료 없음" if latest.bpm is None else f"{latest.bpm:.0f} bpm")
        c[2].metric("HRV", "자료 없음" if latest.hrv is None else f"{latest.hrv:.0f} ms")
        c[3].metric("수면시간", "자료 없음" if latest.sleep_duration is None else f"{latest.sleep_duration:.2f} h")
        c=st.columns(4)
        c[0].metric("수면효율", "자료 없음" if latest.sleep_efficiency is None else f"{latest.sleep_efficiency:.0f}%")
        c[1].metric("걸음 수", "자료 없음" if latest.steps is None else f"{latest.steps:,.0f}")
        c[2].metric("활동시간", "자료 없음" if latest.activity_minutes is None else f"{latest.activity_minutes:.0f}분")
        c[3].metric("좌식시간", "자료 없음" if latest.sedentary_minutes is None else f"{latest.sedentary_minutes:.0f}분")
        st.markdown("##### 최근 기록")
        st.dataframe(df.tail(7), use_container_width=True, hide_index=True)
    else: st.info("'데이터 분석' 페이지에서 웨어러블 엑셀 파일을 업로드하면 대시보드가 표시됩니다.")

elif page == "데이터 분석":
    st.subheader("생체신호 변화 분석")
    st.write("AURA 엑셀 양식에 웨어러블 기록을 입력한 뒤 파일을 업로드하세요.")

    uploaded_excel = st.file_uploader(
        "웨어러블 기록 엑셀 파일 업로드",
        type=["xlsx", "xlsm"],
        key="aura_data_upload",
        help="AURA 엑셀 양식으로 작성한 .xlsx 또는 .xlsm 파일을 선택하세요.",
    )

    if uploaded_excel is not None:
        if st.session_state.uploaded_name != uploaded_excel.name:
            try:
                apply_uploaded_excel(uploaded_excel.getvalue(), uploaded_excel.name)
                st.success(f"'{uploaded_excel.name}' 파일을 불러왔습니다.")
                st.rerun()
            except Exception as exc:
                st.error(f"엑셀 파일을 불러오지 못했습니다: {exc}")

    if records:
        if st.button("선택 날짜 분석하기", type="primary", use_container_width=True):
            try:
                with st.spinner("생체신호 변화량과 점수를 계산하고 있습니다..."):
                    result=analyze(st.session_state.person_name, previous, current)
                    st.session_state.last_result=result
                    st.session_state.last_report=build_report(result)
                st.success("변화량 분석 완료")
            except Exception as exc: st.error(f"분석 오류: {exc}")
        if st.session_state.last_result: render_result(st.session_state.last_result)

    st.markdown("---")
    st.caption("AURA는 생체신호 변화량을 살펴보는 연구용 보조 도구이며, 의료 진단이나 치료를 대신하지 않습니다.")

elif page == "AI 협업":
    st.subheader("AI 협업 분석")
    if records:
        st.write(f"분석 날짜: **{previous.date} → {current.date}**")
        if st.session_state.last_result is None:
            st.warning("먼저 '데이터 분석' 페이지에서 선택 날짜 분석을 실행하세요.")
        else:
            selected=[]
            if openai_key.strip(): selected.append(("GPT",openai_key.strip(),openai_model.strip()))
            if gemini_key.strip(): selected.append(("Gemini",gemini_key.strip(),gemini_model.strip()))
            if claude_key.strip(): selected.append(("Claude",claude_key.strip(),claude_model.strip()))
            st.caption(f"사용 가능한 AI: {', '.join(x[0] for x in selected) if selected else '없음'}")
            if st.button("AI 협업 시작", type="primary", use_container_width=True):
                if not selected: st.error("GPT, Gemini, Claude 중 최소 한 개의 API 키를 입력하세요.")
                elif any(not x[2] for x in selected): st.error("API 키를 입력한 AI의 모델명도 입력해야 합니다.")
                else:
                    try:
                        with st.spinner("AI들이 분석·검토·통합하고 있습니다. API 사용량과 비용이 발생할 수 있습니다."):
                            debate,report,solution=run_collaboration(st.session_state.last_result,selected)
                        st.session_state.debate=debate
                        st.session_state.last_report=report
                        st.session_state.last_solution=solution
                        st.success("AI 협업 및 최종 보고서 생성 완료")
                    except Exception as exc: st.error(f"AI 분석 오류: {exc}")
            if st.session_state.debate:
                with st.expander("AI별 분석 및 검토 내용", expanded=True): st.markdown(st.session_state.debate)
                st.markdown("### 최종 AI 보고서")
                st.markdown(st.session_state.last_report)
                st.download_button("보고서 다운로드", st.session_state.last_report, file_name=f"AURA_report_{selected_date}.txt", mime="text/plain", use_container_width=True)
                st.download_button("솔루션 다운로드", st.session_state.last_solution, file_name=f"AURA_solution_{st.session_state.person_name}_{selected_date}.txt", mime="text/plain", use_container_width=True)

elif page == "API 연결":
    st.subheader("AI API 연결 설정")
    st.write("사용할 AI의 API 키와 모델명을 입력한 뒤 연결 시험을 진행하세요. 입력한 키는 현재 Streamlit 세션에서만 사용됩니다.")
    openai_key = st.text_input("OpenAI API Key", value=os.getenv("OPENAI_API_KEY", ""), type="password", key="aura_openai_key")
    openai_model = st.text_input("GPT 모델명", value=DEFAULT_OPENAI_MODEL, key="aura_openai_model")
    gemini_key = st.text_input("Gemini API Key", value=os.getenv("GEMINI_API_KEY", ""), type="password", key="aura_gemini_key")
    gemini_model = st.text_input("Gemini 모델명", value=DEFAULT_GEMINI_MODEL, key="aura_gemini_model")
    claude_key = st.text_input("Claude API Key", value=os.getenv("ANTHROPIC_API_KEY", ""), type="password", key="aura_claude_key")
    claude_model = st.text_input("Claude 모델명", value=DEFAULT_CLAUDE_MODEL, key="aura_claude_model")
    if st.button("API 연결 시험", type="primary", use_container_width=True):
        configured = [("GPT", openai_key, openai_model, call_openai), ("Gemini", gemini_key, gemini_model, call_gemini), ("Claude", claude_key, claude_model, call_claude)]
        configured = [x for x in configured if x[1].strip()]
        if not configured:
            st.warning("최소 한 개의 API 키를 입력하세요.")
        else:
            for name, key, model, fn in configured:
                if not model.strip():
                    st.error(f"{name} 모델명을 입력하세요.")
                    continue
                try:
                    with st.spinner(f"{name} 연결 시험 중..."):
                        answer = fn(key.strip(), model.strip(), f"연결 시험입니다. {name} 연결 성공이라고만 답하세요.")
                    st.success(f"{name} 연결 성공: {answer[:100]}")
                except Exception as exc:
                    st.error(f"{name} 연결 실패: {exc}")

elif page == "보고서":
    st.subheader("보고서 및 솔루션")
    if st.session_state.last_result:
        if st.session_state.last_report:
            st.markdown("#### 분석 보고서")
            st.text(st.session_state.last_report)
            st.download_button("보고서 다운로드", st.session_state.last_report, file_name=f"AURA_report_{st.session_state.last_result.current_date}.txt", mime="text/plain", use_container_width=True)
        if st.session_state.last_solution:
            st.markdown("#### AI 생활관리 솔루션")
            st.markdown(st.session_state.last_solution)
            st.download_button("솔루션 다운로드", st.session_state.last_solution, file_name=f"AURA_solution_{st.session_state.person_name}_{st.session_state.last_result.current_date}.txt", mime="text/plain", use_container_width=True)
        elif st.session_state.last_report:
            st.info("AI 솔루션은 AI 협업 페이지에서 생성할 수 있습니다.")
    else: st.info("먼저 데이터 분석을 실행하세요.")