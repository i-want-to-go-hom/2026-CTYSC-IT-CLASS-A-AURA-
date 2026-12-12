from __future__ import annotations

import json
import math
import os
import re
import threading
import tkinter as tk
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Dict, List, Optional, Tuple
from urllib import error, request

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel
from PIL import Image, ImageTk


APP_TITLE = "AURA(Artificial intelligence Understanding Resilience Assistant)"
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

    # 일부 외부 도구로 생성된 Excel 파일은 읽기 전용 모드에서
    # max_row가 None으로 표시될 수 있다. 이 경우 실제 사용 범위를
    # 강제로 계산한 뒤 마지막 행을 다시 확인한다.
    max_row = sheet.max_row
    if max_row is None:
        try:
            sheet.calculate_dimension(force=True)
            max_row = sheet.max_row
        except TypeError:
            sheet.calculate_dimension()
            max_row = sheet.max_row

    if max_row is None:
        # 마지막 안전장치: 실제 행을 순회해 행 수를 계산한다.
        max_row = sum(1 for _ in sheet.iter_rows(values_only=True))

    for row_number in range(6, max_row + 1):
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

    # 피부온도 편차는 백분율이 아니라 전날과 오늘의 실제 차이(℃)로 계산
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

    # 피부온도 편차는 0.5℃ 차이를 위험도 1.0으로 환산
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


class WatchHealthApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1500x920")
        self.minsize(1200, 760)
        self.configure(bg="#F4F7FB")

        self.file_path = tk.StringVar()
        self.person_name = tk.StringVar(value="-")
        self.selected_date = tk.StringVar()
        self.status = tk.StringVar(value="애플워치 측정 목록 엑셀을 불러오세요.")
        self.task_progress = tk.DoubleVar(value=0.0)
        self.task_progress_text = tk.StringVar(value="대기 중")

        self.openai_key = tk.StringVar(value=os.getenv("OPENAI_API_KEY", ""))
        self.gemini_key = tk.StringVar(value=os.getenv("GEMINI_API_KEY", ""))
        self.claude_key = tk.StringVar(value=os.getenv("ANTHROPIC_API_KEY", ""))

        self.openai_model = tk.StringVar(value=DEFAULT_OPENAI_MODEL)
        self.gemini_model = tk.StringVar(value=DEFAULT_GEMINI_MODEL)
        self.claude_model = tk.StringVar(value=DEFAULT_CLAUDE_MODEL)

        self.records: List[DailyRecord] = []
        self.last_result: Optional[AnalysisResult] = None
        self.last_report = ""
        self.last_solution = ""
        self.current_page = "dashboard"
        self.logo_image = None
        self.metric_vars = {
            "stress": tk.StringVar(value="--"),
            "mood": tk.StringVar(value="--"),
            "sleep": tk.StringVar(value="--"),
            "complete": tk.StringVar(value="--"),
        }

        self._build_ui()


    def _build_ui(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        self.configure(bg="#071C35")

        style.configure(".", font=("맑은 고딕", 10))
        style.configure("Sidebar.TFrame", background="#071C35")
        style.configure("Main.TFrame", background="#F4F7FB")
        style.configure("Card.TFrame", background="#FFFFFF")
        style.configure("Card.TLabel", background="#FFFFFF", foreground="#162033")
        style.configure(
            "Nav.TButton",
            background="#071C35",
            foreground="#FFFFFF",
            borderwidth=0,
            anchor="w",
            padding=(18, 12),
            font=("맑은 고딕 보통", 11, "bold"),
        )
        style.map(
            "Nav.TButton",
            background=[("active", "#12375F"), ("pressed", "#1F5FAE")],
        )
        style.configure(
            "Primary.TButton",
            background="#0D3D78",
            foreground="#FFFFFF",
            borderwidth=0,
            padding=(16, 10),
            font=("맑은 고딕", 10, "bold"),
        )
        style.map(
            "Primary.TButton",
            background=[("active", "#1557A6"), ("pressed", "#092F60")],
        )
        style.configure(
            "Light.TButton",
            background="#FFFFFF",
            foreground="#0D3D78",
            borderwidth=1,
            padding=(14, 9),
            font=("맑은 고딕", 10, "bold"),
        )
        style.map("Light.TButton", background=[("active", "#EAF2FC")])
        style.configure(
            "TNotebook.Tab",
            padding=(16, 9),
            font=("맑은 고딕", 10, "bold"),
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", "#0D3D78")],
            foreground=[("selected", "#FFFFFF")],
        )
        style.configure(
            "Treeview",
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            rowheight=31,
            borderwidth=0,
        )
        style.configure(
            "Treeview.Heading",
            background="#E8F0FA",
            foreground="#0D2F5B",
            font=("맑은 고딕", 9, "bold"),
        )
        style.map(
            "Treeview",
            background=[("selected", "#D6E8FF")],
            foreground=[("selected", "#0B1B31")],
        )
        style.configure(
            "Task.Horizontal.TProgressbar",
            troughcolor="#DCE6F2",
            background="#2D77D0",
            lightcolor="#2D77D0",
            darkcolor="#2D77D0",
        )

        root = tk.Frame(self, bg="#071C35")
        root.pack(fill="both", expand=True)

        self.sidebar = tk.Frame(root, bg="#071C35", width=245)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        self.content_shell = tk.Frame(root, bg="#F4F7FB")
        self.content_shell.pack(side="right", fill="both", expand=True)

        self._build_sidebar()
        self._build_header()

        self.page_container = tk.Frame(self.content_shell, bg="#F4F7FB")
        self.page_container.pack(fill="both", expand=True, padx=18, pady=(0, 18))

        self.pages: Dict[str, tk.Frame] = {}
        for page_name in ("dashboard", "data", "results", "ai", "report"):
            page = tk.Frame(self.page_container, bg="#F4F7FB")
            page.grid(row=0, column=0, sticky="nsew")
            self.pages[page_name] = page

        self.page_container.grid_rowconfigure(0, weight=1)
        self.page_container.grid_columnconfigure(0, weight=1)

        self._build_dashboard_page(self.pages["dashboard"])
        self._build_data_page(self.pages["data"])
        self._build_results_page(self.pages["results"])
        self._build_ai_page(self.pages["ai"])
        self._build_report_page(self.pages["report"])
        self.show_page("dashboard")

    def _resource_path(self, filename: str) -> Path:
        """
        일반 Python 실행과 PyInstaller EXE 실행에서 모두
        리소스 파일의 실제 위치를 찾아준다.
        """
        import sys

        if hasattr(sys, "_MEIPASS"):
            base_path = Path(sys._MEIPASS)
        else:
            base_path = Path(__file__).resolve().parent

        return base_path / filename

    def _load_logo(self, size: Tuple[int, int]) -> Optional[ImageTk.PhotoImage]:
        """
        코드 파일과 같은 폴더의 로고.png를 불러온다.
        로고를 찾지 못하거나 열 수 없으면 터미널에 원인을 표시한다.
        """
        logo_path = self._resource_path("로고.png")

        print("AURA 로고 경로:", logo_path)

        if not logo_path.exists():
            print("로고 파일을 찾지 못했습니다:", logo_path)
            return None

        try:
            image = Image.open(logo_path).convert("RGBA")
            image.thumbnail(size, Image.Resampling.LANCZOS)
            return ImageTk.PhotoImage(image)
        except Exception as exc:
            print("로고 불러오기 오류:", exc)
            return None

    def _build_sidebar(self) -> None:
        self.logo_image = self._load_logo((165, 165))

        if self.logo_image is not None:
            self.logo_label = tk.Label(
                self.sidebar,
                image=self.logo_image,
                bg="#071C35",
                bd=0,
                highlightthickness=0,
            )
            self.logo_label.image = self.logo_image
            self.logo_label.pack(pady=(24, 8))
        else:
            self.logo_label = tk.Label(
                self.sidebar,
                text="AURA",
                bg="#071C35",
                fg="#FFFFFF",
                font=("Georgia", 28, "bold"),
            )
            self.logo_label.pack(pady=(34, 14))

        tk.Label(
            self.sidebar,
            text="AURA",
            bg="#071C35",
            fg="#FFFFFF",
            font=("Georgia", 22, "bold"),
        ).pack()

        tk.Label(
            self.sidebar,
            text="Mental Health AI Assistant",
            bg="#071C35",
            fg="#AFC7E3",
            font=("맑은 고딕", 9),
        ).pack(pady=(2, 24))

        nav_items = [
            ("⌂  대시보드", "dashboard"),
            ("⇧  데이터 입력", "data"),
            ("▥  분석 결과", "results"),
            ("✦  AI 솔루션", "ai"),
            ("▤  보고서", "report"),
        ]
        for label, page in nav_items:
            ttk.Button(
                self.sidebar,
                text=label,
                style="Nav.TButton",
                command=lambda p=page: self.show_page(p),
            ).pack(fill="x", padx=12, pady=3)

        tk.Label(
            self.sidebar,
            text="AURA v2.0\n© 2026 CTYSC AURA Team",
            bg="#071C35",
            fg="#AFC7E3",
            justify="left",
            font=("맑은 고딕", 9),
        ).pack(side="bottom", anchor="w", padx=24, pady=24)

    def _build_header(self) -> None:
        header = tk.Frame(self.content_shell, bg="#0A2A50", height=112)
        header.pack(fill="x")
        header.pack_propagate(False)

        title_box = tk.Frame(header, bg="#0A2A50")
        title_box.pack(side="left", padx=28, pady=18)

        tk.Label(
            title_box,
            text="AURA",
            bg="#0A2A50",
            fg="#FFFFFF",
            font=("Georgia", 36, "bold"),
        ).pack(anchor="w")
        tk.Label(
            title_box,
            text="Artificial intelligence Understanding Resilience Assistant",
            bg="#0A2A50",
            fg="#D7E6F7",
            font=("맑은 고딕", 11),
        ).pack(anchor="w", pady=(2, 0))

        status_box = tk.Frame(
            header,
            bg="#102F55",
            highlightthickness=1,
            highlightbackground="#52759C",
        )
        status_box.pack(side="right", padx=28, pady=20)

        tk.Label(
            status_box,
            text="데이터 상태",
            bg="#102F55",
            fg="#BFD0E4",
            font=("맑은 고딕", 9),
        ).pack(anchor="w", padx=16, pady=(10, 2))
        tk.Label(
            status_box,
            textvariable=self.status,
            bg="#102F55",
            fg="#FFFFFF",
            font=("맑은 고딕", 10, "bold"),
            wraplength=260,
            justify="left",
        ).pack(anchor="w", padx=16, pady=(0, 10))

    def show_page(self, page_name: str) -> None:
        self.current_page = page_name
        self.pages[page_name].tkraise()

    def _make_card(self, parent: tk.Widget, title: str = "") -> tk.Frame:
        card = tk.Frame(
            parent,
            bg="#FFFFFF",
            highlightthickness=1,
            highlightbackground="#D7E0EA",
        )
        if title:
            tk.Label(
                card,
                text=title,
                bg="#FFFFFF",
                fg="#14213A",
                font=("맑은 고딕", 12, "bold"),
            ).pack(anchor="w", padx=18, pady=(14, 8))
        return card

    def _build_dashboard_page(self, parent: tk.Frame) -> None:
        title = tk.Label(
            parent,
            text="대시보드",
            bg="#F4F7FB",
            fg="#12213A",
            font=("맑은 고딕", 20, "bold"),
        )
        title.pack(anchor="w", pady=(16, 12))

        metrics = tk.Frame(parent, bg="#F4F7FB")
        metrics.pack(fill="x")
        for i in range(4):
            metrics.grid_columnconfigure(i, weight=1, uniform="metric")

        metric_info = [
            ("스트레스 변화 지수", self.metric_vars["stress"], "#2D72C9"),
            ("정서 부담 변화 지수", self.metric_vars["mood"], "#14966D"),
            ("수면건강 변화 점수", self.metric_vars["sleep"], "#6949C6"),
            ("데이터 완성도", self.metric_vars["complete"], "#184B8A"),
        ]
        for col, (name, variable, color) in enumerate(metric_info):
            card = tk.Frame(
                metrics,
                bg="#FFFFFF",
                highlightthickness=1,
                highlightbackground="#D6E0EA",
                padx=18,
                pady=16,
            )
            card.grid(row=0, column=col, sticky="nsew", padx=(0 if col == 0 else 8, 0))
            tk.Label(
                card,
                text=name,
                bg="#FFFFFF",
                fg="#26364C",
                font=("맑은 고딕", 10, "bold"),
            ).pack(anchor="w")
            tk.Label(
                card,
                textvariable=variable,
                bg="#FFFFFF",
                fg=color,
                font=("맑은 고딕", 25, "bold"),
            ).pack(anchor="w", pady=(12, 5))
            tk.Label(
                card,
                text="분석 후 자동 표시",
                bg="#FFFFFF",
                fg="#79889B",
                font=("맑은 고딕", 8),
            ).pack(anchor="w")

        summary_card = self._make_card(parent, "최근 데이터 요약")
        summary_card.pack(fill="both", expand=True, pady=14)

        self.dashboard_summary = tk.Text(
            summary_card,
            bg="#FFFFFF",
            fg="#1F2C3D",
            relief="flat",
            font=("맑은 고딕", 11),
            padx=14,
            pady=8,
            height=14,
            state="disabled",
        )
        self.dashboard_summary.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        buttons = tk.Frame(parent, bg="#F4F7FB")
        buttons.pack(fill="x")
        ttk.Button(
            buttons,
            text="데이터 불러오기",
            style="Light.TButton",
            command=lambda: self.show_page("data"),
        ).pack(side="left", fill="x", expand=True, padx=(0, 8))
        ttk.Button(
            buttons,
            text="분석 시작",
            style="Light.TButton",
            command=self.calculate_selected,
        ).pack(side="left", fill="x", expand=True, padx=8)
        ttk.Button(
            buttons,
            text="AI 솔루션 보기",
            style="Primary.TButton",
            command=lambda: self.show_page("ai"),
        ).pack(side="left", fill="x", expand=True, padx=(8, 0))

    def _build_data_page(self, parent: tk.Frame) -> None:
        tk.Label(
            parent,
            text="데이터 입력",
            bg="#F4F7FB",
            fg="#12213A",
            font=("맑은 고딕", 20, "bold"),
        ).pack(anchor="w", pady=(16, 12))

        top = self._make_card(parent, "엑셀 파일 및 분석 날짜")
        top.pack(fill="x")

        row = tk.Frame(top, bg="#FFFFFF")
        row.pack(fill="x", padx=18, pady=(0, 14))
        ttk.Entry(row, textvariable=self.file_path).pack(side="left", fill="x", expand=True)
        ttk.Button(
            row,
            text="엑셀 선택",
            style="Primary.TButton",
            command=self.select_excel,
        ).pack(side="left", padx=(10, 0))

        row2 = tk.Frame(top, bg="#FFFFFF")
        row2.pack(fill="x", padx=18, pady=(0, 16))
        tk.Label(
            row2,
            text="이름",
            bg="#FFFFFF",
            fg="#26364C",
            font=("맑은 고딕", 10, "bold"),
        ).pack(side="left")
        tk.Label(
            row2,
            textvariable=self.person_name,
            bg="#FFFFFF",
            fg="#0D3D78",
            font=("맑은 고딕", 11, "bold"),
        ).pack(side="left", padx=(8, 24))

        tk.Label(
            row2,
            text="분석 날짜",
            bg="#FFFFFF",
            fg="#26364C",
            font=("맑은 고딕", 10, "bold"),
        ).pack(side="left")
        self.date_combo = ttk.Combobox(
            row2,
            textvariable=self.selected_date,
            state="readonly",
            width=18,
        )
        self.date_combo.pack(side="left", padx=(8, 12))
        self.date_combo.bind("<<ComboboxSelected>>", self.on_date_selected)

        ttk.Button(
            row2,
            text="선택 날짜 분석",
            style="Primary.TButton",
            command=self.calculate_selected,
        ).pack(side="right")

        table_card = self._make_card(parent, "불러온 웨어러블 데이터")
        table_card.pack(fill="both", expand=True, pady=14)

        columns = ("date", "bpm", "hrv", "sleep", "efficiency", "steps", "activity", "mood")
        self.tree = ttk.Treeview(table_card, columns=columns, show="headings")
        headings = {
            "date": "날짜", "bpm": "BPM", "hrv": "HRV", "sleep": "수면",
            "efficiency": "효율", "steps": "걸음", "activity": "활동", "mood": "자기보고",
        }
        for column in columns:
            self.tree.heading(column, text=headings[column])
            self.tree.column(column, anchor="center", width=100)
        scroll = ttk.Scrollbar(table_card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=(14, 0), pady=(0, 14))
        scroll.pack(side="right", fill="y", padx=(0, 14), pady=(0, 14))
        self.tree.bind("<<TreeviewSelect>>", self.on_tree_select)

    def _build_results_page(self, parent: tk.Frame) -> None:
        tk.Label(
            parent,
            text="분석 결과",
            bg="#F4F7FB",
            fg="#12213A",
            font=("맑은 고딕", 20, "bold"),
        ).pack(anchor="w", pady=(16, 12))

        card = self._make_card(parent, "변화량 점수 및 세부 결과")
        card.pack(fill="both", expand=True)

        self.score_text = scrolledtext.ScrolledText(
            card,
            wrap="word",
            font=("맑은 고딕", 13),
            bg="#FBFDFF",
            fg="#162033",
            relief="flat",
            padx=22,
            pady=18,
        )
        self.score_text.pack(fill="both", expand=True, padx=12, pady=(0, 12))

    def _build_ai_page(self, parent: tk.Frame) -> None:
        tk.Label(
            parent,
            text="AI 솔루션 · 청소년 맞춤",
            bg="#F4F7FB",
            fg="#12213A",
            font=("맑은 고딕", 20, "bold"),
        ).pack(anchor="w", pady=(16, 12))

        api = self._make_card(parent, "생성형 AI 설정 — 최소 1개")
        api.pack(fill="x")

        grid = tk.Frame(api, bg="#FFFFFF")
        grid.pack(fill="x", padx=18, pady=(0, 14))
        rows = [
            ("GPT API 키", self.openai_key, True),
            ("GPT 모델", self.openai_model, False),
            ("Gemini API 키", self.gemini_key, True),
            ("Gemini 모델", self.gemini_model, False),
            ("Claude API 키", self.claude_key, True),
            ("Claude 모델", self.claude_model, False),
        ]
        for i, (name, variable, secret) in enumerate(rows):
            r, c = divmod(i, 2)
            block = tk.Frame(grid, bg="#FFFFFF")
            block.grid(row=r, column=c, sticky="ew", padx=(0 if c == 0 else 10, 0), pady=4)
            grid.grid_columnconfigure(c, weight=1)
            tk.Label(
                block,
                text=name,
                bg="#FFFFFF",
                fg="#26364C",
                font=("맑은 고딕", 9, "bold"),
            ).pack(anchor="w")
            ttk.Entry(block, textvariable=variable, show="*" if secret else "").pack(fill="x", pady=(3, 0))

        controls = tk.Frame(api, bg="#FFFFFF")
        controls.pack(fill="x", padx=18, pady=(0, 16))
        ttk.Button(
            controls,
            text="API 연결 시험",
            style="Light.TButton",
            command=self.test_apis,
        ).pack(side="left")
        ttk.Button(
            controls,
            text="입력된 AI로 분석 실행",
            style="Primary.TButton",
            command=self.start_ai_collaboration,
        ).pack(side="right")

        progress_card = self._make_card(parent, "진행 상태")
        progress_card.pack(fill="x", pady=12)
        progress_row = tk.Frame(progress_card, bg="#FFFFFF")
        progress_row.pack(fill="x", padx=18, pady=(0, 12))
        tk.Label(
            progress_row,
            textvariable=self.task_progress_text,
            bg="#FFFFFF",
            fg="#24354C",
            font=("맑은 고딕", 9, "bold"),
        ).pack(side="left")
        self.task_progress_label = tk.Label(
            progress_row,
            text="0%",
            bg="#FFFFFF",
            fg="#0D3D78",
            font=("맑은 고딕", 9, "bold"),
        )
        self.task_progress_label.pack(side="right")
        self.task_progressbar = ttk.Progressbar(
            progress_card,
            orient="horizontal",
            mode="determinate",
            maximum=100,
            variable=self.task_progress,
            style="Task.Horizontal.TProgressbar",
        )
        self.task_progressbar.pack(fill="x", padx=18, pady=(0, 14))

        output = self._make_card(parent, "AI 분석 및 토론")
        output.pack(fill="both", expand=True)

        self.notebook = ttk.Notebook(output)
        self.notebook.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        text_options = dict(
            wrap="word",
            font=("맑은 고딕", 11),
            bg="#FBFDFF",
            fg="#162033",
            relief="flat",
            padx=16,
            pady=14,
        )
        self.debate_text = scrolledtext.ScrolledText(self.notebook, **text_options)
        self.final_text = scrolledtext.ScrolledText(self.notebook, **text_options)
        self.notebook.add(self.debate_text, text="AI 토론")
        self.notebook.add(self.final_text, text="최종 보고서")

    def _build_report_page(self, parent: tk.Frame) -> None:
        tk.Label(
            parent,
            text="보고서 및 다운로드",
            bg="#F4F7FB",
            fg="#12213A",
            font=("맑은 고딕", 20, "bold"),
        ).pack(anchor="w", pady=(16, 12))

        card = self._make_card(parent, "최종 결과")
        card.pack(fill="both", expand=True)

        self.report_preview = scrolledtext.ScrolledText(
            card,
            wrap="word",
            font=("맑은 고딕", 12),
            bg="#FBFDFF",
            fg="#162033",
            relief="flat",
            padx=18,
            pady=16,
        )
        self.report_preview.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        buttons = tk.Frame(parent, bg="#F4F7FB")
        buttons.pack(fill="x", pady=(10, 0))
        # 일부 Windows ttk 테마에서 버튼 글자색이 배경색과 같게 표시되는
        # 문제가 있어, 다운로드 버튼은 색상을 직접 지정하는 tk.Button으로 구성한다.
        tk.Button(
            buttons,
            text="솔루션 다운로드",
            command=self.save_solution,
            bg="#0D3D78",
            fg="#FFFFFF",
            activebackground="#1557A6",
            activeforeground="#FFFFFF",
            disabledforeground="#D9E2F0",
            relief="flat",
            borderwidth=0,
            padx=16,
            pady=10,
            font=("맑은 고딕", 10, "bold"),
            cursor="hand2",
        ).pack(side="right")
        tk.Button(
            buttons,
            text="보고서 다운로드",
            command=self.save_report,
            bg="#FFFFFF",
            fg="#0D3D78",
            activebackground="#EAF2FC",
            activeforeground="#0D3D78",
            disabledforeground="#7B8798",
            relief="solid",
            borderwidth=1,
            padx=14,
            pady=9,
            font=("맑은 고딕", 10, "bold"),
            cursor="hand2",
        ).pack(side="right", padx=(0, 10))

    def set_task_progress(self, value: float, message: str) -> None:
        value = clamp(value, 0.0, 100.0)
        self.task_progress.set(value)
        self.task_progress_text.set(message)
        self.task_progress_label.config(text=f"{value:.0f}%")
        self.update_idletasks()

    def reset_task_progress(self, message: str = "대기 중") -> None:
        self.set_task_progress(0.0, message)

    def select_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="애플워치 측정 목록 선택",
            filetypes=[("Excel 파일", "*.xlsx"), ("모든 파일", "*.*")],
        )
        if not path:
            return

        try:
            person_name, records = read_watch_excel(Path(path))
            self.file_path.set(path)
            self.person_name.set(person_name)
            self.records = records

            dates = [record.date for record in records[1:]]
            self.date_combo["values"] = dates
            if dates:
                self.selected_date.set(dates[-1])

            self.refresh_tree()
            self.status.set(
                f"{person_name}: {len(records)}일 데이터 불러오기 완료"
            )
            self._update_dashboard_summary()
        except Exception as exc:
            messagebox.showerror("엑셀 불러오기 오류", str(exc))

    def _update_dashboard_summary(self) -> None:
        if not self.records:
            return
        record = self.records[-1]
        items = [
            ("최근 날짜", record.date),
            ("평균 심박수", "자료 없음" if record.bpm is None else f"{record.bpm:.0f} bpm"),
            ("HRV", "자료 없음" if record.hrv is None else f"{record.hrv:.0f} ms"),
            ("수면시간", "자료 없음" if record.sleep_duration is None else f"{record.sleep_duration:.2f} h"),
            ("수면효율", "자료 없음" if record.sleep_efficiency is None else f"{record.sleep_efficiency:.0f}%"),
            ("걸음수", "자료 없음" if record.steps is None else f"{record.steps:,.0f} step"),
            ("활동시간", "자료 없음" if record.activity_minutes is None else f"{record.activity_minutes:.0f} min"),
            ("좌식시간", "자료 없음" if record.sedentary_minutes is None else f"{record.sedentary_minutes:.0f} min"),
            ("소모 칼로리", "자료 없음" if record.calories_burned is None else f"{record.calories_burned:,.0f} kcal"),
            ("피부온도 변화", "자료 없음" if record.skin_temp_deviation is None else f"{record.skin_temp_deviation:.2f}℃"),
            ("자기보고", record.self_report or "자료 없음"),
        ]
        text = "\n".join(f"{name:<16} {value}" for name, value in items)
        self.dashboard_summary.config(state="normal")
        self.dashboard_summary.delete("1.0", "end")
        self.dashboard_summary.insert("1.0", text)
        self.dashboard_summary.config(state="disabled")

    def refresh_tree(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)

        for record in self.records:
            sleep_text = (
                ""
                if record.sleep_duration is None
                else f"{record.sleep_duration:.2f}h"
            )
            efficiency_text = (
                ""
                if record.sleep_efficiency is None
                else f"{record.sleep_efficiency:.0f}%"
            )
            self.tree.insert(
                "",
                "end",
                values=(
                    record.date,
                    "" if record.bpm is None else f"{record.bpm:.0f}",
                    "" if record.hrv is None else f"{record.hrv:.0f}",
                    sleep_text,
                    efficiency_text,
                    "" if record.steps is None else f"{record.steps:.0f}",
                    "" if record.activity_minutes is None else f"{record.activity_minutes:.0f}분",
                    record.self_report or "",
                ),
            )

    def on_tree_select(self, _event=None) -> None:
        selection = self.tree.selection()
        if not selection:
            return
        values = self.tree.item(selection[0], "values")
        if not values:
            return
        date_text = str(values[0])
        valid_dates = set(self.date_combo["values"])
        if date_text in valid_dates:
            self.selected_date.set(date_text)

    def on_date_selected(self, _event=None) -> None:
        date_text = self.selected_date.get()
        for item in self.tree.get_children():
            values = self.tree.item(item, "values")
            if values and str(values[0]) == date_text:
                self.tree.selection_set(item)
                self.tree.see(item)
                break

    def get_selected_pair(self) -> Tuple[DailyRecord, DailyRecord]:
        if len(self.records) < 2:
            raise ValueError("먼저 엑셀 파일을 불러오세요.")

        date_text = self.selected_date.get().strip()
        index = next(
            (i for i, record in enumerate(self.records) if record.date == date_text),
            None,
        )
        if index is None:
            raise ValueError("분석할 날짜를 선택하세요.")
        if index == 0:
            raise ValueError("첫 번째 날짜는 이전 데이터가 없어 분석할 수 없습니다.")

        return self.records[index - 1], self.records[index]

    def calculate_selected(self) -> None:
        try:
            self.set_task_progress(10, "분석할 날짜 확인 중...")
            previous, current = self.get_selected_pair()

            self.set_task_progress(35, "생체신호 변화율 계산 중...")
            result = analyze(self.person_name.get(), previous, current)

            self.set_task_progress(65, "점수와 위험도 정리 중...")
            self.last_result = result
            self.last_report = self.build_basic_report(result)

            self.set_task_progress(85, "결과 화면 구성 중...")
            self.show_score_result(result)

            self.debate_text.delete("1.0", "end")
            self.final_text.delete("1.0", "end")
            self.final_text.insert("1.0", self.last_report)
            self.report_preview.delete("1.0", "end")
            self.report_preview.insert("1.0", self.last_report)

            self.status.set(
                f"{previous.date} → {current.date} 변화량 분석 완료"
            )
            self.set_task_progress(100, "변화량 분석 완료")
        except Exception as exc:
            self.set_task_progress(0, "분석 실패")
            messagebox.showerror("분석 오류", str(exc))

    def show_score_result(self, result: AnalysisResult) -> None:
        lines = [
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━",
            f"이름: {result.person_name}",
            f"비교 날짜: {result.previous_date} → {result.current_date}",
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━",
            "",
            f"스트레스 변화 지수     {result.stress_change_score}점",
            "",
            f"정서 부담 변화 지수    {result.mood_change_score}점",
            "",
            f"수면건강 변화 점수     {result.sleep_health_change_score}점",
            "",
            f"데이터 완성도          {result.data_completeness}%",
            "",
            "수면건강 변화 점수:",
            "- 50점: 전날과 비슷함",
            "- 50점 초과: 수면 지표가 개선됨",
            "- 50점 미만: 수면 지표가 악화됨",
            "",
            "[항목별 변화율]",
        ]

        for field, value in result.changes.items():
            if field == "self_report":
                continue
            if value is None:
                change_text = "자료 없음"
            elif field == "skin_temp_deviation":
                change_text = f"{value:.2f}℃"
            else:
                change_text = f"{value:+.2f}%"

            lines.append(
                f"- {DISPLAY_NAMES[field]}: {change_text}"
            )

        lines.extend([
            "",
            "[자기보고 변화]",
            f"- 전날: {result.previous_record.self_report or '자료 없음'}",
            f"- 오늘: {result.current_record.self_report or '자료 없음'}",
            "",
            "[항목별 악화 위험도]",
            "0에 가까울수록 악화 변화가 작고, 1에 가까울수록 큽니다.",
        ])

        for field, value in result.risks.items():
            name = DISPLAY_NAMES.get(field, "자기보고")
            lines.append(
                f"- {name}: {'자료 없음' if value is None else f'{value:.3f}'}"
            )

        self.score_text.delete("1.0", "end")
        self.score_text.insert("1.0", "\n".join(lines))

        self.metric_vars["stress"].set(f"{result.stress_change_score:.1f}")
        self.metric_vars["mood"].set(f"{result.mood_change_score:.1f}")
        self.metric_vars["sleep"].set(f"{result.sleep_health_change_score:.1f}")
        self.metric_vars["complete"].set(f"{result.data_completeness:.0f}%")
        self.show_page("results")


    def get_available_ais(self) -> List[Tuple[str, str, str]]:
        """
        API 키가 입력된 AI만 실행 목록에 넣는다.
        반환 형식: (AI 이름, API 키, 모델명)
        """
        candidates = [
            (
                "GPT",
                self.openai_key.get().strip(),
                self.openai_model.get().strip(),
            ),
            (
                "Gemini",
                self.gemini_key.get().strip(),
                self.gemini_model.get().strip(),
            ),
            (
                "Claude",
                self.claude_key.get().strip(),
                self.claude_model.get().strip(),
            ),
        ]

        available: List[Tuple[str, str, str]] = []

        for name, api_key, model in candidates:
            if not api_key:
                continue
            if not model:
                raise ValueError(f"{name} API 키를 입력했다면 모델명도 입력해야 합니다.")
            available.append((name, api_key, model))

        if not available:
            raise ValueError(
                "GPT, Gemini, Claude 중 최소 한 개의 API 키를 입력하세요."
            )

        return available

    def call_selected_ai(
        self,
        ai_name: str,
        api_key: str,
        model: str,
        prompt: str,
    ) -> str:
        if ai_name == "GPT":
            return call_openai(api_key, model, prompt)
        if ai_name == "Gemini":
            return call_gemini(api_key, model, prompt)
        if ai_name == "Claude":
            return call_claude(api_key, model, prompt)
        raise ValueError(f"지원하지 않는 AI입니다: {ai_name}")

    def test_apis(self) -> None:
        try:
            available_ais = self.get_available_ais()
        except Exception as exc:
            messagebox.showerror("API 설정 오류", str(exc))
            return

        names = ", ".join(name for name, _, _ in available_ais)
        self.status.set(f"{names} API 연결 시험 중...")

        threading.Thread(
            target=self._test_api_worker,
            args=(available_ais,),
            daemon=True,
        ).start()

    def _test_api_worker(
        self,
        available_ais: List[Tuple[str, str, str]],
    ) -> None:
        results = []

        for name, api_key, model in available_ais:
            try:
                response = self.call_selected_ai(
                    name,
                    api_key,
                    model,
                    f"연결 시험입니다. {name} 연결 성공이라고만 답하세요.",
                )
                results.append(f"[성공] {name}: {response[:100]}")
            except Exception as exc:
                results.append(f"[실패] {name}: {exc}")

        text = "\n\n".join(results)
        self.after(0, lambda: self._finish_api_test(text))

    def _finish_api_test(self, text: str) -> None:
        self.status.set("입력된 API 연결 시험 완료")
        messagebox.showinfo("API 연결 시험 결과", text)

    def start_ai_collaboration(self) -> None:
        try:
            available_ais = self.get_available_ais()
            previous, current = self.get_selected_pair()
            result = analyze(self.person_name.get(), previous, current)
            self.last_result = result
            self.show_score_result(result)
        except Exception as exc:
            messagebox.showerror("실행 준비 오류", str(exc))
            return

        ai_names = " → ".join(name for name, _, _ in available_ais)

        self.last_solution = ""

        self.debate_text.delete("1.0", "end")
        self.debate_text.insert(
            "1.0",
            f"{ai_names} 분석을 시작합니다.\n"
            f"사용 AI 수: {len(available_ais)}개\n"
            "API 사용량과 비용이 발생할 수 있습니다.\n\n",
        )
        self.notebook.select(self.debate_text)
        self.status.set(f"{len(available_ais)}개 AI 분석 시작")
        self.set_task_progress(3, f"{len(available_ais)}개 AI 분석 준비 완료")

        threading.Thread(
            target=self._ai_worker,
            args=(result, available_ais),
            daemon=True,
        ).start()

    def _ai_worker(
        self,
        result: AnalysisResult,
        available_ais: List[Tuple[str, str, str]],
    ) -> None:
        try:
            context = result_context(result)
            ai_count = len(available_ais)

            if ai_count == 1:
                name, api_key, model = available_ais[0]

                self._progress(f"1/1 {name} 단독 분석 중...", 55)
                final_report = self.call_selected_ai(
                    name,
                    api_key,
                    model,
                    "대상 사용자는 청소년이다. 답변은 중학생·고등학생이 이해할 수 있는 쉬운 한국어로 작성하고, 학교생활·공부·친구관계·수면·스마트폰 사용·가벼운 운동처럼 청소년이 실제로 조절할 수 있는 생활요인을 중심으로 제안하라. 비용이 많이 들거나 혼자 실행하기 어려운 방법은 피하고, 하루 안에 실천할 수 있는 구체적인 행동을 우선 제시하라. 의료 진단이나 치료 지시를 하지 말고, 위험하거나 심각한 상태가 의심될 때는 보호자·담임교사·상담교사·보건교사 등 믿을 수 있는 성인에게 도움을 요청하도록 안내하라. 아래 계산 결과를 바탕으로 최종 사용자 보고서를 작성하라. "
                    "점수 요약, 중요한 변화 요인, 자기보고와 생체신호의 관계, "
                    "오늘 실천할 수 있는 생활관리 방법 3~5개, 데이터 한계와 "
                    "의료 진단이 아니라는 주의문을 포함하라. "
                    "자료에 없는 원인은 사실처럼 단정하지 마라.\n\n"
                    + context,
                )

                self.last_solution = final_report

                debate = (
                    f"[{name} 단독 분석]\n"
                    + final_report
                )

            elif ai_count == 2:
                first_name, first_key, first_model = available_ais[0]
                second_name, second_key, second_model = available_ais[1]

                self._progress(f"1/3 {first_name} 1차 분석 중...", 25)
                first_analysis = self.call_selected_ai(
                    first_name,
                    first_key,
                    first_model,
                    "대상 사용자는 청소년이다. 답변은 중학생·고등학생이 이해할 수 있는 쉬운 한국어로 작성하고, 학교생활·공부·친구관계·수면·스마트폰 사용·가벼운 운동처럼 청소년이 실제로 조절할 수 있는 생활요인을 중심으로 제안하라. 비용이 많이 들거나 혼자 실행하기 어려운 방법은 피하고, 하루 안에 실천할 수 있는 구체적인 행동을 우선 제시하라. 의료 진단이나 치료 지시를 하지 말고, 위험하거나 심각한 상태가 의심될 때는 보호자·담임교사·상담교사·보건교사 등 믿을 수 있는 성인에게 도움을 요청하도록 안내하라. 아래 계산 결과만 근거로 중요한 변화 요인 2~4개를 분석하라. "
                    "수치와 자기보고가 일치하는지도 살펴라. "
                    "질병을 진단하지 말고 자료에 없는 원인을 만들지 마라.\n\n"
                    + context,
                )

                self._progress(f"2/3 {second_name} 검토·솔루션 작성 중...", 55)
                second_review = self.call_selected_ai(
                    second_name,
                    second_key,
                    second_model,
                    f"대상 사용자는 청소년이다. 답변은 중학생·고등학생이 이해할 수 있는 쉬운 한국어로 작성하고, 학교생활·공부·친구관계·수면·스마트폰 사용·가벼운 운동처럼 청소년이 실제로 조절할 수 있는 생활요인을 중심으로 제안하라. 비용이 많이 들거나 혼자 실행하기 어려운 방법은 피하고, 하루 안에 실천할 수 있는 구체적인 행동을 우선 제시하라. 의료 진단이나 치료 지시를 하지 말고, 위험하거나 심각한 상태가 의심될 때는 보호자·담임교사·상담교사·보건교사 등 믿을 수 있는 성인에게 도움을 요청하도록 안내하라. 아래 계산 결과와 {first_name}의 분석을 검토하라. "
                    "타당한 부분, 빠진 지표, 과도한 단정을 구분하고 "
                    "실천 가능한 생활관리 방법 3~5개를 제안하라. "
                    "의료 진단이나 치료 지시는 하지 마라.\n\n"
                    + context
                    + f"\n\n[{first_name} 1차 분석]\n"
                    + first_analysis,
                )

                self._progress(f"3/3 {first_name} 최종 통합 중...", 85)
                final_report = self.call_selected_ai(
                    first_name,
                    first_key,
                    first_model,
                    f"대상 사용자는 청소년이다. 답변은 중학생·고등학생이 이해할 수 있는 쉬운 한국어로 작성하고, 학교생활·공부·친구관계·수면·스마트폰 사용·가벼운 운동처럼 청소년이 실제로 조절할 수 있는 생활요인을 중심으로 제안하라. 비용이 많이 들거나 혼자 실행하기 어려운 방법은 피하고, 하루 안에 실천할 수 있는 구체적인 행동을 우선 제시하라. 의료 진단이나 치료 지시를 하지 말고, 위험하거나 심각한 상태가 의심될 때는 보호자·담임교사·상담교사·보건교사 등 믿을 수 있는 성인에게 도움을 요청하도록 안내하라. 아래 계산 결과와 {first_name}, {second_name}의 의견을 통합해 "
                    "최종 사용자 보고서를 작성하라. "
                    "점수 요약, 두 AI의 의견 차이, 합의된 변화 요인, "
                    "우선순위 생활관리 방법, 데이터 한계와 주의문을 포함하라.\n\n"
                    + context
                    + f"\n\n[{first_name} 1차 분석]\n"
                    + first_analysis
                    + f"\n\n[{second_name} 검토·솔루션]\n"
                    + second_review,
                )

                self.last_solution = second_review

                debate = (
                    f"[{first_name} 1차 분석]\n"
                    + first_analysis
                    + f"\n\n[{second_name} 검토·솔루션]\n"
                    + second_review
                    + f"\n\n[{first_name} 최종 통합]\n"
                    + final_report
                )

            else:
                first_name, first_key, first_model = available_ais[0]
                second_name, second_key, second_model = available_ais[1]
                third_name, third_key, third_model = available_ais[2]

                self._progress(f"1/6 {first_name} 1차 분석 중...", 15)
                first_analysis = self.call_selected_ai(
                    first_name,
                    first_key,
                    first_model,
                    "대상 사용자는 청소년이다. 답변은 중학생·고등학생이 이해할 수 있는 쉬운 한국어로 작성하고, 학교생활·공부·친구관계·수면·스마트폰 사용·가벼운 운동처럼 청소년이 실제로 조절할 수 있는 생활요인을 중심으로 제안하라. 비용이 많이 들거나 혼자 실행하기 어려운 방법은 피하고, 하루 안에 실천할 수 있는 구체적인 행동을 우선 제시하라. 의료 진단이나 치료 지시를 하지 말고, 위험하거나 심각한 상태가 의심될 때는 보호자·담임교사·상담교사·보건교사 등 믿을 수 있는 성인에게 도움을 요청하도록 안내하라. 아래 계산 결과만 근거로 중요한 변화 요인 2~4개를 설명하라. "
                    "수치와 자기보고가 일치하는지도 살펴라. "
                    "질병을 진단하지 말고 자료에 없는 원인은 만들지 마라.\n\n"
                    + context,
                )

                self._progress(f"2/6 {second_name} 반박·보완 중...", 30)
                second_critique = self.call_selected_ai(
                    second_name,
                    second_key,
                    second_model,
                    f"대상 사용자는 청소년이다. 답변은 중학생·고등학생이 이해할 수 있는 쉬운 한국어로 작성하고, 학교생활·공부·친구관계·수면·스마트폰 사용·가벼운 운동처럼 청소년이 실제로 조절할 수 있는 생활요인을 중심으로 제안하라. 비용이 많이 들거나 혼자 실행하기 어려운 방법은 피하고, 하루 안에 실천할 수 있는 구체적인 행동을 우선 제시하라. 의료 진단이나 치료 지시를 하지 말고, 위험하거나 심각한 상태가 의심될 때는 보호자·담임교사·상담교사·보건교사 등 믿을 수 있는 성인에게 도움을 요청하도록 안내하라. 아래 계산 결과와 {first_name} 분석을 검토하라. "
                    "놓친 지표, 과도한 단정, 다른 해석을 제시하라. "
                    "타당한 부분은 인정하라.\n\n"
                    + context
                    + f"\n\n[{first_name} 분석]\n"
                    + first_analysis,
                )

                self._progress(f"3/6 {third_name} 판정 중...", 45)
                third_judgement = self.call_selected_ai(
                    third_name,
                    third_key,
                    third_model,
                    f"대상 사용자는 청소년이다. 답변은 중학생·고등학생이 이해할 수 있는 쉬운 한국어로 작성하고, 학교생활·공부·친구관계·수면·스마트폰 사용·가벼운 운동처럼 청소년이 실제로 조절할 수 있는 생활요인을 중심으로 제안하라. 비용이 많이 들거나 혼자 실행하기 어려운 방법은 피하고, 하루 안에 실천할 수 있는 구체적인 행동을 우선 제시하라. 의료 진단이나 치료 지시를 하지 말고, 위험하거나 심각한 상태가 의심될 때는 보호자·담임교사·상담교사·보건교사 등 믿을 수 있는 성인에게 도움을 요청하도록 안내하라. {first_name}과 {second_name} 의견을 계산 결과와 대조하라. "
                    "각 핵심 주장에 채택, 일부 채택, 기각을 표시하고 "
                    "합의 가능한 변화 요인을 우선순위로 정리하라.\n\n"
                    + context
                    + f"\n\n[{first_name}]\n"
                    + first_analysis
                    + f"\n\n[{second_name}]\n"
                    + second_critique,
                )

                self._progress(f"4/6 {first_name} 수정 분석 중...", 60)
                revised_analysis = self.call_selected_ai(
                    first_name,
                    first_key,
                    first_model,
                    f"대상 사용자는 청소년이다. 답변은 중학생·고등학생이 이해할 수 있는 쉬운 한국어로 작성하고, 학교생활·공부·친구관계·수면·스마트폰 사용·가벼운 운동처럼 청소년이 실제로 조절할 수 있는 생활요인을 중심으로 제안하라. 비용이 많이 들거나 혼자 실행하기 어려운 방법은 피하고, 하루 안에 실천할 수 있는 구체적인 행동을 우선 제시하라. 의료 진단이나 치료 지시를 하지 말고, 위험하거나 심각한 상태가 의심될 때는 보호자·담임교사·상담교사·보건교사 등 믿을 수 있는 성인에게 도움을 요청하도록 안내하라. {second_name}의 검토와 {third_name}의 판정을 반영해 분석을 수정하라. "
                    "각 원인의 데이터 근거를 표시하고 불확실한 내용은 가능성으로 표현하라.\n\n"
                    + context
                    + f"\n\n[{first_name} 최초]\n"
                    + first_analysis
                    + f"\n\n[{second_name}]\n"
                    + second_critique
                    + f"\n\n[{third_name}]\n"
                    + third_judgement,
                )

                self._progress(f"5/6 {second_name} 솔루션 작성 중...", 75)
                solution = self.call_selected_ai(
                    second_name,
                    second_key,
                    second_model,
                    "대상 사용자는 청소년이다. 답변은 중학생·고등학생이 이해할 수 있는 쉬운 한국어로 작성하고, 학교생활·공부·친구관계·수면·스마트폰 사용·가벼운 운동처럼 청소년이 실제로 조절할 수 있는 생활요인을 중심으로 제안하라. 비용이 많이 들거나 혼자 실행하기 어려운 방법은 피하고, 하루 안에 실천할 수 있는 구체적인 행동을 우선 제시하라. 의료 진단이나 치료 지시를 하지 말고, 위험하거나 심각한 상태가 의심될 때는 보호자·담임교사·상담교사·보건교사 등 믿을 수 있는 성인에게 도움을 요청하도록 안내하라. 아래 수정 분석을 바탕으로 오늘 실천할 수 있는 생활관리 방법을 "
                    "우선순위대로 3~5개 제안하라. 각 방법의 데이터 근거를 표시하고 "
                    "약물이나 치료 지시는 하지 마라.\n\n"
                    + context
                    + "\n\n[수정 분석]\n"
                    + revised_analysis,
                )

                self._progress(f"6/6 {third_name} 안전 검토 중...", 90)
                safety = self.call_selected_ai(
                    third_name,
                    third_key,
                    third_model,
                    "대상 사용자는 청소년이다. 답변은 중학생·고등학생이 이해할 수 있는 쉬운 한국어로 작성하고, 학교생활·공부·친구관계·수면·스마트폰 사용·가벼운 운동처럼 청소년이 실제로 조절할 수 있는 생활요인을 중심으로 제안하라. 비용이 많이 들거나 혼자 실행하기 어려운 방법은 피하고, 하루 안에 실천할 수 있는 구체적인 행동을 우선 제시하라. 의료 진단이나 치료 지시를 하지 말고, 위험하거나 심각한 상태가 의심될 때는 보호자·담임교사·상담교사·보건교사 등 믿을 수 있는 성인에게 도움을 요청하도록 안내하라. 아래 분석과 솔루션에서 진단 표현, 데이터에 없는 원인, "
                    "위험하거나 비현실적인 권고가 있는지 검토하고 수정안을 제시하라.\n\n"
                    + context
                    + "\n\n[분석]\n"
                    + revised_analysis
                    + "\n\n[솔루션]\n"
                    + solution,
                )

                final_report = self.call_selected_ai(
                    first_name,
                    first_key,
                    first_model,
                    "대상 사용자는 청소년이다. 답변은 중학생·고등학생이 이해할 수 있는 쉬운 한국어로 작성하고, 학교생활·공부·친구관계·수면·스마트폰 사용·가벼운 운동처럼 청소년이 실제로 조절할 수 있는 생활요인을 중심으로 제안하라. 비용이 많이 들거나 혼자 실행하기 어려운 방법은 피하고, 하루 안에 실천할 수 있는 구체적인 행동을 우선 제시하라. 의료 진단이나 치료 지시를 하지 말고, 위험하거나 심각한 상태가 의심될 때는 보호자·담임교사·상담교사·보건교사 등 믿을 수 있는 성인에게 도움을 요청하도록 안내하라. 아래 모든 내용을 통합해 최종 사용자 보고서를 작성하라. "
                    "점수 요약, AI 의견 차이, 합의된 변화 요인, 우선순위 솔루션, "
                    "데이터 한계와 의료 진단이 아니라는 주의문을 포함하라.\n\n"
                    + context
                    + f"\n\n[{first_name} 최초]\n"
                    + first_analysis
                    + f"\n\n[{second_name} 검토]\n"
                    + second_critique
                    + f"\n\n[{third_name} 판정]\n"
                    + third_judgement
                    + f"\n\n[{first_name} 수정]\n"
                    + revised_analysis
                    + f"\n\n[{second_name} 솔루션]\n"
                    + solution
                    + f"\n\n[{third_name} 안전 검토]\n"
                    + safety,
                )

                self.last_solution = solution

                debate = (
                    f"[{first_name} 최초 분석]\n"
                    + first_analysis
                    + f"\n\n[{second_name} 반박·보완]\n"
                    + second_critique
                    + f"\n\n[{third_name} 판정]\n"
                    + third_judgement
                    + f"\n\n[{first_name} 수정 분석]\n"
                    + revised_analysis
                    + f"\n\n[{second_name} 솔루션]\n"
                    + solution
                    + f"\n\n[{third_name} 안전 검토]\n"
                    + safety
                )

            self.last_report = final_report
            self.after(
                0,
                lambda: self._display_ai_result(debate, final_report),
            )

        except Exception as exc:
            self.after(
                0,
                lambda: messagebox.showerror("AI 분석 오류", str(exc)),
            )
            self.after(0, lambda: self.status.set("AI 분석 실패"))
            self.after(0, lambda: self.set_task_progress(0, "AI 분석 실패"))

    def _progress(self, message: str, value: Optional[float] = None) -> None:
        self.after(0, lambda: self._append_progress(message, value))

    def _append_progress(
        self,
        message: str,
        value: Optional[float] = None,
    ) -> None:
        self.status.set(message)
        if value is not None:
            self.set_task_progress(value, message)
        else:
            self.task_progress_text.set(message)
        self.debate_text.insert("end", message + "\n")
        self.debate_text.see("end")

    def _display_ai_result(self, debate: str, final_report: str) -> None:
        self.debate_text.delete("1.0", "end")
        self.debate_text.insert("1.0", debate)

        self.final_text.delete("1.0", "end")
        self.final_text.insert("1.0", final_report)

        self.notebook.select(self.final_text)
        self.report_preview.delete("1.0", "end")
        self.report_preview.insert("1.0", final_report)
        self.status.set("입력된 AI 분석 및 최종 보고서 완료")
        self.set_task_progress(100, "AI 분석 및 최종 보고서 완료")
        self.show_page("report")

    def build_basic_report(self, result: AnalysisResult) -> str:
        lines = [
            "=" * 68,
            "애플워치 생체신호 변화 기반 정신건강 모니터링 보고서",
            "=" * 68,
            f"이름: {result.person_name}",
            f"비교 날짜: {result.previous_date} → {result.current_date}",
            "",
            "[점수]",
            f"- 스트레스 변화 지수: {result.stress_change_score}점",
            f"- 정서 부담 변화 지수: {result.mood_change_score}점",
            f"- 수면건강 변화 점수: {result.sleep_health_change_score}점",
            f"- 데이터 완성도: {result.data_completeness}%",
            "",
            "[주요 변화]",
        ]

        sorted_changes = sorted(
            [
                (field, value)
                for field, value in result.changes.items()
                if value is not None
            ],
            key=lambda item: abs(item[1]),
            reverse=True,
        )

        for field, value in sorted_changes:
            if field == "skin_temp_deviation":
                lines.append(f"- {DISPLAY_NAMES[field]}: {value:.2f}℃")
            else:
                lines.append(f"- {DISPLAY_NAMES[field]}: {value:+.2f}%")

        lines.extend([
            "",
            "[자기보고]",
            f"- 전날: {result.previous_record.self_report or '자료 없음'}",
            f"- 오늘: {result.current_record.self_report or '자료 없음'}",
            "",
            "[주의]",
            "본 결과는 전날 대비 생체신호 변화량을 계산한 연구용 참고 자료입니다.",
            "질환이나 정신건강 상태를 진단하는 결과가 아닙니다.",
        ])
        return "\n".join(lines)

    def save_solution(self) -> None:
        if not self.last_solution:
            messagebox.showwarning(
                "솔루션 없음",
                "먼저 AI 분석을 실행해 솔루션을 생성하세요.",
            )
            return

        date_text = self.selected_date.get() or "result"
        person_text = self.person_name.get().strip() or "user"
        initial_name = f"AURA_solution_{person_text}_{date_text}.txt"

        path = filedialog.asksaveasfilename(
            title="AI 솔루션 다운로드",
            initialfile=initial_name,
            defaultextension=".txt",
            filetypes=[("텍스트 파일", "*.txt")],
        )
        if not path:
            return

        solution_text = (
            "=" * 68
            + "\nAURA 청소년 맞춤 AI 생활관리 솔루션\n"
            + "=" * 68
            + f"\n이름: {person_text}"
            + f"\n분석 날짜: {date_text}"
            + "\n\n"
            + self.last_solution
            + "\n\n[주의]\n"
            + "본 솔루션은 청소년의 생체신호 변화량을 바탕으로 생성한 연구용 생활관리 제안입니다.\n"
            + "의료 진단이나 치료 지시가 아닙니다."
        )

        Path(path).write_text(solution_text, encoding="utf-8")
        messagebox.showinfo("저장 완료", "AI 솔루션을 텍스트 파일로 다운로드했습니다.")

    def save_report(self) -> None:
        if not self.last_report:
            messagebox.showwarning(
                "보고서 없음",
                "먼저 변화량 분석 또는 AI 협업을 실행하세요.",
            )
            return

        initial_name = (
            f"watch_health_report_{self.selected_date.get() or 'result'}.txt"
        )
        path = filedialog.asksaveasfilename(
            title="보고서 다운로드",
            initialfile=initial_name,
            defaultextension=".txt",
            filetypes=[("텍스트 파일", "*.txt")],
        )
        if not path:
            return

        Path(path).write_text(self.last_report, encoding="utf-8")
        messagebox.showinfo("저장 완료", "보고서를 텍스트 파일로 다운로드했습니다.")


def main() -> None:
    app = WatchHealthApp()
    app.mainloop()


if __name__ == "__main__":
    main()