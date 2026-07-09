"""회의 메모 → AI 정리 → Word 회의 결과 보고서 생성 (Streamlit)"""

from __future__ import annotations

import io
import json
from datetime import date
from pathlib import Path

import google.generativeai as genai
import streamlit as st
from docxtpl import DocxTemplate

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_PATH = BASE_DIR / "회의 결과 보고서 템플릿.docx"

REPORT_FIELDS = [
    ("date", "일시"),
    ("location", "회의 장소"),
    ("attendees", "참석자"),
    ("reporter", "보고자"),
    ("title", "회의명"),
    ("agenda", "회의 안건"),
    ("content", "회의 내용"),
    ("tasks", "향후 업무 계획"),
    ("references", "참고 자료"),
]

SYSTEM_PROMPT = """당신은 회의 메모를 공식 회의 결과 보고서 형식으로 정리하는 전문 비서입니다.
입력된 회의 메모(대화체)를 분석하여 아래 JSON 형식으로만 응답하세요.

## 정리 규칙
1. 대화체를 그대로 복사하지 말고, 개조식 보고서 말투로 정리합니다.
2. 회의에서 나온 주요 논의와 결정사항이 빠짐없이 반영되어야 합니다.
3. "content"(회의 내용):
   - 내용에 맞는 소제목 2~3개로 나눕니다.
   - 각 소제목은 "■ "로 시작합니다.
   - 소제목 아래는 "- "로 시작하는 짧은 개조식 문장으로 작성합니다.
   - 소제목 사이는 빈 줄(\\n\\n)로 구분합니다.
4. "tasks"(향후 업무 계획):
   - "반영", "확정", "정리" 등 실행 의미가 있는 문장을 빠짐없이 포함합니다.
   - 담당자·마감일이 있으면 함께 표시합니다.
   - 담당자가 불명확하면 "김팀장/전체"처럼 표시합니다.
   - 같은 담당자는 이름을 한 번만 적고, 아래에 "- " 리스트로 묶습니다.
   - 담당자 그룹 사이는 빈 줄로 구분합니다.
5. "references"(참고 자료): 메모에 참고 자료가 없으면 "없음"으로 표시합니다.
6. "date"(일시): 메모에 날짜가 없으면 오늘 날짜({today})를 사용합니다. 형식: "YYYY년 M월 D일"
7. 메모에 없는 항목은 맥락상 추론 가능한 범위에서 간결히 작성하고, 전혀 알 수 없으면 "미정"으로 표시합니다.

## JSON 스키마 (키 이름을 정확히 사용)
{{
  "date": "일시",
  "location": "회의 장소",
  "attendees": "참석자 (쉼표로 구분)",
  "reporter": "보고자",
  "title": "회의명",
  "agenda": "회의 안건",
  "content": "회의 내용 (■ 소제목, - 개조식)",
  "tasks": "향후 업무 계획 (담당자별 그룹)",
  "references": "참고 자료 또는 없음"
}}
"""


def get_today_korean() -> str:
    today = date.today()
    return f"{today.year}년 {today.month}월 {today.day}일"


def configure_gemini() -> genai.GenerativeModel:
    api_key = st.secrets.get("GEMINI_API_KEY")
    if not api_key:
        st.error(
            "Gemini API 키가 설정되지 않았습니다. "
            "`.streamlit/secrets.toml` 파일에 `GEMINI_API_KEY`를 추가해 주세요."
        )
        st.stop()
    genai.configure(api_key=api_key)
    model_name = st.secrets.get("GEMINI_MODEL", "gemini-2.5-flash")
    return genai.GenerativeModel(model_name)


def normalize_field_value(value: object) -> str:
    """AI가 리스트·딕셔너리로 반환한 값을 보고서용 문자열로 변환합니다."""
    if value is None:
        return ""
    if isinstance(value, list):
        if value and isinstance(value[0], dict):
            return format_tasks(value)
        return ", ".join(str(item) for item in value)
    if isinstance(value, dict):
        return format_tasks([value])
    return str(value).strip()


def format_tasks(items: list) -> str:
    """향후 업무 계획을 담당자별 그룹 문자열로 변환합니다."""
    groups: dict[str, list[str]] = {}
    for item in items:
        if not isinstance(item, dict):
            continue
        assignee = item.get("담당자") or item.get("assignee") or "미정"
        action = item.get("실행 내용") or item.get("task") or item.get("내용") or ""
        deadline = item.get("마감일") or item.get("deadline") or ""
        line = f"- {action}"
        if deadline:
            line += f" (마감: {deadline})"
        groups.setdefault(str(assignee), []).append(line)

    blocks = []
    for assignee, lines in groups.items():
        blocks.append(assignee + "\n" + "\n".join(lines))
    return "\n\n".join(blocks)


def summarize_meeting_memo(memo: str) -> dict[str, str]:
    model = configure_gemini()
    prompt = SYSTEM_PROMPT.format(today=get_today_korean()) + f"\n\n## 회의 메모\n{memo}"

    response = model.generate_content(
        prompt,
        generation_config=genai.GenerationConfig(
            response_mime_type="application/json",
            temperature=0.3,
        ),
    )

    try:
        data = json.loads(response.text)
    except json.JSONDecodeError as exc:
        raise ValueError(f"AI 응답을 JSON으로 파싱할 수 없습니다: {exc}") from exc

    result: dict[str, str] = {}
    for key, _ in REPORT_FIELDS:
        result[key] = normalize_field_value(data.get(key, ""))

    if not result.get("date"):
        result["date"] = get_today_korean()
    if not result.get("references"):
        result["references"] = "없음"

    return result


def generate_docx(report: dict[str, str]) -> bytes:
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(f"템플릿 파일을 찾을 수 없습니다: {TEMPLATE_PATH}")

    doc = DocxTemplate(str(TEMPLATE_PATH))
    context = {key: report.get(key, "") for key, _ in REPORT_FIELDS}
    doc.render(context)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def init_session_state() -> None:
    if "report" not in st.session_state:
        st.session_state.report = None


def main() -> None:
    st.set_page_config(
        page_title="회의 결과 보고서 생성기",
        page_icon="📋",
        layout="wide",
    )
    init_session_state()

    st.title("📋 회의 결과 보고서 생성기")
    st.caption("회의 메모를 입력하면 AI가 보고서 형식으로 정리하고, Word 파일로 다운로드할 수 있습니다.")

    # --- 1. 회의 메모 입력 ---
    st.header("1. 회의 메모 입력")
    memo = st.text_area(
        "회의 메모 (대화 내용 그대로 붙여넣기)",
        height=280,
        placeholder="예)\n김팀장: 오늘 주간 회의 시작하겠습니다. 3층 회의실에서 진행했고, 참석자는 김팀장, 이과장, 박대리입니다.\n이과장: 이번 주 마케팅 캠페인 진행률은 80%입니다...\n...",
    )

    col1, _ = st.columns([1, 4])
    with col1:
        summarize_clicked = st.button("🤖 AI로 정리하기", type="primary", use_container_width=True)

    if summarize_clicked:
        if not memo.strip():
            st.warning("회의 메모를 입력해 주세요.")
        else:
            with st.spinner("AI가 회의록을 정리하고 있습니다..."):
                try:
                    st.session_state.report = summarize_meeting_memo(memo.strip())
                    st.success("회의록 정리가 완료되었습니다. 아래에서 내용을 확인·수정해 주세요.")
                except Exception as exc:
                    st.error(f"정리 중 오류가 발생했습니다: {exc}")

    # --- 2. 정리 결과 확인 및 수정 ---
    if st.session_state.report:
        st.header("2. 정리 결과 확인 및 수정")
        report = st.session_state.report.copy()

        col_left, col_right = st.columns(2)
        with col_left:
            report["date"] = st.text_input("일시", value=report.get("date", get_today_korean()))
            report["location"] = st.text_input("회의 장소", value=report.get("location", ""))
            report["attendees"] = st.text_input("참석자", value=report.get("attendees", ""))
            report["reporter"] = st.text_input("보고자", value=report.get("reporter", ""))
            report["title"] = st.text_input("회의명", value=report.get("title", ""))

        with col_right:
            report["agenda"] = st.text_area(
                "회의 안건",
                value=report.get("agenda", ""),
                height=120,
            )
            report["references"] = st.text_input(
                "참고 자료",
                value=report.get("references", "없음"),
            )

        report["content"] = st.text_area(
            "회의 내용 (■ 소제목, - 개조식)",
            value=report.get("content", ""),
            height=220,
            help='소제목은 "■"로 시작, 항목은 "- "로 시작, 소제목 사이는 빈 줄로 구분',
        )
        report["tasks"] = st.text_area(
            "향후 업무 계획 (담당자별 그룹)",
            value=report.get("tasks", ""),
            height=180,
            help="같은 담당자는 이름 한 번만 적고 아래에 리스트로 묶어 주세요.",
        )

        st.session_state.report = report

        # --- 3. Word 다운로드 ---
        st.header("3. Word 파일 다운로드")
        try:
            docx_bytes = generate_docx(report)
            safe_title = report.get("title", "회의결과보고서").replace("/", "-").replace("\\", "-")
            filename = f"회의결과보고서_{safe_title}.docx"

            st.download_button(
                label="📥 Word 파일 다운로드",
                data=docx_bytes,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
                use_container_width=False,
            )
        except Exception as exc:
            st.error(f"Word 파일 생성 중 오류가 발생했습니다: {exc}")


if __name__ == "__main__":
    main()
