"""회의메모.txt → AI 정리 → Word 보고서 생성 (CLI)"""

from __future__ import annotations

import json
import tomllib
from pathlib import Path

import google.generativeai as genai
from docxtpl import DocxTemplate

from app import (
    REPORT_FIELDS,
    SYSTEM_PROMPT,
    generate_docx,
    get_today_korean,
    normalize_field_value,
)

BASE_DIR = Path(__file__).resolve().parent


def load_config() -> tuple[str, str]:
    secrets_path = BASE_DIR / ".streamlit" / "secrets.toml"
    secrets = tomllib.loads(secrets_path.read_text(encoding="utf-8"))
    return secrets["GEMINI_API_KEY"], secrets.get("GEMINI_MODEL", "gemini-2.5-flash")


def summarize_memo(memo: str) -> dict[str, str]:
    api_key, model_name = load_config()
    genai.configure(api_key=api_key)
    model = genai.GenerativeModel(model_name)
    prompt = SYSTEM_PROMPT.format(today=get_today_korean()) + f"\n\n## 회의 메모\n{memo}"

    response = model.generate_content(
        prompt,
        generation_config=genai.GenerationConfig(
            response_mime_type="application/json",
            temperature=0.3,
        ),
    )
    data = json.loads(response.text)

    result: dict[str, str] = {}
    for key, _ in REPORT_FIELDS:
        result[key] = normalize_field_value(data.get(key, ""))

    if not result.get("date"):
        result["date"] = get_today_korean()
    if not result.get("references"):
        result["references"] = "없음"
    return result


def main() -> None:
    memo_path = BASE_DIR / "회의메모.txt"
    memo = memo_path.read_text(encoding="utf-8")

    print("Gemini API로 회의록 정리 중...")
    report = summarize_memo(memo)

    print("\n=== 정리 결과 ===")
    for key, label in REPORT_FIELDS:
        print(f"\n[{label}]")
        print(report.get(key, ""))

    safe_title = report.get("title", "회의결과보고서").replace("/", "-").replace("\\", "-")
    out_path = BASE_DIR / f"회의결과보고서_{safe_title}.docx"
    out_path.write_bytes(generate_docx(report))
    print(f"\n저장 완료: {out_path}")


if __name__ == "__main__":
    main()
