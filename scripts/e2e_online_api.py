from __future__ import annotations

import argparse
import base64
import json
import sys
from pathlib import Path

import requests


DEFAULT_API = "https://exam-format-api-142975838924.asia-east1.run.app"
# 後端只接受正式網站來源的 POST，測試時要帶上同樣的 Origin。
HEADERS = {"Origin": "https://cagoooo.github.io"}


def pick_sample(source_dir: Path) -> Path:
    files = sorted(source_dir.glob("*.docx"))
    if not files:
        raise FileNotFoundError(f"找不到測試 DOCX：{source_dir}")
    for file in files:
        if "b4" in file.name.lower():
            return file
    return files[0]


def main() -> int:
    parser = argparse.ArgumentParser(description="線上 API 端到端測試")
    parser.add_argument("--api", default=DEFAULT_API)
    parser.add_argument("--source-dir", default="H:/Word")
    parser.add_argument("--sample")
    args = parser.parse_args()

    api = args.api.rstrip("/")
    sample = Path(args.sample) if args.sample else pick_sample(Path(args.source_dir))

    health = requests.get(f"{api}/version.json", timeout=30)
    health.raise_for_status()

    with sample.open("rb") as file:
        analyze = requests.post(
            f"{api}/api/analyze",
            files={"file": (sample.name, file, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
            headers=HEADERS,
            timeout=120,
        )
    analyze.raise_for_status()
    analyze_json = analyze.json()
    if not analyze_json.get("ok"):
        raise RuntimeError(f"分析失敗：{analyze_json}")

    with sample.open("rb") as file:
        convert = requests.post(
            f"{api}/api/convert",
            data={"profile": "b4-horizontal", "target_pages": "2", "subject": "國語", "teacher": "阿凱老師"},
            files={"file": (sample.name, file, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
            headers=HEADERS,
            timeout=300,
        )
    convert.raise_for_status()
    convert_json = convert.json()
    if not convert_json.get("ok"):
        raise RuntimeError(f"轉換失敗：{convert_json}")
    inline = convert_json.get("files")
    if inline:
        # 新版：DOCX / PDF / 頁面預覽直接放在回應裡（base64），伺服器不留檔。
        docx = base64.b64decode(inline["docx"]["data"])
        if not docx.startswith(b"PK") or len(docx) < 1024:
            raise RuntimeError("回應中的 DOCX 不正確")
        pdf = base64.b64decode((inline.get("pdf") or {}).get("data", ""))
        if not pdf.startswith(b"%PDF"):
            raise RuntimeError("回應中的 PDF 不正確")
        if not inline.get("pages"):
            raise RuntimeError("回應中缺少頁面預覽圖")
    else:
        for key in ("download", "pdf"):
            url = convert_json.get(key)
            if not url:
                raise RuntimeError(f"缺少 {key} 下載連結：{convert_json}")
            res = requests.get(f"{api}{url}", timeout=120)
            res.raise_for_status()
            if len(res.content) < 1024:
                raise RuntimeError(f"{key} 檔案太小，可能輸出失敗")

    print(json.dumps({
        "ok": True,
        "sample": sample.name,
        "blocks": analyze_json.get("blocks"),
        "pdf_pages": convert_json.get("pdf_pages"),
        "job_id": convert_json.get("job_id"),
        "inline_files": bool(inline),
        "preview_pages": len((inline or {}).get("pages", [])),
        "elapsed_seconds": convert_json.get("elapsed_seconds"),
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
