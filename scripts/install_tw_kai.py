"""Docker 建置時安裝「全字庫正楷體」（TW-Kai）。

字型來源：國家發展委員會「全字庫」 https://www.cns11643.gov.tw/
授權：政府資料開放授權條款－第 1 版（可自由使用、需標示出處）。

伺服器沒有微軟的標楷體，LibreOffice 轉 PDF 時原本會改用香港字形的黑體；
裝上依教育部標準字形製作的全字庫正楷體後，PDF 與預覽圖會以楷書呈現。
下載檔會核對 SHA-256，內容不符就讓建置失敗，避免裝到被竄改的檔案。
"""

from __future__ import annotations

import hashlib
import http.client
import io
import sys
import time
import urllib.request
import zipfile
from pathlib import Path

URL = "https://www.cns11643.gov.tw/opendata/Fonts_Kai.zip"
SHA256 = "50fdfafabb40a382b74e7f6cf813bcd036a446b7700be0099de8372fee9c9e38"
# TW-Kai：Unicode 基本平面（一般用字＋英數）；Ext-B：第 2 平面罕用字。Plus 是 Unicode 第 15 平面的全字庫專用字，考卷用不到，不裝以減少容量。
WANTED = ("TW-Kai-98_1.ttf", "TW-Kai-Ext-B-98_1.ttf")
TARGET = Path("/usr/share/fonts/truetype/tw-kai")


def download(attempts: int = 4) -> bytes:
    """官方網站偶爾下載到一半就斷線，重試幾次，不讓整次部署失敗。"""
    req = urllib.request.Request(URL, headers={"User-Agent": "exam-format-app-build"})
    for attempt in range(1, attempts + 1):
        try:
            with urllib.request.urlopen(req, timeout=300) as res:
                return res.read()
        except (OSError, http.client.HTTPException) as exc:
            if attempt == attempts:
                raise
            print(f"第 {attempt} 次下載失敗（{type(exc).__name__}），{attempt * 10} 秒後重試", file=sys.stderr)
            time.sleep(attempt * 10)
    raise AssertionError("unreachable")


def main() -> int:
    data = download()
    digest = hashlib.sha256(data).hexdigest()
    if digest != SHA256:
        print(f"全字庫正楷體檢查碼不符：{digest}（預期 {SHA256}）。官方檔案若已更新，請重新核對後更新 SHA256。", file=sys.stderr)
        return 1
    TARGET.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        for name in WANTED:
            (TARGET / name).write_bytes(archive.read(name))
            print(f"已安裝 {TARGET / name}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
