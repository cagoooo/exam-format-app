"""只匯出已提交的考卷後端檔案，輸出獨立暫存目錄的絕對路徑"""
from pathlib import Path
import subprocess
import tempfile

ROOT = Path(__file__).resolve().parents[1]
FILES = """
app.py
Dockerfile
requirements.txt
version.json
config/profiles.json
config/fonts/99-exam-format-tw.conf
scripts/install_tw_kai.py
static/app.js
static/feedback.js
static/manifest.webmanifest
static/styles.css
static/sw-update.js
static/assets/apple-touch-icon.png
static/assets/favicon-16.png
static/assets/favicon-32.png
static/assets/favicon-48.png
static/assets/favicon.ico
static/assets/favicon.svg
static/assets/icon-192-maskable.png
static/assets/icon-192.png
static/assets/icon-512-maskable.png
static/assets/icon-512.png
static/assets/og-exam-format.png
templates/index.html
""".split()


def git(*args):
    return subprocess.check_output(["git", *args], cwd=ROOT)


def main():
    revision = git("rev-parse", "HEAD").decode().strip()
    if Path(git("rev-parse", "--show-toplevel").decode().strip()).resolve() != ROOT:
        raise SystemExit("專案根目錄不符")
    bundle = {name: git("show", f"{revision}:{name}") for name in FILES}
    if len(bundle) != len(FILES) or not all(bundle.values()) or sum(map(len, bundle.values())) > 2_000_000:
        raise SystemExit("檔案重複、空白或過大，請檢查部署清單")
    stage = Path(tempfile.mkdtemp(prefix="exam-api-")).resolve()
    for name, data in bundle.items():
        target = stage / name
        if not target.resolve().is_relative_to(stage):
            raise SystemExit("路徑超出部署目錄")
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)
    print(stage)


if __name__ == "__main__":
    main()
