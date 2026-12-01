FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1
ENV EXAM_FORMAT_DATA_DIR=/tmp/exam-format-app
ENV FLASK_DEBUG=0

RUN apt-get update \
    && apt-get install -y --no-install-recommends \
      libreoffice \
      libreoffice-writer \
      fonts-noto-cjk \
      fonts-noto-cjk-extra \
      fontconfig \
    && apt-get clean \
    && rm -rf /var/lib/apt/lists/*

# 全字庫正楷體（國發會，政府資料開放授權條款第 1 版）＋台灣字形對應：
# 伺服器沒有標楷體，沒裝這些時 PDF 與預覽會變成香港字形的黑體。字型對不上就讓建置失敗。
# fc-match 會把「-」當成「字型名-字級」的分隔，所以檢查時 DFKai-SB 要寫成 DFKai\-SB（LibreOffice 直接傳整個名稱，不受影響）。
COPY scripts/install_tw_kai.py /tmp/install_tw_kai.py
COPY config/fonts/99-exam-format-tw.conf /etc/fonts/conf.d/99-exam-format-tw.conf
RUN python /tmp/install_tw_kai.py \
    && rm /tmp/install_tw_kai.py \
    && fc-cache -f \
    && echo "標楷體 → $(fc-match '標楷體')" \
    && echo "新細明體 → $(fc-match '新細明體')" \
    && echo "微軟正黑體 → $(fc-match '微軟正黑體')" \
    && echo "DFKai-SB → $(fc-match 'DFKai\-SB')" \
    && echo "sans-serif 順序：$(fc-match -s sans-serif | head -4 | tr '\n' ' ')" \
    && fc-match '標楷體' | grep -q 'TW-Kai' \
    && fc-match 'DFKai\-SB' | grep -q 'TW-Kai' \
    && fc-match '新細明體' | grep -q 'CJK TC' \
    && fc-match '微軟正黑體' | grep -q 'CJK TC'

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

CMD exec gunicorn --bind :${PORT:-8080} --workers 1 --threads 4 --timeout 240 app:app
