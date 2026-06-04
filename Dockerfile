FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    HOST=0.0.0.0 \
    PORT=8765 \
    MAX_UPLOAD_MB=80 \
    UPLOAD_ROOT=/app/work/gui_uploads \
    RESULT_ROOT=/app/outputs/gui_results \
    SOURCE_DIR=/app/inputs \
    OUTPUT_DIR=/app/outputs \
    PYTHON_CMD=python

WORKDIR /app

COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt

COPY README.md ./
COPY work ./work

RUN mkdir -p /app/inputs /app/work/gui_uploads /app/outputs/gui_results

EXPOSE 8765

CMD ["python", "work/grade_comparison_gui.py"]
