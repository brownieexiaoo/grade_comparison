from __future__ import annotations

import html
import json
import os
import re
import uuid
from email.parser import BytesParser
from email.policy import default
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, unquote, urlparse

from grade_comparison_analysis import OUTPUT_EXCEL_NAME, analyze_files


BASE_DIR = Path(__file__).resolve().parents[1]
HOST = os.getenv("HOST", "127.0.0.1")
PORT = int(os.getenv("PORT", "8765"))
UPLOAD_ROOT = Path(os.getenv("UPLOAD_ROOT", str(BASE_DIR / "work" / "gui_uploads")))
RESULT_ROOT = Path(os.getenv("RESULT_ROOT", str(BASE_DIR / "outputs" / "gui_results")))
MAX_UPLOAD_BYTES = int(os.getenv("MAX_UPLOAD_MB", "80")) * 1024 * 1024


PAGE_HTML = """<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>周考试得分变化分析工具</title>
  <style>
    :root {
      --ink: #17211b;
      --muted: #627267;
      --paper: #f7f4ec;
      --panel: #fffdf7;
      --line: #d7d0c2;
      --accent: #1f6f5b;
      --accent-dark: #144f42;
      --danger: #a74432;
      --warn: #9c6b16;
      --good-bg: #e6f2df;
      --soft: #ede7da;
      --shadow: 0 20px 60px rgba(35, 31, 24, 0.12);
    }

    * { box-sizing: border-box; }

    body {
      margin: 0;
      min-height: 100vh;
      color: var(--ink);
      background:
        linear-gradient(135deg, rgba(31, 111, 91, 0.08), transparent 34%),
        linear-gradient(315deg, rgba(156, 107, 22, 0.12), transparent 42%),
        var(--paper);
      font-family: "Avenir Next", "PingFang SC", "Microsoft YaHei", sans-serif;
    }

    .shell {
      width: min(1120px, calc(100vw - 32px));
      margin: 0 auto;
      padding: 36px 0 44px;
    }

    header {
      display: grid;
      grid-template-columns: 1.1fr 0.9fr;
      gap: 28px;
      align-items: end;
      padding: 22px 0 28px;
      border-bottom: 1px solid var(--line);
    }

    h1 {
      margin: 0;
      max-width: 760px;
      font-family: Georgia, "Songti SC", serif;
      font-size: clamp(34px, 5vw, 68px);
      line-height: 0.98;
      letter-spacing: 0;
    }

    .lead {
      margin: 12px 0 0;
      color: var(--muted);
      font-size: 17px;
      line-height: 1.75;
    }

    .workflow-strip {
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 10px;
      align-self: stretch;
    }

    .workflow-step {
      display: grid;
      align-content: center;
      min-height: 88px;
      padding: 14px;
      border: 1px solid var(--line);
      background: rgba(255, 253, 247, 0.68);
    }

    .workflow-step strong {
      font-size: 18px;
      line-height: 1.2;
    }

    .workflow-step span {
      margin-top: 8px;
      color: var(--muted);
      font-size: 13px;
      line-height: 1.45;
    }

    main {
      display: grid;
      grid-template-columns: 1fr 360px;
      gap: 22px;
      margin-top: 28px;
    }

    .panel {
      border: 1px solid var(--line);
      background: var(--panel);
      box-shadow: var(--shadow);
    }

    .upload-panel {
      padding: 26px;
    }

    .dropzone {
      position: relative;
      display: grid;
      place-items: center;
      min-height: 310px;
      padding: 28px;
      border: 2px dashed #8ea89c;
      background:
        repeating-linear-gradient(0deg, rgba(31, 111, 91, 0.05), rgba(31, 111, 91, 0.05) 1px, transparent 1px, transparent 18px),
        #fbfaf3;
      text-align: center;
      transition: border-color 180ms ease, transform 180ms ease, background 180ms ease;
    }

    .dropzone.is-dragging {
      border-color: var(--accent);
      transform: translateY(-2px);
      background: var(--good-bg);
    }

    .dropzone input {
      position: absolute;
      inset: 0;
      opacity: 0;
      cursor: pointer;
    }

    .upload-mark {
      width: 72px;
      height: 72px;
      margin: 0 auto 18px;
      display: grid;
      place-items: center;
      border: 2px solid var(--accent);
      color: var(--accent);
      font-size: 36px;
      font-weight: 700;
      border-radius: 50%;
    }

    .dropzone h2 {
      margin: 0;
      font-size: 24px;
      letter-spacing: 0;
    }

    .dropzone p {
      margin: 12px auto 0;
      max-width: 560px;
      color: var(--muted);
      line-height: 1.8;
    }

    .file-list {
      margin-top: 18px;
      display: grid;
      gap: 8px;
    }

    .file-row {
      display: flex;
      justify-content: space-between;
      gap: 14px;
      padding: 10px 12px;
      border: 1px solid var(--line);
      background: #fffaf0;
      font-size: 14px;
    }

    .file-row span:first-child {
      overflow-wrap: anywhere;
    }

    .file-row span:last-child {
      color: var(--muted);
      white-space: nowrap;
    }

    .actions {
      display: flex;
      align-items: center;
      gap: 12px;
      margin-top: 20px;
    }

    button, .download {
      appearance: none;
      border: 0;
      background: var(--accent);
      color: #fff;
      padding: 13px 18px;
      font: inherit;
      font-weight: 700;
      cursor: pointer;
      text-decoration: none;
      transition: transform 160ms ease, background 160ms ease, opacity 160ms ease;
    }

    button:hover, .download:hover {
      background: var(--accent-dark);
      transform: translateY(-1px);
    }

    button:disabled {
      cursor: not-allowed;
      opacity: 0.55;
      transform: none;
    }

    .ghost {
      background: transparent;
      color: var(--accent-dark);
      border: 1px solid var(--line);
    }

    .ghost:hover {
      background: var(--soft);
      color: var(--ink);
    }

    .side {
      display: grid;
      gap: 16px;
      align-content: start;
    }

    .card {
      padding: 20px;
      border: 1px solid var(--line);
      background: rgba(255, 253, 247, 0.82);
    }

    .card h3 {
      margin: 0 0 12px;
      font-size: 16px;
    }

    .steps, .meta {
      margin: 0;
      padding: 0;
      list-style: none;
      display: grid;
      gap: 10px;
      color: var(--muted);
      font-size: 14px;
      line-height: 1.55;
    }

    .result {
      display: none;
      margin-top: 20px;
      padding: 18px;
      border: 1px solid #b8d3ad;
      background: var(--good-bg);
    }

    .result.is-visible { display: block; }

    .result-grid {
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 10px;
      margin: 14px 0;
    }

    .result-grid div {
      padding: 10px;
      background: rgba(255, 255, 255, 0.56);
      border: 1px solid rgba(31, 111, 91, 0.18);
    }

    .result-grid strong {
      display: block;
      font-size: 22px;
    }

    .result-grid span {
      color: var(--muted);
      font-size: 12px;
    }

    .message {
      min-height: 24px;
      margin-top: 12px;
      color: var(--muted);
      font-size: 14px;
    }

    .message.error { color: var(--danger); }
    .message.warn { color: var(--warn); }

    @media (max-width: 860px) {
      header, main {
        grid-template-columns: 1fr;
      }

      .workflow-strip, .result-grid {
        grid-template-columns: 1fr;
      }

      .shell {
        width: min(100vw - 22px, 1120px);
        padding-top: 18px;
      }
    }
  </style>
</head>
<body>
  <div class="shell">
    <header>
      <div>
        <h1>周考试得分变化分析工具</h1>
        <p class="lead">上传多个班级成绩 Excel，只保留周测、周考数据，并生成学生得分进步与班级汇总。</p>
      </div>
      <div class="workflow-strip" aria-label="工具流程">
        <div class="workflow-step"><strong>上传原表</strong><span>一次选择多个班级 Excel</span></div>
        <div class="workflow-step"><strong>自动分析</strong><span>筛选周考试并计算得分变化</span></div>
        <div class="workflow-step"><strong>下载结果</strong><span>得到一个整理好的 Excel</span></div>
      </div>
    </header>

    <main>
      <section class="panel upload-panel">
        <form id="uploadForm">
          <label class="dropzone" id="dropzone">
            <input id="fileInput" name="files" type="file" accept=".xlsx" multiple />
            <div>
              <div class="upload-mark">+</div>
              <h2>选择或拖入原始成绩表</h2>
              <p>支持一次上传多个 `.xlsx` 文件。只保留考试名称中包含“周测”或“周考”的数据，并比较每名学生首个与最后一个有效周考试得分。</p>
            </div>
          </label>
          <div class="file-list" id="fileList"></div>
          <div class="actions">
            <button id="analyzeButton" type="submit">开始分析</button>
            <button class="ghost" id="clearButton" type="button">清空选择</button>
          </div>
          <div class="message" id="message"></div>
        </form>

        <section class="result" id="result">
          <strong>分析完成</strong>
          <div class="result-grid">
            <div><strong id="fileCount">0</strong><span>上传文件</span></div>
            <div><strong id="studentCount">0</strong><span>学生数量</span></div>
            <div><strong id="weeklyExamCount">0</strong><span>保留周考试</span></div>
          </div>
          <a class="download" id="downloadLink" href="#">下载分析结果</a>
        </section>
      </section>

      <aside class="side">
        <section class="card">
          <h3>操作流程</h3>
          <ul class="steps">
            <li>选择每个班级对应的原始 Excel。</li>
            <li>点击开始分析，等待页面返回结果。</li>
            <li>下载生成的分析结果 Excel。</li>
          </ul>
        </section>
        <section class="card">
          <h3>结果包含</h3>
          <ul class="meta">
            <li>结果总览作为班级汇总。</li>
            <li>所有班级合并到周考试明细表。</li>
            <li>学生姓名前新增所属班级，后方保留得分进步。</li>
          </ul>
        </section>
      </aside>
    </main>
  </div>

  <script>
    const form = document.querySelector("#uploadForm");
    const fileInput = document.querySelector("#fileInput");
    const fileList = document.querySelector("#fileList");
    const message = document.querySelector("#message");
    const result = document.querySelector("#result");
    const analyzeButton = document.querySelector("#analyzeButton");
    const clearButton = document.querySelector("#clearButton");
    const dropzone = document.querySelector("#dropzone");

    function formatBytes(bytes) {
      if (bytes < 1024) return `${bytes} B`;
      if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
      return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
    }

    function setMessage(text, type = "") {
      message.textContent = text;
      message.className = `message ${type}`.trim();
    }

    function renderFiles() {
      fileList.innerHTML = "";
      [...fileInput.files].forEach((file) => {
        const row = document.createElement("div");
        row.className = "file-row";
        row.innerHTML = `<span>${file.name}</span><span>${formatBytes(file.size)}</span>`;
        fileList.appendChild(row);
      });
      result.classList.remove("is-visible");
      if (fileInput.files.length) {
        setMessage(`已选择 ${fileInput.files.length} 个文件。`);
      } else {
        setMessage("");
      }
    }

    fileInput.addEventListener("change", renderFiles);

    ["dragenter", "dragover"].forEach((eventName) => {
      dropzone.addEventListener(eventName, (event) => {
        event.preventDefault();
        dropzone.classList.add("is-dragging");
      });
    });

    ["dragleave", "drop"].forEach((eventName) => {
      dropzone.addEventListener(eventName, () => {
        dropzone.classList.remove("is-dragging");
      });
    });

    dropzone.addEventListener("drop", (event) => {
      event.preventDefault();
      fileInput.files = event.dataTransfer.files;
      renderFiles();
    });

    clearButton.addEventListener("click", () => {
      fileInput.value = "";
      renderFiles();
    });

    form.addEventListener("submit", async (event) => {
      event.preventDefault();
      result.classList.remove("is-visible");

      const files = [...fileInput.files];
      if (!files.length) {
        setMessage("请先选择 Excel 文件。", "error");
        return;
      }
      const invalid = files.find((file) => !file.name.toLowerCase().endsWith(".xlsx"));
      if (invalid) {
        setMessage(`文件 ${invalid.name} 不是 .xlsx 格式。`, "error");
        return;
      }

      const data = new FormData();
      files.forEach((file) => data.append("files", file));
      analyzeButton.disabled = true;
      setMessage("正在分析，请稍等...");

      try {
        const response = await fetch("/analyze", { method: "POST", body: data });
        const payload = await response.json();
        if (!response.ok || !payload.ok) {
          throw new Error(payload.error || "分析失败。");
        }
        document.querySelector("#fileCount").textContent = payload.file_count;
        document.querySelector("#studentCount").textContent = payload.student_count;
        document.querySelector("#weeklyExamCount").textContent = payload.weekly_exam_count;
        document.querySelector("#downloadLink").href = payload.download_url;
        document.querySelector("#downloadLink").download = payload.output_name;
        result.classList.add("is-visible");
        setMessage(`结果已生成：${payload.output_name}`);
      } catch (error) {
        setMessage(error.message, "error");
      } finally {
        analyzeButton.disabled = false;
      }
    });
  </script>
</body>
</html>
"""


def json_bytes(payload: dict, status: HTTPStatus = HTTPStatus.OK) -> tuple[int, bytes]:
    return int(status), json.dumps(payload, ensure_ascii=False).encode("utf-8")


def safe_filename(filename: str) -> str:
    name = Path(filename).name
    name = re.sub(r"[\\/:*?\"<>|]+", "_", name).strip()
    return name or f"upload-{uuid.uuid4().hex}.xlsx"


def parse_multipart_files(content_type: str, body: bytes) -> list[tuple[str, bytes]]:
    message_bytes = (
        f"Content-Type: {content_type}\r\n"
        "MIME-Version: 1.0\r\n\r\n"
    ).encode("utf-8") + body
    message = BytesParser(policy=default).parsebytes(message_bytes)
    files = []
    for part in message.iter_parts():
        disposition = part.get_content_disposition()
        field_name = part.get_param("name", header="content-disposition")
        filename = part.get_filename()
        if disposition == "form-data" and field_name == "files" and filename:
            files.append((filename, part.get_payload(decode=True) or b""))
    return files


class GradeComparisonHandler(BaseHTTPRequestHandler):
    server_version = "GradeComparisonGUI/1.0"

    def do_GET(self):
        path = unquote(urlparse(self.path).path)
        if path == "/":
            self.send_bytes(PAGE_HTML.encode("utf-8"), "text/html; charset=utf-8")
            return
        if path == "/healthz":
            self.send_bytes(b"ok\n", "text/plain; charset=utf-8")
            return
        if path.startswith("/download/"):
            self.handle_download(path)
            return
        self.send_error(HTTPStatus.NOT_FOUND, "Not found")

    def do_POST(self):
        if urlparse(self.path).path != "/analyze":
            self.send_error(HTTPStatus.NOT_FOUND, "Not found")
            return
        status, body = self.handle_analyze()
        self.send_bytes(body, "application/json; charset=utf-8", status)

    def handle_analyze(self) -> tuple[int, bytes]:
        content_length = int(self.headers.get("Content-Length", "0"))
        if content_length <= 0:
            return json_bytes({"ok": False, "error": "请先选择 Excel 文件。"}, HTTPStatus.BAD_REQUEST)
        if content_length > MAX_UPLOAD_BYTES:
            return json_bytes({"ok": False, "error": "上传文件过大，请拆分后再试。"}, HTTPStatus.BAD_REQUEST)

        content_type = self.headers.get("Content-Type", "")
        if "multipart/form-data" not in content_type:
            return json_bytes({"ok": False, "error": "上传格式不正确。"}, HTTPStatus.BAD_REQUEST)

        session_id = uuid.uuid4().hex
        upload_dir = UPLOAD_ROOT / session_id
        result_dir = RESULT_ROOT / session_id
        upload_dir.mkdir(parents=True, exist_ok=True)
        result_dir.mkdir(parents=True, exist_ok=True)

        try:
            uploaded_files = parse_multipart_files(content_type, self.rfile.read(content_length))
            saved_files = []
            rejected = []
            for original_filename, data in uploaded_files:
                filename = safe_filename(original_filename)
                if not filename.lower().endswith(".xlsx"):
                    rejected.append(filename)
                    continue
                if filename.startswith("~") or filename.startswith(".~"):
                    continue
                destination = upload_dir / filename
                with destination.open("wb") as output:
                    output.write(data)
                if destination.stat().st_size == 0:
                    raise ValueError(f"{filename} 是空文件。")
                saved_files.append(destination)

            if rejected:
                return json_bytes(
                    {"ok": False, "error": f"仅支持 .xlsx 文件：{', '.join(rejected)}"},
                    HTTPStatus.BAD_REQUEST,
                )
            if not saved_files:
                return json_bytes({"ok": False, "error": "请先选择 Excel 文件。"}, HTTPStatus.BAD_REQUEST)

            output_path = result_dir / OUTPUT_EXCEL_NAME
            stats = analyze_files(saved_files, output_path)
            payload = {
                "ok": True,
                "download_url": f"/download/{session_id}/{quote(OUTPUT_EXCEL_NAME)}",
                **stats,
            }
            return json_bytes(payload)
        except Exception as exc:
            return json_bytes({"ok": False, "error": str(exc)}, HTTPStatus.BAD_REQUEST)

    def handle_download(self, request_path: str):
        parts = request_path.strip("/").split("/", 2)
        if len(parts) != 3:
            self.send_error(HTTPStatus.NOT_FOUND, "Not found")
            return
        _, session_id, filename = parts
        if not re.fullmatch(r"[a-f0-9]{32}", session_id):
            self.send_error(HTTPStatus.NOT_FOUND, "Not found")
            return
        result_path = RESULT_ROOT / session_id / Path(filename).name
        if not result_path.exists():
            self.send_error(HTTPStatus.NOT_FOUND, "Not found")
            return
        data = result_path.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header(
            "Content-Type",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        self.send_header("Content-Length", str(len(data)))
        encoded_filename = quote(filename)
        self.send_header(
            "Content-Disposition",
            f"attachment; filename=\"grade-comparison.xlsx\"; filename*=UTF-8''{encoded_filename}",
        )
        self.end_headers()
        self.wfile.write(data)

    def send_bytes(self, body: bytes, content_type: str, status: HTTPStatus = HTTPStatus.OK):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, format, *args):
        print(f"[GUI] {self.address_string()} - {format % args}")


def main():
    UPLOAD_ROOT.mkdir(parents=True, exist_ok=True)
    RESULT_ROOT.mkdir(parents=True, exist_ok=True)
    server = ThreadingHTTPServer((HOST, PORT), GradeComparisonHandler)
    print(f"成绩分析 GUI 已启动: http://{HOST}:{PORT}")
    print("按 Ctrl+C 停止服务。")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n服务已停止。")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
