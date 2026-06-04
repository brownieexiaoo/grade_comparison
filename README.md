# 成绩首末场对比工具

这是一个本地网页工具，用于分析同一批学生在首个有效考试和最后一个有效考试之间的成绩、班级排名、年级排名变化。

工具支持一次上传多个班级 Excel，分析完成后下载一个整理好的结果 Excel。结果表包含总览、榜单、主明细、严格首末对比、班级汇总、考试统计和字段说明。

## 适用数据

原始 Excel 需要满足以下结构：

- 每个班级 1 个 Excel 文件。
- 每个文件只有 1 个有效工作表。
- 第 2 行是考试名称，按时间顺序从左到右排列。
- 第 3 行每场考试固定 3 列，依次为 `得分 / 班级排名 / 年级排名`。
- 第 4 行开始是学生成绩数据。

不适用场景：

- 表头不是两层结构。
- 子列不是固定 `得分 / 班级排名 / 年级排名`。
- 一个文件里混有多个班级或多个模板。
- 考试顺序不是从左到右排列。

## 启动 GUI

在项目目录下运行：

```bash
/Users/brownieshaw/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3 work/grade_comparison_gui.py
```

看到下面提示后，说明服务已经启动：

```text
成绩分析 GUI 已启动: http://127.0.0.1:8765
按 Ctrl+C 停止服务。
```

然后在浏览器打开：

```text
http://127.0.0.1:8765
```

## Docker 部署

服务器已安装 Docker 和 Docker Compose 后，在项目目录下运行：

```bash
docker compose up -d --build
```

默认容器会监听容器内 `0.0.0.0:8765`，并映射到宿主机：

```text
http://127.0.0.1:8765
```

如果需要让宿主机公网端口直接访问，可以把 [docker-compose.yml](docker-compose.yml) 中的端口映射从：

```yaml
ports:
  - "127.0.0.1:8765:8765"
```

改为：

```yaml
ports:
  - "8765:8765"
```

常用命令：

```bash
docker compose logs -f
docker compose ps
docker compose down
```

健康检查地址：

```text
http://127.0.0.1:8765/healthz
```

运行时数据会挂载到项目目录下的 `data/`：

```text
data/uploads/   # GUI 上传缓存
data/outputs/   # GUI 结果和命令行输出
data/inputs/    # 命令行批量分析输入目录
```

这些目录可能包含学生成绩原表和分析结果，建议按实际需要定期清理。

可通过环境变量调整容器运行参数：

```text
HOST=0.0.0.0
PORT=8765
MAX_UPLOAD_MB=80
UPLOAD_ROOT=/app/work/gui_uploads
RESULT_ROOT=/app/outputs/gui_results
SOURCE_DIR=/app/inputs
OUTPUT_DIR=/app/outputs
```

## 使用流程

1. 点击页面中的上传区域，选择多个原始 `.xlsx` 成绩文件。
2. 点击 `开始分析`。
3. 分析完成后，点击 `下载分析结果`。
4. 打开下载的 Excel，优先查看 `结果总览` 和 `明细_首末有效`。

## 停止 GUI

如果服务是在当前终端中启动的，按：

```text
Ctrl+C
```

如果服务在后台运行，或者找不到启动它的终端，可以运行：

```bash
pkill -f work/grade_comparison_gui.py
```

## 命令行批量分析

如果不想打开网页，也可以继续使用命令行模式。脚本会读取 `SOURCE_DIR` 中的原始 Excel，并输出到 `outputs/`。

```bash
/Users/brownieshaw/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3 work/grade_comparison_analysis.py
```

当前默认源目录在 [grade_comparison_analysis.py](work/grade_comparison_analysis.py) 中配置：

```python
SOURCE_DIR = Path("/Users/brownieshaw/Downloads/grade_comparison")
```

如果以后原始表格目录变化，只需要修改 `SOURCE_DIR`。

## 输出说明

下载的结果 Excel 包含以下工作表：

- `结果总览`：全体概览、班级汇总、分数提升 Top 10、班排进步 Top 10、需要关注 Top 10。
- `明细_首末有效`：主结果表，每个学生的首个有效考试对比最后一个有效考试。
- `明细_严格首末`：严格按整张表第一场考试对比最后一场考试。
- `班级汇总`：按班级统计平均变化和进步人数。
- `考试统计`：每场考试的参考人数、平均分、中位数、最低分、最高分。
- `字段说明_复用规则`：字段公式、颜色规则、复用说明。
- `长表_原始展开`：把原始表展开后的明细数据，便于复核。

变化字段规则：

- `分数变化 = 终点得分 - 起点得分`
- `班级排名变化 = 起点班级排名 - 终点班级排名`
- `年级排名变化 = 起点年级排名 - 终点年级排名`
- 排名变化为正数表示进步。

颜色规则：

- 绿色表示进步或提升。
- 红色表示退步或下降。
- 灰色表示持平或缺失。

## 项目结构

```text
.
├── README.md
├── work/
│   ├── grade_comparison_analysis.py
│   ├── grade_comparison_gui.py
│   └── gui_uploads/
└── outputs/
    ├── 高一年级数学成绩首末场对比分析.xlsx
    ├── 高一年级数学成绩首末场对比摘要.md
    └── gui_results/
```

`work/gui_uploads/` 和 `outputs/gui_results/` 是 GUI 运行时产生的临时上传和结果缓存，可以按需清理。

## 常见问题

### 页面打不开

先确认 GUI 服务是否已经启动，并且终端里显示了：

```text
成绩分析 GUI 已启动: http://127.0.0.1:8765
```

如果端口被占用，先停止旧服务，再重新启动。

### 上传后提示模板不符合

检查原始 Excel 是否满足：

- 第 2 行是考试名称。
- 第 3 行每场考试固定为 `得分 / 班级排名 / 年级排名`。
- 上传的是原始班级成绩表，不是已经生成过的分析结果表。

### 下载结果在哪里

网页下载的结果会保存在浏览器默认下载目录，同时服务端也会缓存一份到：

```text
outputs/gui_results/
```

### 是否需要安装依赖

当前工具使用 Python 标准库、`pandas` 和 `openpyxl`。在本 Codex 工作区内已经可用，不需要额外安装。
