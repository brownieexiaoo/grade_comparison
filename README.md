# 周考试得分变化分析工具

这是一个本地网页工具，用于筛选班级成绩表中的周考试数据，并分析学生首个有效周考试与最后一个有效周考试之间的得分变化。

工具只分析得分，不使用班级排名或年级排名进行比较。排名列会作为原始周考试数据保留在合并明细表中，方便复核原表。

## 分析规则

- 只保留考试名称中包含 `周测` 或 `周考` 的考试。
- 检测卷、限时练、小卷等其他考试会从输出中删除，也不参与比较。
- `得分进步 = 最后一个有效周考试得分 - 首个有效周考试得分`。
- 学生至少有两场有效周考试得分时，才会计算 `得分进步`。
- 0 分是有效得分，不视为缺失。

## 原始表要求

- 每个班级 1 个 Excel 文件。
- 每个文件只有 1 个有效工作表。
- 第 2 行是考试名称，按时间顺序从左到右排列。
- 第 3 行每场考试固定 3 列，依次为 `得分 / 班级排名 / 年级排名`。
- 第 4 行开始是学生数据。

单个文件如果没有任何名称包含 `周测` 或 `周考` 的考试，会提示错误。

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

默认容器监听容器内 `0.0.0.0:8765`，并映射到宿主机本地：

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

修改代码后重新部署：

```bash
docker compose up -d --build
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

GUI 下载结果会同时缓存到：

```text
data/outputs/gui_results/
```

下载的 Excel 仍只包含 `结果总览` 和 `周考试明细` 两个子表。`周考试明细` 会合并所有班级，`原文件名` 列默认隐藏。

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

容器内也可以执行命令行批量分析。把原始 Excel 放入 `data/inputs/` 后运行：

```bash
docker compose run --rm grade-comparison python work/grade_comparison_analysis.py
```

命令行结果会输出到：

```text
data/outputs/高一年级数学周考试得分变化分析.xlsx
```

## 使用流程

1. 点击页面上传区域，选择多个原始 `.xlsx` 班级成绩文件。
2. 点击 `开始分析`。
3. 分析完成后，点击 `下载分析结果`。
4. 打开结果 Excel，先查看 `结果总览`，再查看 `周考试明细`。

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

不打开网页时，也可以运行命令行模式。脚本会读取 `SOURCE_DIR` 中符合模板且包含周考试的 Excel，并输出到 `outputs/`。

```bash
/Users/brownieshaw/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3 work/grade_comparison_analysis.py
```

默认源目录是项目下的 `inputs/`，也可以通过环境变量临时指定源目录：

```bash
SOURCE_DIR=/Users/brownieshaw/Downloads/grade_comparison /Users/brownieshaw/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3 work/grade_comparison_analysis.py
```

## 输出 Excel

输出文件名：

```text
高一年级数学周考试得分变化分析.xlsx
```

输出只包含以下子表：

- `结果总览`：班级汇总和各场保留周考试的平均分。
- `周考试明细`：合并所有班级学生数据，在 `学生姓名` 前新增 `所属班级`，在 `学生姓名` 后保留 `得分进步`，并按周考试并集保留每场考试的原始 `得分 / 班级排名 / 年级排名` 三列。

`周考试明细` 中的 `原文件名` 列会默认隐藏，用于需要追溯上传源文件时核对，不影响日常查看观感。某个班级没有参加某场周考试时，该考试对应三列会留空。

结果表使用统一的教务报表样式：总览区分班级指标与周考试平均分，明细表按考试分组着色，得分列突出显示，排名列弱化显示，便于快速浏览和核对。

### 结果总览字段

- `班级`
- `学生人数`
- `完整对比人数`
- `平均分变化`
- `参与考试次数`：该班保留的周考试总场数
- `分数提升人数`
- 每场保留周考试的平均分
- `全部班级` 汇总行

### 得分进步颜色

- 绿色表示得分提升。
- 红色表示得分下降。
- 灰色表示得分持平。
- 不足两场有效得分时留空。

## 项目结构

```text
.
├── README.md
├── inputs/
├── work/
│   ├── grade_comparison_analysis.py
│   ├── grade_comparison_gui.py
│   └── gui_uploads/
└── outputs/
    ├── 高一年级数学周考试得分变化分析.xlsx
    └── gui_results/
```

`work/gui_uploads/` 和 `outputs/gui_results/` 是 GUI 运行时产生的缓存目录，可以按需清理。

## 常见问题

### 页面打不开

确认终端中已经显示：

```text
成绩分析 GUI 已启动: http://127.0.0.1:8765
```

### 上传后提示模板不符合

检查第 2 行是否为考试名称，第 3 行每场考试是否固定为 `得分 / 班级排名 / 年级排名`。

### 上传后提示没有周考试

检查考试名称是否包含 `周测` 或 `周考`。只有包含这两个关键词之一的考试会被保留。

### 下载结果在哪里

浏览器下载的结果会保存在默认下载目录，服务端也会缓存一份到：

```text
outputs/gui_results/
```
