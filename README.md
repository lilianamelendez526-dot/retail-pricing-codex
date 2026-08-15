# retail-pricing-codex

即时零售多竞对活动价测算系统的公有源码仓库。系统以 Python 3.12 为主要运行环境，提供本地网页入口，并按“基础数据 → SPU 标签 → 商品组角色 → 活动价”组织多竞对计算流程。

## 仓库范围

本仓库采用安全白名单发布，只包含经过审查的源码、测试、正式 Prompt、依赖清单和启动脚本。以下内容不会进入 GitHub：

- 门店、订单、成本、竞对、活动价等真实业务数据；
- `internal_inputs`、任务目录、运行输出、缓存和日志；
- Excel、CSV、JSON 数据快照及历史复现 ZIP；
- 含本机绝对路径或一次性分析逻辑的内部脚本。

因此，克隆后的仓库可以直接启动网页、审阅代码和运行基础测试；生产测算还需要通过受控内部渠道取得运行数据包。

## 安装生产运行数据包

公有 GitHub 仓库不会包含真实经营数据。获授权同事需另行取得与当前代码匹配的 `retail-pricing-runtime-20260815.zip`，核对随包提供的 SHA-256 后解压。解压目录中应包含 `manifest.json`、`README.txt` 和 `internal_inputs/`。

macOS / Linux（在启动程序的同一终端中设置）：

```bash
export RETAIL_CALC_RUNTIME_DIR="/受控目录/retail-pricing-runtime-20260815"
```

Windows PowerShell：

```powershell
$env:RETAIL_CALC_RUNTIME_DIR = "C:\受控目录\retail-pricing-runtime-20260815"
```

设置后必须重新启动网页程序。若希望通过双击启动脚本长期使用，请把该变量保存为操作系统的用户环境变量，再重新打开终端或启动脚本。

网页会在提交区上方显示“生产运行数据包已就绪/未就绪”。一键完整流程和批量队列会在创建任务前一次性检查全部必需文件、清单版本、大小和 SHA-256，避免运行到中途才逐项报错。默认耐用上传版和简化版使用最小运行包；详细版还需由负责人另行提供与清单匹配的 `templates/多竞对完整结果参考模板.xlsx`，放入运行包的 `templates/`，或通过 `RETAIL_CALC_TEMPLATES_DIR` 指向其所在目录。

## 快速开始

要求：

- Python 3.12（推荐）；
- macOS、Windows 或其他可运行 Python 的系统；
- 首次安装依赖时需要联网。

创建环境并安装依赖：

```bash
python3.12 -m venv .venv
.venv/bin/python -m pip install --upgrade pip
.venv/bin/python -m pip install -r requirements-portable.txt
```

启动本地网页：

```bash
.venv/bin/python -m retail_calc_web.app
```

默认访问地址：<http://127.0.0.1:8765/>

macOS 也可运行 `start_web_macos.command`；Windows 可运行 `start_web_windows.bat`。

## 验证

运行当前源码版的标准测试：

```bash
PYTHONDONTWRITEBYTECODE=1 .venv/bin/python \
  -m unittest discover -s tests -p "test*.py"
```

部分模块级测试采用 pytest 风格；需要完整收集时可额外安装 `pytest` 后运行：

```bash
.venv/bin/python -m pip install pytest
PYTHONDONTWRITEBYTECODE=1 .venv/bin/python -m pytest -q
```

## 规则文件

- `prompts/`：我方 SPU、竞对 SPU、商品组角色及多竞对活动价正式规则；
- `retail_calc_web/PROMPT.md`：网页版活动价规则版本记录；
- `retail_calc_web/README.md`：页面使用和业务流程说明。
- `scripts/` 与 `work/`：网页运行时仍会动态加载的最小规则引擎源码；历史分析产物及数据文件均不在仓库中。

本仓库为公有仓库。任何新增文件在提交前都必须确认可以公开；生产底表和任务输出只能通过受控内部渠道流转。

## 已知限制

- GitHub 源码版不包含真实业务底表；未安装受控运行数据包时不能完成端到端生产测算；
- 运行中修改 `RETAIL_CALC_RUNTIME_DIR` 不会热切换资源，修改后必须重启网页；
- 最小运行包不包含详细版参考模板，但清单登记其校验信息；取得匹配模板并配置后，详细版才能通过预检；
- 单竞对 Excel 导出还依赖 Node.js 和内部授权组件；
- `validate_project.py` 面向内部完整复现包，不属于源码仓库的验证入口；
- 运行网页或测试可能生成任务状态、临时文件和日志，这些均已被忽略。

## 安全约定

提交前必须检查暂存内容，不得放宽根目录的白名单式 `.gitignore`，也不得提交 `private_runtime_packages/`。如需增加样例，只能使用脱敏且不包含真实门店、商品、价格、成本、订单或竞对信息的数据。
