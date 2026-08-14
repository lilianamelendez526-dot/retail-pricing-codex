# retail-pricing-codex

即时零售多竞对活动价测算系统的私有源码仓库。系统以 Python 3.12 为主要运行环境，提供本地网页入口，并按“基础数据 → SPU 标签 → 商品组角色 → 活动价”组织多竞对计算流程。

## 仓库范围

本仓库采用安全白名单发布，只包含经过审查的源码、测试、正式 Prompt、依赖清单和启动脚本。以下内容不会进入 GitHub：

- 门店、订单、成本、竞对、活动价等真实业务数据；
- `internal_inputs`、任务目录、运行输出、缓存和日志；
- Excel、CSV、JSON 数据快照及历史复现 ZIP；
- 含本机绝对路径或一次性分析逻辑的内部脚本。

因此，克隆后的仓库适合代码审阅、规则维护和基础测试。完整业务计算需要由项目负责人单独提供内部底表、参考模板及授权依赖。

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

这些文件包含内部经营规则，仅限本私有仓库授权成员使用。

## 已知限制

- GitHub 源码版不包含真实业务底表，不能直接完成端到端生产测算；
- 单竞对 Excel 导出还依赖 Node.js 和内部授权组件；
- `validate_project.py` 面向内部完整复现包，不属于源码仓库的验证入口；
- 运行网页或测试可能生成任务状态、临时文件和日志，这些均已被忽略。

## 安全约定

提交前必须检查暂存内容，不得放宽根目录的白名单式 `.gitignore`。如需增加样例，只能使用脱敏且不包含真实门店、商品、价格、成本、订单或竞对信息的数据。
