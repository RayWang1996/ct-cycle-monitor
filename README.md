# CT Cycle Monitor · CT 节拍波形监视

> 面向产线的 CT（Cycle Time）节拍实时监视与效率分析工具：**OPC UA 只读采集 → 纯文本按天日志 → 浏览器实时波形 / 报警监控 / 节拍统计 / Excel 报表**。

单页 Web 前端 + Python 采集服务，除 Python 运行时外无需数据库、无需额外前端依赖；浏览器打开即可实时查看整线各站点的 0/1 矩形波、节拍、等待、OEE、报警与产量。

## 界面截图

### 实时波形主界面（亮色线条主题）

![实时波形主界面 - 亮色线条主题](docs/images/main-light.png)

| 暗色线条主题 | 填充色块主题 |
|---|---|
| ![暗色线条主题](docs/images/main-dark.png) | ![填充色块主题](docs/images/main-fill.png) |

### 报警实时监控

![报警实时显示 - 红色阴影与报警名称](docs/images/alarm-realtime.png)

![报警悬停提示 - 等待时长](docs/images/alarm-tooltip.png)

### 统计页面

| 工作时长 | 等待时长 |
|---|---|
| ![工作时长统计](docs/images/stats-work.png) | ![等待时长统计](docs/images/stats-wait.png) |
| **OEE 统计** | **报警统计** |
| ![OEE 统计](docs/images/stats-oee.png) | ![报警统计](docs/images/stats-alarm.png) |

**报警统计 · 按小时报警（点 ▸ 展开该小时各站报警明细）**

![按小时报警 - 展开各站报警明细](docs/images/stats-alarm-hourly.png)

### 配置与权限

| 配置弹窗 | 修改配置需登录 |
|---|---|
| ![配置页面](docs/images/settings.png) | ![配置修改需登录](docs/images/login.png) |

> 截图来自实际运行界面（示例数据）。

## 功能特性

- **实时波形**：站点 / 设备（通道）竖向排列；同一站同组号的通道（工作1–工作10 / 等待1–等待10，可多个工作、多个等待）按电平合并为一行——任一工作通道 TRUE 且 任一等待通道均 FALSE = 工作（绿色），任一等待通道 TRUE（不管工作通道是否为 TRUE）或双 OFF = 等待（蓝色，等待优先）；横轴为系统时间自动跟随，可无限横向缩放；所有跳变标注 `HH:MM:SS`；休息时段灰底标记；角色为「无」的通道单独一行只画单通道 0/1 波形
- **左侧信息**：名称（点击可改名）→ 日产量 → 已工作/已等待计时（统一 `HH:MM:SS` 格式）→ 状态徽标（气缸合并轨：工作 / 等待；角色为无或单通道：TRUE / FALSE，不显示产量与计时）；站点当前报警时计时变为红色「报警中」计时
- **整线指标**：上线数量（主图第一个通道所在站产量）、下线数量（主图最后一个通道所在站产量，按站点/通道顺序自动确定，不受站点筛选影响）、今日运行时长（自动扣除固定休息 + 关灯休息）、整线 OEE、瓶颈站点
- **报警监控**：顶部红色「报警中：N」实时统计当前报警变量数，悬停/点击弹出当前报警列表（站点 · 报警名 · 已持续时长；启动时已在报警的通道从基线读到时刻起算）；红色半透明阴影定位报警区间并标注报警名称；悬停显示所在状态段时长；报警统计（分站次数 / 累计时长 / 报警中 / 按变量最近触发；**按小时报警**：每日列出有报警的小时整线触发次数与累计时长，点时间段左侧 ▸ 纵向展开该小时各站报警明细；**统计仅计工作时间 = 上班~下班 ∩ 运行时长信号 TRUE**）
- **统计页**：按天统计，打开默认显示当天数据，顶部「统计日期」下拉复选可多选日期；工作时长 / 等待时长 / 按小时 OEE / 报警统计四个标签页，每站折线图逐点标数值，点击站名展开明细；横轴按天分块仅展开上班时段；报警统计页含每日按小时报警表（整线触发次数 / 累计时长 + 当日合计）
- **统计页导出图片**：按当前标签页与所选统计日期整页导出 PNG（标题 + 汇总 + 各站折线图 / 按小时 OEE 表 / 报警统计表含按小时报警汇总）
- **按小时 OEE**：默认按小时统计当日 OEE（下线站小时产量 ÷ (小时运行时长 ÷ 理论节拍) × 良率）；分站 OEE 仅在导出报表中提供
- **图片导出**：整页导出 PNG，可选导出日期（今天或任意历史日期）与时间范围（今天：当前视野 / 当天上班时段 / 当天全部 / 当天全天画布；历史日期：上班时段 / 全天），支持 1× / 2× / 3× 宽度；顶部整线指标按所选日期重算
- **Excel 报表**：一键导出 10 个 Sheet（总览 / 通道统计明细 / 产量统计 / 等待时间统计 / 分站 OEE / 周期明细 / 用时分布 / 时段趋势 / 报警统计 / 口径与配置，含内嵌图表）；「报警统计」含**按小时报警汇总**（保留期全量：小时 / 整线触发次数 / 累计时长 + 合计，触发记在触发时刻所在小时，时长跨整点切分）
- **配置与权限**：网页内维护站点/通道/运行时长信号/整线参数/日志策略；通道「工作/等待」分组下拉（无 / 工作1 / 等待1 / … / 工作10 / 等待10，同站同组号的所有通道合并为一行显示与统计，旧配置自动兼容）；配置表列顺序为「判定」在前、「工作/等待」在后；OPC UA 变量树选择（⋯，顶层只列 `GlobalVars` 下的 GVL 变量集，变量 → 成员支持任意层结构与数组下标，自动过滤内部噪声节点），选中后自动填入变量名与成员并按变量类型切换**判定条件**编辑器（BOOL → ON/OFF 极性；数值 → `= ≠ > ≥ < ≤` + 数值；字符串 → `= ≠` + 文本；只在采集端换算，日志/统计/报表记录逻辑值）；变量名输入框只读（只能变量树选择），成员可留空（无子成员变量本身即信号）；**报警配置页「自动探测报警」**：只读探测所有已添加站点（优先复用采集在线连接），探测各 GVL 中 `gLv{n}St{n}_` 前缀的 BOOL 报警变量，弹窗按站列出（默认全不选、可勾选或点「全选 / 清空」、已存在自动跳过、当前报警中标注），点「导入选中」追加到页面，再点「保存」写入配置；每个通道可启用/禁用（禁用后后台仍照常采集写日志，前端不显示波形、不参与统计与报表）；PBKDF2-SHA256 密码哈希 + 管理员 / 工程师 / 操作员三级权限
- **可靠性**：OPC UA 断线自动重连、重启种子状态对齐、每 5 秒全量读值周期对账（补齐订阅漏通知）、站点基线读完即向页面推送当前状态（页面早于 PLC 连接打开也能立即对齐；无跳变泳道也有计时、启动即报警的通道报警起点不丢）、日志按天轮转与自动清理
- **主题**：亮色线条（默认）/ 暗色线条 / 填充色块三种主题，一键切换并记住选择

## 系统架构

```
PLC（OPC UA Server）
   │  只读订阅（Anonymous / None，间隔可配，默认 100ms）
   ▼
ct_monitor.py（Python 采集服务）
   ├─ Recorder   状态机 · 消抖 · 重启种子对齐 · 5s 周期对账
   ├─ LogStore   logs/events-YYYY-MM-DD.log（按天纯文本日志）
   ├─ aiohttp    GET / 页面 · /ws WebSocket · /api/export 报表 · /api/browse 变量树 · /api/probe_alarms 报警探测
   └─ exporter.py / openpyxl 10-Sheet Excel 报表
   │  HTTP + WebSocket
   ▼
ct-wave.html（浏览器单页 · 原生 Canvas，无外部依赖）
   └─ 实时波形 / 统计 / 配置 / 报警 / 导出图片
```

## 技术栈

- **后端**：Python 3 + [asyncua](https://github.com/FreeOpcUa/opcua-asyncio) + [aiohttp](https://docs.aiohttp.org/) + [openpyxl](https://openpyxl.readthedocs.io/)
- **前端**：单文件 HTML + 原生 JavaScript + Canvas 2D + WebSocket（无框架、无外部资源）
- **数据**：按天纯文本日志（append-only），不使用数据库

## 快速开始

```bash
# 1. 进入项目根目录后运行（建议使用 uv，自动管理依赖）
uv run --with asyncua --with aiohttp --with openpyxl python app/ct_monitor.py

# Windows 也可以直接双击 app/run_dev.bat
```

启动后插件会自动以 Edge / Chrome 应用窗口打开 `http://127.0.0.1:8765/`（找不到浏览器则退回默认浏览器）。

常用启动参数：

```text
python app/ct_monitor.py [--config config.json] [--host 127.0.0.1] [--port 8765] [--no-browser]
```

### 首次配置

1. 首次运行若 `app/config.json` 不存在，会从内置模板 `app/config.default.json` 自动生成（默认站点为空）。
2. 点击页面右上角 **配置** → 登录管理员 → 添加站点（名称 / IP）与通道（显示名、变量、成员、判定条件、工作 / 等待分组：无 / 工作1 / 等待1 … 工作10 / 等待10）。
3. 通道行点 **⋯** 可按该站 IP 自动浏览 OPC UA 变量树（`GlobalVars` 下的 GVL 变量集 → 变量 → 任意层成员），点选叶子自动填入变量名与成员，并按变量类型切换判定条件（BOOL → ON/OFF；数值 → `= ≠ > ≥ < ≤` + 数值；字符串 → `= ≠` + 文本）。变量名输入框只读；无子成员的变量成员可留空。
4. 配置保存后立即可视化生效；修改订阅相关字段（变量、变量集、成员、判定条件/极性）会自动重连 PLC。

配置结构示例见 [`examples/config.example.json`](examples/config.example.json)（含一个演示站点，IP 与变量名均为占位符）。

> 详细操作说明见 [`docs/USER_GUIDE.md`](docs/USER_GUIDE.md)，设计说明见 [`docs/DESIGN.md`](docs/DESIGN.md)。

## 配置说明（`app/config.json`）

| 键 | 说明 |
|---|---|
| `stations[]` | 站点列表：`name`、`ip`、`channels[]` |
| `stations[].channels[]` | 通道：`id`（日志主键，如 `<站>.start1` / `<站>.end1` / `<站>.alarmN`）、`var`（变量名）、`member`（子成员，**可留空 = 变量本身即信号**；支持多层点分路径如 `Station.mode.Auto` 与数组下标如 `HMI_BTN[1]`）、`varSet`（可选变量集 = `GlobalVars` 下 GVL 名，默认 `GVL`，仅非 GVL 写入）、`invert`（可选，`true`=OFF 极性：变量为 0 时逻辑 TRUE）、`cond`（可选判定条件 `{op, value}`，`op` ∈ `eq/ne/gt/ge/lt/le`，`value` 为数值或字符串，条件成立 → 逻辑 TRUE，优先于 `invert`）、`type`（`lift` / `alarm` / `worktime`）、`label`、`workRole`（`start1`..`start10`=工作1..10 / `end1`..`end10`=等待1..10，同站同组号的所有通道合并为一行，可多个工作/多个等待；`none`=无（单独一行、不参与统计）；旧值 `start`/`end`/空=按 id 后缀/成员名/var 兼容推断，旧配置无需修改）、`disabled`（可选，`true`=禁用；缺省=启用。仅控制前端显示与统计，后台照常采集写日志；同一组只禁用部分通道时按剩余通道合并计算） |
| `runtime` | 运行时长统计信号（顶层独立配置）：`{id, station, ip, var, member}`；可选 `varSet`、`invert`、`cond`（语义同通道） |
| `line` | 整线参数：`idealCycleSec`（理论节拍秒）、`yieldPct`（良率）、`startTime` / `endTime`（上班/下班时间） |
| `breaks` | 每日固定休息时段，如 `["10:30-10:35", "15:30-15:35"]` |
| `logging` | `retentionDays` 日志保留天数、`debounceMs` 消抖毫秒 |
| `stats` | `minCycleSec` 统计忽略短周期阈值（秒） |
| `web` | 监听地址与端口（默认 `127.0.0.1:8765`） |
| `opcua` | PLC 端口（默认 4840）、订阅周期（默认 100ms） |
| `auth` | 管理员用户名、密码哈希（PBKDF2-SHA256）与用户列表（角色 admin / engineer / operator） |

## 统计口径

- **工作 / 等待（合并口径）**：同站同组号（工作n/等待n）的所有通道合并为一行——任一工作通道 TRUE 且 任一等待通道均 FALSE = 工作；任一等待通道 TRUE（不管工作通道是否为 TRUE）或双 OFF = 等待（等待优先）；角色为「无」的通道不分组、不参与统计。判定条件（ON/OFF 极性、数值/字符串比较）在采集端把变量原始值换算为逻辑 0/1，下游统计看到的始终是逻辑值
- **报警统计仅计工作时间**：上班时间~下班时间内且运行时长统计信号为 TRUE 的时段；工作时间外的报警不计触发次数/时长/最近触发（报警事件明细保留原始段；当前报警中为实时状态）
- **周期 / 产量**：合并状态一次 工作(1) → 等待(0) 为一个完整工作段 = 一次周期，每完成一次计 1 件；工作段用时或「上次结束→本次开始」小于 `minCycleSec` 的短周期不计
- **等待时间**：上一次工作段结束 → 下一次工作段开始的间隔（等待通道 TRUE 或双 OFF 的时段）；首次开始无等待
- **报警统计**：触发次数 = 报警通道 0→1 次数，累计时长 = 报警持续时长；按小时报警 = 触发时刻所在小时的次数之和，时长与小时的重叠时长（跨小时切分、多报警同时各自累计）
- **休息扣除**：周期、等待、计时、瓶颈节拍、当日工时与报表统计统一扣除固定休息时段与关灯休息时段（运行时长统计信号为 FALSE 的区间）重叠的时间
- **OEE**：`下线数量（主图最后一个通道所在站）÷（运行时长 ÷ 理论节拍）× 良率%`；按小时 OEE = 该小时下线站产量 ÷（该小时运行时长 ÷ 理论节拍）× 良率%；分站 OEE（仅导出报表）= 站当日产量 ÷（运行时长 ÷ 理论节拍）× 良率%
- **瓶颈站点**：今日平均节拍最长的站点

## 项目结构

```
ct-cycle-monitor/
├── app/
│   ├── ct_monitor.py          采集服务（OPC UA 订阅 + 日志 + Web/WS + 报表接口）
│   ├── exporter.py            Excel 报表导出（openpyxl）
│   ├── ct-wave.html           单页前端（Canvas，无外部依赖）
│   ├── config.default.json    配置模板（空站点骨架）
│   ├── requirements.txt       asyncua / aiohttp / openpyxl
│   └── run_dev.bat            Windows 一键启动（开发）
├── docs/
│   ├── USER_GUIDE.md          操作手册
│   ├── DESIGN.md              架构、协议、数据模型与可靠性设计
│   └── images/                界面截图
├── examples/
│   └── config.example.json    配置结构示例（占位 IP / 变量名）
├── scripts/
│   ├── test_export.py         报表导出自测
│   ├── test_invert_varset.py  判定条件 / 变量集 / 递归变量树自测
│   ├── test_restart_baseline.py 重启/对账回归自测
│   └── test_ws.mjs            WebSocket 协议自测（Node 22+）
├── LICENSE                    BSL 1.1（商用需授权，到期转 Apache 2.0）
└── README.md
```

## 自测

```bash
# Excel 报表导出自测（需要 openpyxl）
uv run --with asyncua --with aiohttp --with openpyxl python scripts/test_export.py

# 重启基线/状态一致性回归自测
uv run --with asyncua --with aiohttp python scripts/test_restart_baseline.py

# 判定条件 / 变量集 / 递归变量树自测（内存假 OPC UA，不连真实 PLC）
uv run --with asyncua --with aiohttp python scripts/test_invert_varset.py

# WebSocket 协议自测（需服务已启动）
node scripts/test_ws.mjs ws://127.0.0.1:8765/ws 5000
```

## 打包为 exe（可选）

使用 PyInstaller 打包时需把以下内容一并带上：

- 数据文件：`ct-wave.html`、`config.default.json`
- Python 依赖：`asyncua`、`aiohttp`、`openpyxl`（含其子模块与数据，可用 `--collect-all`）

`config.json` 与 `logs/` 放在 exe 同级目录；程序首次运行缺失 `config.json` 时会从内置模板生成。

## 安全与使用说明

- 采集服务**只读订阅** PLC 信号，不实现写节点；默认只监听本机 `127.0.0.1:8765`
- 密码仅存储 PBKDF2-SHA256 哈希，不存明文；配置修改需登录并按角色授权，服务端逐项校验
- 当前源码中的内置管理员用户名与初始密码生成逻辑为固定写死（`ct_monitor.py` 中 `BUILTIN_ADMIN` / `hash_password(...)`），仅适合演示与内部部署；**正式对外部署前请自行修改管理员账号与初始密码逻辑**（文档不列出默认密码，账号密码问题请联系王瑞祥）
- 生产环境请结合现场网络隔离部署，不要把 `8765` 端口直接暴露到公网

---

## 相关文章

- CSDN 博客：<https://blog.csdn.net/ruierx>

---

## License

[Business Source License 1.1](LICENSE)

- 非生产用途（个人学习、研究、测试评估等）免费；**任何商业用途（包括企业/商业组织内部使用、部署到生产线、二次开发后商用、对外销售或提供服务）均需事先取得作者（RayWang1996 / 王瑞祥）的书面授权**
- 自 v2.0（2026-12-22）起适用 BSL 1.1；Change Date（2030-12-22）后自动转为 Apache License 2.0
- 旧版本 v1.0–v1.4 已下架，不再提供下载
- 商业授权请联系：GitHub @RayWang1996
