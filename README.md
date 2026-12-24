# 网络设备配置备份工具（net_backup.py）

华为 / 华三 / 迪普 / 中兴 / 友坤（汇聚分流）设备配置**只读**备份工具，支持多线程并发，配合 Windows 计划任务 + bat 可实现定时自动备份。

> **性质：只读。** 仅执行 `display` / `show` 类查询命令并写入本地文件。
> 不修改设备配置，不执行 `save` / `commit` / `write`，不执行 `enable`，不使用特权密码。

---

## 一、功能特性

- **多品牌支持**：华为、华三、迪普、中兴、友坤（汇聚分流），自动按 `type` 列识别驱动
- **只读备份**：只跑命令表里列出的命令，一条不多，绝不改配置
- **多线程并发**：`--threads` 控制并发数，多台设备并行，远快于逐台串行
- **日期级目录**：备份输出到 `备份根目录\YYYYMMDD\`（如 `D:\backup\20261214`）
- **一台一文件**：命名规则 `IP_设备名称.txt`，设备名优先自动抓取（sysname/hostname）
- **角色感知**：防火墙角色会额外采集对象组/安全策略，交换机/路由器不跑这些命令，避免无谓 FAIL
- **Telnet/SSH 自适应**：按协议列自动选驱动，常见拼写错误（telney/telent 等）自动纠正
- **宽松提示符匹配**：对迪普/友坤的 `<ESN-xxx>`、`[xxx]` 尖括号/方括号提示符做了专门适配

---

## 二、环境依赖

- Python 3.7+（脚本在 Python 3.12 下验证）
- 依赖库见 `requirements.txt`

安装依赖：

```bash
pip install -r requirements.txt
```

或手动安装：

```bash
pip install netmiko openpyxl
```

---

## 三、设备清单表格（resource*.xlsx）

脚本从 Excel 表格读取设备信息。**默认扫描脚本同目录下所有 `resource*.xlsx`**，也可用命令行参数指定。

### 表头（列名可中可英，顺序随意，脚本按名称识别）

| 用途 | 可识别的列名（举例） | 必填 |
|------|---------------------|------|
| IP | ip / host / IP地址 / 管理IP / 设备IP | ✅ 必填 |
| 品牌类型 | type / 品牌 / 设备类型 / 厂家 | ✅ 必填 |
| 设备名称 | name / 设备名称 / 名称 / hostname | 选填（抓不到用 IP） |
| 角色 | role / 角色 / 设备角色（防火墙/交换机/路由器） | 选填（默认交换机） |
| 协议 | protocol / 协议（ssh / telnet） | 选填（默认 ssh） |
| 端口 | port / 端口 / SSH端口 | 选填（默认 22 / telnet 23） |
| 用户名 | username / 用户名 / 用户 | ✅ 必填 |
| 密码 | password / 密码 / 登录密码 | ✅ 必填 |

> ⚠️ 脚本**不需要** `enpassword`（特权密码）列，无需填写。

### `type` 列可写的值（大小写不敏感，自动归一）

| 品牌 | 可写 |
|------|------|
| 华为 | `huawei` / `hw` / `华为`（也兼容 `huawei_vrp`、`huawei_olt` 等） |
| 华三 | `h3c` / `hp` / `comware` / `华三` |
| 中兴 | `zte` / `zxros` / `中兴` |
| 迪普 | `dptech` / `dp` / `dpos` / `迪普` |
| 友坤 | `youkun` / `yk` / `友坤` / `汇聚` / `汇聚分流` |

也支持「华为-路由器」「迪普防火墙」「华三交换机」这类带角色的写法。

### 角色（`role` 列）说明

决定该设备是否额外采集防火墙相关命令（对象组、安全策略）：

- `firewall` / `fw` / `防火墙` / `ips` → 防火墙角色
- `switch` / `sw` / `交换机` → 交换机（默认）
- `router` / `rt` / `路由器` → 路由器

留空时脚本会按名称兜底推断（名称含 `FW`/`防火墙` 视为防火墙，否则按交换机）。

### 示例表格

| ip | name | type | role | protocol | port | username | password |
|------|------|------|------|----------|------|----------|----------|
| 10.1.1.1 | 核心交换机 | 华三 | 交换机 | ssh | 22 | admin | **** |
| 10.1.1.2 | 出口防火墙 | 迪普 | 防火墙 | ssh | 22 | admin | **** |
| 10.1.1.3 | 汇聚1 | 友坤 | 交换机 | telnet | 23 | admin | **** |

> 表格里含 `resource.xlsx` 的模板，可参照上表自建。**含密码，注意不要提交到公开仓库。**

---

## 四、命令行用法

```bash
# 扫描脚本同目录 resource*.xlsx，备份到 ./backup/YYYYMMDD
python net_backup.py

# 指定备份根目录
python net_backup.py --outdir D:/backup

# 指定表格文件
python net_backup.py resourceHW.xlsx --outdir D:/backup

# 10 线程并发（默认 5）
python net_backup.py --threads 10

# 单线程 = 逐台串行
python net_backup.py --threads 1

# 只打印执行计划，不登录设备（校对表格用）
python net_backup.py --dry-run

# 每台线程启动间隔秒数（错峰登录，避免同时打满认证），默认 0.5
python net_backup.py --delay 0.5
```

### 全部参数

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `files`（位置参数） | 扫描 `resource*.xlsx` | xlsx 路径，可多个 |
| `--outdir` | `./backup` | 备份根目录，其下按 `YYYYMMDD` 建日期子目录 |
| `--threads` | `5` | 并发线程数，设 1 即串行 |
| `--delay` | `0.5` | 每台线程提交间隔秒数（错峰登录） |
| `--name-source` | `auto` | 设备名称来源：`auto`/`device`/`xlsx` |
| `--encoding` | `auto` | 回显编码：`auto` 按品牌自动（华为 gbk，其余 utf-8），也可显式 `gbk`/`utf-8` |
| `--dry-run` | 关 | 只打印计划，不登录设备 |

### 设备名称来源（`--name-source`）

- `auto`：先抓回显 sysname/hostname，抓不到用表格名称列（默认）
- `device`：只抓回显，抓不到就留空（文件名只有 IP）
- `xlsx`：只用表格里的名称列

---

## 五、输出说明

```
D:\backup\                      # 备份根目录（--outdir）
└── 20261214\                   # 日期级目录 YYYYMMDD
    ├── 10.1.1.1_核心交换机.txt
    ├── 10.1.1.2_出口防火墙.txt
    └── 10.1.1.3_汇聚1.txt
```

每个 TXT 内含：设备元信息（IP/名称/品牌/协议/端口/备份时间）+ 每条命令的回显，逐条标注 `[命令]/[状态]/[时间]`。

- 状态：`OK`（正常）/ `FAIL`（命令不被支持）/ `ERROR`（执行异常，含错误信息）
- UTF-8 写文件带 BOM，方便 Windows 记事本直接打开
- 同一天多次运行会**覆盖**同名文件

---

## 六、Windows 计划任务 + bat 定时运行

仓库内 `run_backup.bat` 是配套的一键备份脚本，可直接被 Windows 计划任务调用。

### bat 脚本做的事

1. 切换到 `D:\backup` 工作目录
2. 调用指定 Python 解释器运行 `net_backup.py`
3. 日志写入 `D:\backup\logs\backup_YYYYMMDD_HHmm.log`
4. 记录退出码（内含按天保留日志的 `forfiles` 示例，默认注释，可按需开启）

### 使用前需修改 bat 里的路径

```bat
set PYEXE=D:\Program Files\Python312\python.exe   :: 改成你的 python.exe 路径
set XLSX=D:\backup\resource.xlsx                   :: 改成你的表格路径
:: 以及 cd /d、脚本路径、outdir 等
```

### 配置计划任务（图形界面）

1. `Win+R` → 输入 `taskschd.msc` 打开「任务计划程序」
2. 右侧「创建基本任务」→ 名称如 `网络设备配置备份`
3. 触发器：选「每天」（或按需），设置时间（如凌晨 1:00）
4. 操作：选「启动程序」
   - 程序或脚本：`D:\backup\run_backup.bat`
   - 起始于（可选）：`D:\backup`
5. 完成。在任务列表里可右键「运行」测试一次

### 配置计划任务（命令行，管理员）

```CMD 添加计划任务（管理员 CMD，一条命令，每天 23:00）：
    schtasks /create /tn "网络配置每日备份" /tr "D:\backup\run_backup.bat" /sc daily /st 23:00 /ru SYSTEM /rl HIGHEST /f
  参数说明：
    /tn  任务名
    /tr  要运行的程序或脚本（bat 路径）
    /sc daily /st 23:00   每天 23:00 触发
    /ru SYSTEM            以 SYSTEM 账户运行，不依赖是否登录
    /rl HIGHEST           最高权限，保证能写 D:\backup
    /f                    同名任务已存在时直接覆盖
```
> **建议**：把任务设为「不管用户是否登录都要运行」，并在「条件」里取消勾选「只有在计算机使用交流电源时才启动」（笔记本场景）。

---

## 七、安全说明

- **账号密码只来自 xlsx**，不硬编码、不打印到日志
- 只执行 `COMMANDS` 里列出的命令，一条不多
- `screen-length 0 temporary` / `screen-length disable` 等分屏命令**仅当前会话生效**，不写配置
- 不使用 `enable` / 特权密码

---

## 八、常见问题排错

| 现象 | 原因 / 处理 |
|------|-------------|
| `缺少 netmiko` / `缺少 openpyxl` | 执行 `pip install -r requirements.txt` |
| 某品牌每条命令都 `Pattern not detected` 超时 | 提示符识别问题，脚本已对迪普/友坤做宽松匹配；如仍异常可反馈实际提示符 |
| 中文回显乱码 | 用 `--encoding` 显式指定 `gbk` 或 `utf-8`（华为多为 gbk，华三多为 utf-8） |
| `type 无法识别` | 检查 `type` 列是否填了可识别的品牌值（见第三节） |
| 认证失败 | 核对表格用户名/密码；确认协议（ssh/telnet）与端口正确 |
| 不可达/超时 | 核对 IP 可达性、端口、ACL 是否放行管理网段 |
| 华为连不上 | 可尝试改 `COMMANDS` 里华为驱动为 `huawei` / `huawei_vrpv8` |
| bat 退出码 9001 | `D:\backup` 目录不存在 |
| bat 退出码 9002 | 配置的 `PYEXE` python.exe 路径不存在 |

---

## 九、各品牌采集的命令

> 完整以脚本 `COMMANDS` 为准，下表为默认采集项。

| 品牌 | 采集命令（display/show） |
|------|--------------------------|
| 华为 | current-configuration、lldp neighbor brief、interface brief、ip interface brief、ip routing-table（防火墙额外：acl all、zone） |
| 华三 | current-configuration、lldp neighbor list、interface brief、ip interface brief、ip routing-table（防火墙额外：object-group、security-policy ip brief、object-group ip address） |
| 中兴 | running-config、running-config static、lldp neighbor brief、ip interface brief、interface brief |
| 迪普 | running-config、ip interface brief、interface status、lldp neighbors、ip route |
| 友坤 | running-config、port verbose、port statistics |

---
