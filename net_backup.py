# -*- coding: utf-8 -*-
"""
网络设备配置备份工具 —— 华为 / 华三 / 迪普 / 中兴 / 友坤(汇聚分流)

本版改动：
  1) 新增「友坤」汇聚分流设备支持，只备份 3 条命令：
       show running-config / show port verbose / show port statistics
  2) 支持多线程并发备份（--threads），多台设备并行，明显快于逐台串行。
  3) 去掉乱码清洗逻辑，回显原样保存，配置能看懂即可。
  4) 备份输出到「指定文件夹\\YYYYMMDD」日期级目录（如 D:\\backup\\20261214），
     只带年月日；同一天多次运行覆盖同名文件。
  5) 每台设备只输出一个 TXT 文件，命名规则为「IP_设备名称.txt」；
     设备名称优先自动抓取（sysname / hostname），抓不到用表格名称列，再没有用 IP。

性质：只读。只执行下列 display / show 查询命令并写本地文件。
      不修改设备配置，不执行 save / commit / write，不执行 enable，
      不使用 enpassword 特权密码。

依赖：pip install netmiko openpyxl

用法：
  python net_backup.py                                  # 扫描脚本同目录 resource*.xlsx
  python net_backup.py --outdir D:/backup               # 指定备份根目录
  python net_backup.py resourceHW.xlsx --outdir D:/backup
  python net_backup.py --threads 10                    # 10 线程并发，默认 5
  python net_backup.py --threads 1                     # 单线程=回到逐台串行
  python net_backup.py --dry-run                       # 只打印计划，不登录设备
  python net_backup.py --delay 0.5                     # 每台线程启动间隔秒数

设备名称抓取顺序（--name-source 可改）：
  auto    ：先抓回显 sysname/hostname，抓不到用表格「设备名称」列（默认）
  device  ：只抓回显
  xlsx    ：只用表格名称列

安全说明：
  - 只执行 COMMANDS 里列出的命令，一条不多。
  - screen-length 0 temporary / screen-length disable 仅当前会话生效，不写配置。
  - 账号密码只来自 xlsx，不硬编码、不打印。
"""

import argparse
import csv
import glob
import os
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from threading import Lock

try:
    from netmiko import ConnectHandler
    from netmiko import exceptions as nm_exc
except ImportError:
    sys.exit("缺少 netmiko，请先执行：pip install netmiko")

try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit("缺少 openpyxl，请先执行：pip install openpyxl")


# ---------------------------------------------------------------------------
# 1. 命令表 —— 严格按需求清单，只执行这些命令
#    device_type 是 netmiko 的驱动名（用哪套语法跟设备对话）
#    paging 为 None 表示该品牌不执行任何分屏命令
#    role_tasks 是按「角色」附加的只读命令，当前仅 firewall 角色有内容；
#    交换机/路由器不执行这些命令，避免对交换机跑防火墙命令产生无谓 FAIL
# ---------------------------------------------------------------------------
COMMANDS = {
    "huawei": {
        "desc": "华为 路由器/防火墙/交换机",
        "netmiko": "huawei_vrp",          # 连不上改 huawei / huawei_vrpv8
        "paging": "screen-length 0 temporary",
        "encoding": "gbk",                # 华为 VRP 中文回显多为 GBK；乱码可 --encoding 覆盖
        "name_cmd": "display current-configuration | include sysname",
        "tasks": [
            ("01_running-config", "display current-configuration"),
            ("02_lldp",           "display lldp neighbor brief"),
            ("03_int-brief",      "display interface brief"),
            ("04_ip-int-brief",   "display ip interface brief"),
            ("05_routing-table",  "display ip routing-table"),
        ],
        # 仅「防火墙」角色额外执行；CE 系列交换机不跑，避免无谓 FAIL
        "role_tasks": {
            "firewall": [
                ("06_acl-all", "display acl all"),
                ("06_zone",    "display zone"),
            ],
        },
    },
    "h3c": {
        "desc": "华三 路由器/防火墙/交换机",
        "netmiko": "hp_comware",
        "paging": "screen-length disable",   # 华三 Comware 标准命令
        "encoding": "utf-8",             # 华三 Comware 中文回显多为 UTF-8；乱码可 --encoding 覆盖
        "name_cmd": "display current-configuration | include sysname",
        "tasks": [
            ("01_running-config", "display current-configuration"),
            ("02_lldp",           "display lldp neighbor list"),
            ("03_int-brief",      "display interface brief"),
            ("04_ip-int-brief",   "display ip interface brief"),
            ("05_routing-table",  "display ip routing-table"),
        ],
        # 仅「防火墙」角色额外执行；交换机/路由器不跑，避免无谓 FAIL
        "role_tasks": {
            "firewall": [
                ("06_object-group",      "display object-group"),
                # 按需求：华三防火墙对象策略改用 security-policy ip brief
                ("06_security-policy",   "display security-policy ip brief"),
                ("06_object-ip-address", "display object-group ip address"),
            ],
        },
    },
    "zte": {
        "desc": "中兴 交换机",
        "netmiko": "zte_zxros",
        "paging": None,
        "encoding": "utf-8",
        "name_cmd": "show running-config | include hostname",
        "tasks": [
            ("01_running-config",        "show running-config"),
            ("02_running-config-static", "show running-config static"),
            ("03_lldp",                  "show lldp neighbor brief"),
            ("04_ip-int-brief",          "show ip interface brief"),
            ("05_int-brief",             "show interface brief"),
        ],
        "role_tasks": {},
    },
    "dptech": {
        "desc": "迪普 防火墙/IPS (Conplat)",
        "netmiko": "generic_termserver",   # 尖括号提示符 <ESN-..> 下 cisco_ios 会把命令送进 telnet 子层
        # 设备 `terminal ?` 只有 debugging/line/monitor，没有 length，故用 terminal line 0 关分屏
        "paging": "terminal line 0",
        "encoding": "utf-8",
        "name_cmd": "show running-config | include sysname",
        "tasks": [
            ("01_running-config",  "show running-config"),
            ("02_ip-int-brief",    "show ip interface brief"),
            ("03_interface-status","show interface status"),
            ("04_lldp-neighbors",  "show lldp neighbors"),
            ("05_ip-route",        "show ip route"),
        ],
        "role_tasks": {},
    },
    "youkun": {
        "desc": "友坤 汇聚分流设备",
        "netmiko": "cisco_ios",
        "paging": None,
        "encoding": "utf-8",
        "name_cmd": None,           # 友坤无 hostname 字段，主机名从登录提示符抓
        "tasks": [
            ("01_running-config",  "show running-config"),
            ("02_port-verbose",    "show port verbose"),
            ("03_port-statistics", "show port statistics"),
        ],
        # 这三条回显都很长且分块到达，必须走 send_cmd_drain 读尽，
        # 否则 netmiko 在第一块就命中提示符，只剩 [USER] / [PORT] 一行
        "raw_cmds": ["show running-config", "show port verbose", "show port statistics"],
        "role_tasks": {},
    },
}


# xlsx 的 type 列可写品牌中文/简称/驱动名，统一归一到上面 key
BRAND_ALIASES = {
    "huawei": "huawei", "hw": "huawei", "华为": "huawei",
    "huaweivrp": "huawei", "huaweivrpv8": "huawei", "huawei_olt": "huawei",
    "h3c": "h3c", "hp": "h3c", "hpcomware": "h3c", "comware": "h3c", "华三": "h3c",
    "zte": "zte", "zxros": "zte", "ztezxros": "zte", "中兴": "zte",
    "dptech": "dptech", "dp": "dptech", "dpos": "dptech", "迪普": "dptech",
    "youkun": "youkun", "yk": "youkun", "友坤": "youkun", "汇聚": "youkun",
    "汇聚分流": "youkun",
    "ciscoeios": "dptech", "cisco_ios": "dptech",   # 借用 cisco_ios 驱动时按迪普 show 风格兜底
}

# 表头名称映射：认真实表(ip/type/protocol/port/...)，也认简化表(品牌/类型/端口/...)
def _norm(s):
    return re.sub(r"[\s_\-（）()]+", "", str(s or "")).lower()

HEADER_ALIASES = {
    "ip":       ["ip", "host", "ip地址", "管理ip", "设备ip", "mgmtip", "address"],
    "name":     ["name", "设备名称", "名称", "设备名", "hostname", "devicename", "设备"],
    "type":     ["type", "品牌", "设备品牌", "设备类型", "brand", "vendor", "厂家"],
    "role":     ["role", "角色", "设备角色", "型号角色", "设备型号角色", "防火墙交换机"],
    "protocol": ["protocol", "协议", "登录协议"],
    "port":     ["port", "端口", "ssh端口", "sshport"],
    "username": ["username", "用户名", "用户", "user"],
    "password": ["password", "登录密码", "密码", "口令", "passwd"],
    # 注意：不读取 enpassword / 特权密码列
}

# 角色归一：防火墙 / 交换机 / 路由器（决定该设备是否执行对象组/安全策略命令）
ROLE_ALIASES = {
    "firewall": "firewall", "fw": "firewall", "防火墙": "firewall",
    "安全设备": "firewall", "ips": "firewall",
    "switch": "switch", "sw": "switch", "交换机": "switch", "三层交换机": "switch",
    "router": "router", "rt": "router", "路由器": "router", "出口路由": "router",
}


def resolve_role(raw_role, brand, dev_name):
    """确定设备角色：显式「角色」列优先 > 名称推断 > 默认 switch"""
    raw = str(raw_role or "").strip()
    key = _norm(raw)
    if key in ROLE_ALIASES:
        return ROLE_ALIASES[key]
    for alias, role in ROLE_ALIASES.items():
        if len(alias) >= 2 and alias in key:
            return role
    # 兜底推断：名称里带 FW / 防火墙 视为防火墙
    blob = "%s %s" % (dev_name or "", raw)
    if re.search(r"(?i)\bfw\b|防火墙", blob):
        return "firewall"
    return "switch"


CMD_TIMEOUT = 60       # 单条命令最长等待秒数
TELNET_SUFFIX = "_telnet"
DEFAULT_ENCODING = "utf-8"
ENCODING_AUTO = "auto"

# telnet 驱动名不能靠拼接：netmiko 没有 huawei_vrp_telnet，华为应为 huawei_telnet
TELNET_DRIVER = {
    "huawei_vrp": "huawei_telnet",
    "huawei": "huawei_telnet",
    "huawei_vrpv8": "huawei_telnet",
    "hp_comware": "hp_comware_telnet",
    "h3c_comware": "hp_comware_telnet",
    "zte_zxros": "zte_zxros_telnet",
    "cisco_ios": "cisco_ios_telnet",
    "generic_termserver": "generic_termserver_telnet",
    "generic": "generic_telnet",
}

# 协议列常见拼写归一，避免 telney / ssh2 之类让整台设备失败
PROTOCOL_ALIASES = {
    "telney": "telnet", "telent": "telnet", "tenlnet": "telnet",
    "telnet": "telnet", "ssh": "ssh", "ssh2": "ssh", "stelnet": "ssh",
    "sftp": "ssh",
}


def resolve_device_type(dtype, proto):
    """按协议选择驱动；telnet 走映射表，不再无脑拼 _telnet"""
    p = PROTOCOL_ALIASES.get(str(proto or "").strip().lower(), str(proto or "ssh").strip().lower())
    if p == "telnet":
        return TELNET_DRIVER.get(dtype, dtype + TELNET_SUFFIX)
    return dtype


def is_transient_error(exc):
    """判断是否为可重试的瞬时错误（认证失败/命令不支持不重试）"""
    msg = str(exc)
    tokens = ("No existing session", "Channel closed", "Pattern not detected",
              "ReadTimeout", "Socket is closed", "Connection reset")
    return any(t in msg for t in tokens)

# 打印锁：多线程下保证一行日志不被打断
_print_lock = Lock()


def log(msg):
    with _print_lock:
        print(msg, flush=True)


def match_header(text):
    n = _norm(text)
    if not n:
        return None
    for key, aliases in HEADER_ALIASES.items():          # 先全等
        if n in [_norm(a) for a in aliases]:
            return key
    for key, aliases in HEADER_ALIASES.items():          # 再包含
        if any(_norm(a) and _norm(a) in n for a in aliases):
            return key
    return None


def load_known_types(script_dir):
    """读取同目录 兼容列表.txt，用于判断 type 列是否已是合法 netmiko 驱动名"""
    path = os.path.join(script_dir, "兼容列表.txt")
    if not os.path.exists(path):
        return set()
    with open(path, encoding="utf-8", errors="ignore") as f:
        return {ln.strip().lower() for ln in f if ln.strip()}


def resolve_brand(raw_type, known_types):
    """返回 (brand_key, netmiko驱动名)；无法识别返回 (None, None)"""
    raw = str(raw_type or "").strip()
    key = _norm(raw)
    if key in BRAND_ALIASES:
        brand = BRAND_ALIASES[key]
        return brand, COMMANDS[brand]["netmiko"]
    # 兼容「华为-路由器」「迪普防火墙」「华三交换机」「友坤汇聚」这类带设备角色的写法
    for alias, brand in BRAND_ALIASES.items():
        if len(alias) >= 2 and alias in key:
            return brand, COMMANDS[brand]["netmiko"]
    lower = raw.lower()
    if lower in known_types or lower in {c["netmiko"] for c in COMMANDS.values()}:
        if "huawei" in lower:
            brand = "huawei"
        elif "comware" in lower or "h3c" in lower or "hp_" in lower:
            brand = "h3c"
        elif "zte" in lower or "zxros" in lower:
            brand = "zte"
        elif "youkun" in lower:
            brand = "youkun"
        else:
            brand = "dptech"    # 其他驱动：按迪普 show 风格兜底
        return brand, lower
    return None, None


def read_devices_from_xlsx(path, known_types):
    """按表头名称取数，不依赖列字母顺序"""
    devices = []
    try:
        wb = load_workbook(path, data_only=True)
    except Exception as e:
        log("[跳过] 打不开 %s：%s" % (path, e))
        return devices

    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        headers = rows[0]
        colmap = {}
        for idx, h in enumerate(headers):
            k = match_header(h)
            if k and k not in colmap:
                colmap[k] = idx

        if "ip" not in colmap:
            log("[跳过] %s/%s 未找到 IP 列。识别到的表头：%s"
                % (os.path.basename(path), ws.title, [str(x) for x in headers if x]))
            continue
        log("[读取] %s/%s  识别列：%s"
            % (os.path.basename(path), ws.title,
               {k: colmap[k] + 1 for k in sorted(colmap)}))

        def cell(row, key, default=None):
            i = colmap.get(key)
            if i is None or i >= len(row):
                return default
            v = row[i]
            return default if v is None else v

        for r in rows[1:]:
            host = str(cell(r, "ip", "") or "").strip()
            if not host or not re.match(r"^\d+\.\d+\.\d+\.\d+$", host):
                continue
            brand, dtype = resolve_brand(cell(r, "type"), known_types)
            if not dtype:
                log("  [跳过] %s：type 无法识别（%s）" % (host, cell(r, "type")))
                continue
            raw_proto = str(cell(r, "protocol", "ssh") or "ssh").strip().lower()
            proto = PROTOCOL_ALIASES.get(raw_proto, raw_proto or "ssh")
            if raw_proto != proto:
                log("  [提示] %s 协议列 '%s' 自动纠正为 '%s'" % (host, raw_proto, proto))
            port = cell(r, "port", 22)
            try:
                port = int(port)
            except (TypeError, ValueError):
                port = 22 if proto == "ssh" else 23

            dev_name = str(cell(r, "name", "") or "").strip()
            dev = {
                "host": host,
                "name": dev_name,                                  # 表格里的设备名称（兜底用）
                "role": resolve_role(cell(r, "role"), brand, dev_name),  # 角色：防火墙/交换机/路由器
                "device_type": resolve_device_type(dtype, proto),
                "username": str(cell(r, "username", "") or ""),
                "password": str(cell(r, "password", "") or ""),
                "port": port,
                "protocol": proto,
                "brand": brand,
                "brand_raw": str(cell(r, "type", "") or ""),
            }
            devices.append(dev)
    return devices


def build_prompt_pattern(conn):
    """根据设备实际提示符构造结束符正则。

    借用 cisco_ios 驱动连迪普/友坤时，netmiko 默认的 Cisco 提示符正则
    不认迪普的「<ESN-19F-DP-IPS>」这类尖括号提示符，导致每条命令都
    "Pattern not detected" 超时。这里用设备真实提示符放宽匹配：
      <xxx>  [xxx]  xxx#  xxx>  以及末尾的 --More-- 页面提示。
    """
    base = ""
    try:
        base = (getattr(conn, "base_prompt", "") or getattr(conn, "host", "") or "")
        base = str(base).strip()
    except Exception:
        base = ""
    # 提示符里可能含正则元字符，先转义
    esc = re.escape(base) if base else ""
    alts = []
    if esc:
        alts += [r"[<\[]" + esc + r"[>\]]\s*$",
                 r"^\s*" + esc + r"[#>]\s*$"]
    # 通用兜底：任意尖括号/方括号提示符、Cisco 风格 # / > 提示符
    alts += [r"[<\[][^\]\r\n>]{1,64}[>\]]\s*$",
             r"^\s*[^\s\r\n\[\]<>]{1,64}[#>]\s*$",
             r"--\s*More\s*--", r"--\s*Moar\s*--"]
    return "|".join(alts)


def _strip_ansi(text):
    """去掉 SSH 终端的控制序列与回车符，便于正则匹配提示符"""
    if not text:
        return text
    text = text.replace("\r", "")
    return re.sub(r"\x1b\[[0-?]*[ -/]*[@-~]|\x1b\][^\x07]*\x07", "", text)


def send_cmd_drain(conn, command, read_timeout=90, tail_pat=None):
    """友坤专用：读尽原始通道，不依赖 netmiko 的提示符正则。

    友坤 show running-config / show port verbose 一次吐出上万字节，
    Paramiko 分块到达，netmiko 在第一块里命中提示符就返回，
    导致回显只剩第一个段落标记（[USER] / [PORT]）。
    这里改为循环读直到「命中结束提示符」或「连续空读」，把所有分块拼全。
    """
    last = None
    for attempt in range(3):
        try:
            conn.write_channel(command + "\r")
            time.sleep(0.5)
            buf = ""
            deadline = time.time() + read_timeout
            stable = 0
            while time.time() < deadline:
                chunk = conn.read_channel()
                if chunk:
                    buf += chunk
                    stable = 0
                    if tail_pat and re.search(tail_pat, _strip_ansi(buf)):
                        time.sleep(0.5)          # 收尾包
                        buf += conn.read_channel()
                        break
                else:
                    stable += 1
                    if stable >= 8:              # 连续空读，视为结束
                        break
                    time.sleep(0.25)
            out = _strip_ansi(buf)
            # 去掉首行命令回显与末行提示符，保留中间全部段落与空行
            lines = out.split("\n")
            if lines and command.replace(" ", "") in lines[0].replace(" ", ""):
                lines = lines[1:]
            while lines and not lines[-1].strip():
                lines.pop()
            if lines and tail_pat and re.search(tail_pat, lines[-1]):
                lines.pop()
            return "\n".join(lines).strip()
        except Exception as e:
            last = e
            if attempt < 2 and is_transient_error(e):
                time.sleep(1.5 * (attempt + 1))
                continue
            raise
    raise last


def send_cmd(conn, command, expect_string=None, retries=2, strip=True):
    """兼容 netmiko 3.x / 4.x 的超时参数差异；可指定提示符正则。
    瞬时错误（No existing session / Channel closed / Pattern not detected）
    自动重试，避免 VTY 争抢时整台设备失败。
    strip=False 时关闭 netmiko 的回显清理（strip_prompt/strip_command），
    原样保留空行与段落标记——友坤 show running-config 必须用它，否则
    遇到 [USER] 后的连续空行会被提前截断，只剩一个 [USER]。"""
    kwargs = {}
    if expect_string:
        kwargs["expect_string"] = expect_string
    if not strip:
        kwargs["strip_prompt"] = False
        kwargs["strip_command"] = False
    last = None
    for i in range(retries + 1):
        try:
            try:
                return conn.send_command(command, read_timeout=CMD_TIMEOUT, **kwargs)
            except TypeError:
                return conn.send_command(command, delay_factor=6,
                                         max_loops=CMD_TIMEOUT * 2, **kwargs)
        except Exception as e:
            last = e
            if i < retries and is_transient_error(e):
                log("    重试 %s（第 %d 次）：%s" % (command, i + 1, str(e)[:80]))
                time.sleep(1.5 * (i + 1))
                continue
            raise
    raise last


def resolve_encoding(brand, cli_encoding):
    """auto 时取品牌默认编码（华为 gbk，其余 utf-8）；否则用命令行值覆盖全部设备"""
    if cli_encoding and cli_encoding.lower() != ENCODING_AUTO:
        return cli_encoding
    return COMMANDS.get(brand, {}).get("encoding", DEFAULT_ENCODING)


def set_conn_encoding(conn, encoding):
    """把 netmiko 连接的解码编码设为指定值"""
    if not encoding:
        return
    try:
        conn.encoding = encoding
        ch = getattr(conn, "channel", None) or getattr(conn, "remote_conn", None)
        if ch is not None and hasattr(ch, "encoding"):
            try:
                ch.encoding = encoding
            except Exception:
                pass
    except Exception as e:
        log("    提示：设置编码 %s 失败（不影响备份）：%s" % (encoding, str(e)[:100]))


def looks_failed(output):
    """识别命令不支持的回显（不抛异常的那种）"""
    low = (output or "").lower()
    for token in ("unrecognized command", "invalid input", "unknown command",
                  "command not found", "% error:", "error: unrecognized"):
        if token in low:
            return True
    return False


def parse_device_name(output):
    """从回显里抓 sysname / hostname 作为设备名称"""
    if not output:
        return ""
    m = re.search(r"^\s*sysname\s+([^\s\r\n]+)", output, re.M | re.I)
    if m:
        return m.group(1).strip()
    m = re.search(r"^\s*hostname\s+([^\s\r\n]+)", output, re.M | re.I)
    if m:
        return m.group(1).strip()
    return ""


def safe_filename(text):
    """将文本处理为安全文件名片段"""
    name = re.sub(r'[\\/:*?"<>|\s]', "_", str(text or "")).strip("._")
    return name


def build_filename(ip, name):
    """文件名规则：IP_设备名称.txt；无设备名称时退化为 IP.txt"""
    ip_part = safe_filename(ip) or "unknown"
    name_part = safe_filename(name)
    if name_part:
        return ip_part + "_" + name_part + ".txt"
    return ip_part + ".txt"


# ---------------------------------------------------------------------------
# 2. 单设备备份：所有命令回显写入同一个「IP_设备名称.txt」
#    该函数会被线程池并发调用，必须只依赖入参、用 log() 打印、不共享可变状态
# ---------------------------------------------------------------------------
def backup_one(dev, run_dir, dry_run, name_source="auto", encoding=ENCODING_AUTO):
    """返回 (成功条数, 失败条数, 明细行列表)；明细行不含任何密码"""
    cfg = COMMANDS[dev["brand"]]
    ip = dev["host"]
    details = []
    enc = resolve_encoding(dev["brand"], encoding)
    # 主命令 + 该「角色」专属命令（交换机/路由器无 role_tasks，只跑主命令）
    role = dev.get("role", "switch")
    all_tasks = list(cfg["tasks"]) + list(cfg.get("role_tasks", {}).get(role, []))
    cmds = ([("00_paging", cfg["paging"])] if cfg["paging"] else []) + all_tasks

    resolved_name = dev.get("name", "") if name_source in ("auto", "xlsx") else ""
    output_file = os.path.join(run_dir, build_filename(ip, resolved_name))

    if dry_run:
        log("  [DRY-RUN] %s (%s, %s:%s) -> %s" %
            (ip, cfg["desc"], dev["protocol"], dev["port"], output_file))
        for name, cmd in cmds:
            tag = "(仅当前会话，不写入文件)" if name == "00_paging" else cmd
            log("      %-32s <=  %s" % (tag, cmd))
        return len(all_tasks), 0, details

    conn_params = {
        "device_type": dev["device_type"],
        "host": ip,
        "username": dev["username"],
        "password": dev["password"],
        "port": dev["port"],
        "fast_cli": False,
        "timeout": 15,
        # VTY 争抢/握手慢时报 No existing session，显式给出连接超时
        "conn_timeout": 20,
        "banner_timeout": 20,
        "auth_timeout": 20,
    }

    ok = fail = 0
    dev_name_from_device = ""

    try:
        os.makedirs(run_dir, exist_ok=True)
        log("  登录 %s ...（驱动 %s）" % (ip, dev["device_type"]))

        # 登录本身也可能因 VTY 满/瞬时通道错误失败，重试 2 次
        conn = None
        last_login_err = None
        for attempt in range(3):
            try:
                conn = ConnectHandler(**conn_params)
                break
            except Exception as e:
                last_login_err = e
                if attempt < 2 and is_transient_error(e):
                    log("  %s 登录重试（第 %d 次）：%s" % (ip, attempt + 1, str(e)[:80]))
                    time.sleep(2.0 * (attempt + 1))
                    continue
                raise
        if conn is None:
            raise last_login_err

        with conn:
            conn.global_delay_factor = 1
            set_conn_encoding(conn, enc)
            # 迪普/友坤借用 cisco_ios 驱动，提示符是「<ESN-xxx>」而非 Cisco 风格，
            # 需放宽 expect_string，否则每条命令都会 Pattern not detected 超时
            need_loose_prompt = dev["brand"] in ("dptech", "youkun") or \
                str(dev["device_type"]).startswith("cisco_")
            expect_re = build_prompt_pattern(conn) if need_loose_prompt else None
            if expect_re:
                log("    %s 已启用宽松提示符匹配（提示符类设备）" % ip)
            log("    %s 回显编码：%s" % (ip, enc))

            if cfg["paging"]:
                try:
                    send_cmd(conn, cfg["paging"], expect_re)
                    log("    %s %-24s OK (会话级)" % (ip, cfg["paging"]))
                except Exception as e:
                    log("    %s 提示：分屏命令执行失败（不影响备份）：%s" % (ip, str(e)[:120]))

            # --- 自动抓取设备名称 ---
            if name_source in ("auto", "device") and cfg.get("name_cmd"):
                try:
                    name_out = send_cmd(conn, cfg["name_cmd"])
                    dev_name_from_device = parse_device_name(name_out)
                    if dev_name_from_device:
                        log("    %s 设备名称：%s（自动抓取）" % (ip, dev_name_from_device))
                    else:
                        log("    %s 设备名称：未抓取到，使用表格名称/仅 IP" % ip)
                except Exception as e:
                    log("    %s 提示：抓取设备名称失败（不影响备份）：%s" % (ip, str(e)[:120]))

            # 友坤无 name_cmd：从登录提示符抓（如 YK-NTS2200-SJZ-YSN-fenliu1#）
            if not dev_name_from_device and dev["brand"] == "youkun":
                try:
                    prompt_out = send_cmd(conn, "\r", strip=False)
                    m = re.search(r"([A-Za-z0-9][A-Za-z0-9\-_]*)[>#]\s*$", prompt_out or "")
                    if m:
                        dev_name_from_device = m.group(1).strip()
                        log("    %s 设备名称：%s（提示符抓取）" % (ip, dev_name_from_device))
                except Exception as e:
                    log("    %s 提示：提示符抓取名称失败（不影响备份）：%s" % (ip, str(e)[:120]))

            if dev_name_from_device:
                final_name = dev_name_from_device
            elif name_source == "device":
                final_name = ""
            else:
                final_name = dev.get("name", "")
            output_file = os.path.join(run_dir, build_filename(ip, final_name))

            # 用与回显相同编码写文件；utf-8 时带 BOM 便于 Windows 打开
            file_enc = enc if enc.lower() != "utf-8" else "utf-8-sig"
            with open(output_file, "w", encoding=file_enc, errors="replace") as f:
                f.write("设备IP: %s\n" % ip)
                f.write("设备名称: %s\n" % (final_name or "(未提供)"))
                f.write("设备品牌: %s\n" % dev["brand_raw"])
                f.write("登录协议: %s\n" % dev["protocol"])
                f.write("登录端口: %s\n" % dev["port"])
                f.write("设备类型: %s\n" % dev["device_type"])
                f.write("备份时间: %s\n" % datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
                f.write("=" * 72 + "\n\n")

                for name, cmd in all_tasks:
                    status, note = "OK", ""

                    try:
                        raw = cmd in cfg.get("raw_cmds", [])
                        if raw:
                            output = send_cmd_drain(conn, cmd, tail_pat=expect_re)
                        else:
                            output = send_cmd(conn, cmd, expect_re, strip=True)

                        if looks_failed(output):
                            status, note = "FAIL", "命令不被支持，请核对设备实际命令"

                        f.write("[命令] %s\n" % cmd)
                        f.write("[名称] %s\n" % name)
                        f.write("[状态] %s\n" % status)
                        if note:
                            f.write("[提示] %s\n" % note)
                        f.write("[时间] %s\n" % datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
                        f.write("-" * 72 + "\n")
                        f.write((output or "") + "\n")
                        f.write("=" * 72 + "\n\n")
                        f.flush()

                        ok += 1 if status == "OK" else 0
                        fail += 1 if status == "FAIL" else 0
                        log("    %s %-28s %s (%d 字节)" % (ip, cmd, status, len(output or "")))

                    except Exception as e:
                        status = "ERROR"
                        note = str(e)[:200]
                        fail += 1

                        f.write("[命令] %s\n" % cmd)
                        f.write("[名称] %s\n" % name)
                        f.write("[状态] %s\n" % status)
                        f.write("[错误] %s\n" % note)
                        f.write("=" * 72 + "\n\n")
                        f.flush()

                        log("    %s %-28s %s %s" % (ip, cmd, status, note))

                    details.append([
                        ip, final_name, dev.get("name", ""), dev["brand_raw"],
                        dev["device_type"], dev["protocol"], dev["port"], status, cmd, note
                    ])

    except nm_exc.NetmikoAuthenticationException as e:
        log("  [失败] %s 认证失败" % ip)
        fail += len(all_tasks)
        details.append([ip, "", dev.get("name", ""), dev["brand_raw"], dev["device_type"],
                        dev["protocol"], dev["port"], "ERROR", "login",
                        "认证失败：" + str(e)[:120]])
    except nm_exc.NetmikoTimeoutException as e:
        log("  [失败] %s 不可达/超时" % ip)
        fail += len(all_tasks)
        details.append([ip, "", dev.get("name", ""), dev["brand_raw"], dev["device_type"],
                        dev["protocol"], dev["port"], "ERROR", "login",
                        "不可达/超时：" + str(e)[:120]])
    except OSError as e:
        log("  [失败] %s 写入备份文件失败：%s" % (ip, e))
        fail += len(all_tasks)
        details.append([ip, "", dev.get("name", ""), dev["brand_raw"], dev["device_type"],
                        dev["protocol"], dev["port"], "ERROR", "write", str(e)[:200]])
    except Exception as e:
        log("  [失败] %s %s" % (ip, str(e)[:160]))
        fail += len(all_tasks)
        details.append([ip, "", dev.get("name", ""), dev["brand_raw"], dev["device_type"],
                        dev["protocol"], dev["port"], "ERROR", "login", str(e)[:200]])

    return ok, fail, details


def main():
    ap = argparse.ArgumentParser(
        description="华为/华三/迪普/中兴/友坤 配置只读备份（多线程，日期级目录，IP_设备名称.txt）")
    ap.add_argument("files", nargs="*", help="xlsx 路径，留空则扫描脚本同目录 resource*.xlsx")
    ap.add_argument("--dry-run", action="store_true", help="只打印计划，不登录设备")
    ap.add_argument("--outdir", default="./backup",
                    help="备份根目录，其下按 YYYYMMDD 建日期子目录，默认 ./backup")
    ap.add_argument("--threads", type=int, default=5,
                    help="并发线程数，默认 5；设 1 即逐台串行")
    ap.add_argument("--delay", type=float, default=0.5,
                    help="每台线程提交间隔秒数（错峰登录，避免同时打满认证），默认 0.5")
    ap.add_argument("--name-source", default="auto",
                    choices=["auto", "device", "xlsx"],
                    help="设备名称来源：auto/device/xlsx，默认 auto")
    ap.add_argument("--encoding", default=ENCODING_AUTO,
                    help="回显编码：auto=按品牌自动选（华为 gbk，其余 utf-8，默认）；"
                         "也可显式指定 gbk / utf-8 覆盖全部设备")
    args = ap.parse_args()

    script_dir = os.path.dirname(os.path.abspath(__file__))
    files = args.files or sorted(glob.glob(os.path.join(script_dir, "resource*.xlsx")))
    files = [f for f in files if not os.path.basename(f).startswith("~$")]
    if not files:
        sys.exit("没有找到 xlsx。请把表格放到脚本同目录，或用命令行参数指定路径。")

    known_types = load_known_types(script_dir)
    devices = []
    for f in files:
        devices.extend(read_devices_from_xlsx(f, known_types))
    if not devices:
        sys.exit("xlsx 里没有识别到有效设备（至少需要 ip 列和 type 列）。")

    threads = max(1, args.threads)
    day_dir = datetime.now().strftime("%Y%m%d")
    run_dir = os.path.join(os.path.abspath(args.outdir), day_dir)
    if not args.dry_run:
        os.makedirs(run_dir, exist_ok=True)

    log("=" * 60)
    log("设备总数：%d   备份目录：%s   线程：%d   DryRun：%s"
        % (len(devices), run_dir, threads, args.dry_run))
    log("输出形式：每台设备一个「IP_设备名称.txt」；名称来源：%s" % args.name_source)
    log("编码策略：%s（华为 gbk / 其余 utf-8，可 --encoding 覆盖）" % args.encoding)
    log("=" * 60)

    all_details = []
    total_ok = total_fail = 0

    if threads == 1:
        # 单线程：保持原有逐台串行行为
        for idx, dev in enumerate(devices, 1):
            log("[%d/%d] %s  %s" % (idx, len(devices), dev["host"], COMMANDS[dev["brand"]]["desc"]))
            ok, fail, details = backup_one(dev, run_dir, args.dry_run, args.name_source, args.encoding)
            total_ok += ok
            total_fail += fail
            all_details.extend(details)
            if args.delay and idx < len(devices):
                time.sleep(args.delay)
    else:
        # 多线程：线程池并发，as_completed 收集结果
        with ThreadPoolExecutor(max_workers=threads) as executor:
            future_map = {}
            for idx, dev in enumerate(devices, 1):
                log("[提交 %d/%d] %s  %s" % (idx, len(devices), dev["host"], COMMANDS[dev["brand"]]["desc"]))
                future_map[executor.submit(
                    backup_one, dev, run_dir, args.dry_run, args.name_source, args.encoding
                )] = dev
                if args.delay and idx < len(devices):
                    time.sleep(args.delay)   # 错峰提交，避免同一瞬间全部发起登录

            for future in as_completed(future_map):
                dev = future_map[future]
                try:
                    ok, fail, details = future.result()
                    total_ok += ok
                    total_fail += fail
                    all_details.extend(details)
                except Exception as e:
                    log("  [异常] %s 线程执行异常：%s" % (dev["host"], str(e)[:160]))
                    total_fail += len(COMMANDS[dev["brand"]]["tasks"])
                    all_details.append([dev["host"], "", dev.get("name", ""),
                                        dev.get("brand_raw", ""), dev.get("device_type", ""),
                                        dev.get("protocol", ""), dev.get("port", ""),
                                        "ERROR", "thread", str(e)[:200]])

    summary = os.path.join(run_dir, "summary.csv")
    if not args.dry_run:
        with open(summary, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["host", "dev_name", "name_from_xlsx", "type_raw",
                        "device_type", "protocol", "port", "status", "command", "note"])
            w.writerows(all_details)

    log("=" * 60)
    log("完成：成功 %d 条，失败 %d 条" % (total_ok, total_fail))
    if not args.dry_run:
        log("汇总：%s" % summary)
        failed_hosts = sorted({d[0] for d in all_details if d[7] != "OK"})
        if failed_hosts:
            log("需检查的设备：%s" % ", ".join(failed_hosts))
    log("=" * 60)


if __name__ == "__main__":
    main()
