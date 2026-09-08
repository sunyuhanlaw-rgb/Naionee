#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
网页增量抓取脚本（opencli 版）
==============================
功能：
  1. 读取同目录下 input.txt，每行格式：类型 | 来源 | 主题 | 链接 | 文件夹名称 [| 附件]
     - 第 6 列填「附件」= 该链接下载网页附件（docx 优先，pdf 兜底）并转 markdown
       （附件转换完成后，原始 docx/pdf 自动移入废纸篓，可随时找回）
     - 缺省 = 网页正文抓取转 markdown
     - 类型/来源/主题留空时自动兜底（网页 / 域名 / 页面标题）
  2. 通过 opencli 打开 Chrome 访问页面，抓取正文（Markdown）
  3. 增量逻辑：
     - 从未抓取过的链接（新增）→ 直接下载
     - 抓取过的链接 → 重新抓取并与本地保存版比对
       · 内容无变化 → 跳过，不重复下载
       · 内容有变化 → 覆盖保存为最新版
     - 本地文件丢失 → 自动重新下载（沿用原命名，日期不改变）
  4. 保存到 知识库/<文件夹名称>/<类型子文件夹>/
     · 类型子文件夹命名规则：类型=法律法规 → 00-法律法规；裁判文书 → 01-裁判文书；
       问答新闻 → 02-问答新闻；合同文本 → 03-合同文本；法律文书 → 04-法律文书
       （若知识库目录下已有「NN-类型」样式的子文件夹则优先自动套用，
        否则按上面的 00-/01-/02-… 前缀规则生成；无法归类时回退 00-原始材料）
     · 命名：类型-YYYYMMDD-来源-主题.md（YYYYMMDD = 首次下载日期，保持不变）
     每个 md 含 YAML front matter（法律法规六字段：title/文号/发布日期/现行状态/
     效力层级/来源，flk 取官方接口、mofcom 等取【】结构块，取不到留空）
     同时同步写入 知识库/metadata.json（records 按文件路径索引，互为备份）
  5. 数据清洗（保存前自动执行，不改原文实质，仅提升可读性/结构化）：
     · 第一层 subprocess 调系统 sed 处理固定模式（零逻辑）：删页码/
       “第X页共X页”/出版社等页眉页脚行、删行首行尾 [1] 脚注数字标记、
       删可见乱码 �、清理行尾空白
     · 第二层 Python 处理需上下文的逻辑：中文语境统一全角标点（不误伤
       数字/编号/URL）、修复断行错乱、把 第X章/节/条 自动补成 Markdown
       标题层级、清理零宽空格/控制符/� 等；正文两段式——“章号标题+正文”
       拆分，避免标题行被正文拉得过长
  6. 超时保护：每条链接整体处理预算 3 分钟（180 秒），单条命令默认 180 秒超时；
     超时或元素未找到 → 自动跳过该条并记入失败清单，不永久阻塞
  7. 全程日志 + 汇总报告（新增/更新/无更新/失败）
     进度记录于 抓取历史.json，中断后可续跑

依赖：
  - opencli CLI（daemon + Chrome Browser Bridge 扩展）
"""

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from datetime import datetime
from urllib.parse import urlparse

# 附件转 markdown 的可选依赖（python-docx / pypdf），缺失时附件模式会给出提示
try:
    import docx as _pydocx
    import pypdf as _pypdf
    HAS_CONVERT = True
except Exception:
    _pydocx = _pypdf = None
    HAS_CONVERT = False

# ---------- 路径配置 ----------
TOOL_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_FILE = os.path.join(TOOL_DIR, "input.txt")
HISTORY_FILE = os.path.join(TOOL_DIR, "抓取历史.json")
KB_ROOT = "/Users/JennySun/Desktop/知识库"
LEGACY_SUB_FOLDER = "00-原始材料"   # 兜底（老位置/无法归类时）
SESSION = "scraper"
LOG_LINES = []  # 汇总日志缓存
ERROR_LOG = os.path.join(TOOL_DIR, "抓取错误.log")  # 超时/元素未找到等错误追加记录

# 每条链接整体处理时间预算（秒）：超时自动跳过，防止永久阻塞
TASK_TIMEOUT = 180

# 类型 → 子文件夹名称前缀顺序（法律法规放 00-，裁判文书 01-，以此类推）
# 若知识库目标文件夹里已存在「NN-类型名」子文件夹则优先复用，否则按此顺序/名称生成
TYPE_FOLDER_ORDER = ["法律法规", "裁判文书", "问答新闻", "合同文本", "法律文书"]


# ---------- 日志与错误记录 ----------
def log(msg=""):
    line = str(msg)
    print(line)
    LOG_LINES.append(line)


def record_error(msg):
    """把超时/元素未找到等错误以时间戳追加到 抓取错误.log，避免永久阻塞时丢失线索。"""
    try:
        with open(ERROR_LOG, "a", encoding="utf-8") as f:
            f.write("[%s] %s\n" % (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), msg))
    except Exception:
        pass


# ---------- 超时保护 ----------
# 每条任务整体预算默认 3 分钟；期间每条 opencli 命令不得超 180 秒
CMD_TIMEOUT = 180          # 单条命令超时上限（秒）
_TASK_DEADLINE = None      # 当前任务的绝对截止时间（time.time()）


def set_task_timeout(seconds=TASK_TIMEOUT):
    """进入一条任务时设置整体时限。"""
    global _TASK_DEADLINE
    _TASK_DEADLINE = time.time() + seconds


def clear_task_timeout():
    """任务结束/跳过时清除时限，避免影响下一条。"""
    global _TASK_DEADLINE
    _TASK_DEADLINE = None


def _time_left():
    """剩余可用秒数；未设任务时限时返回 None。"""
    if _TASK_DEADLINE is None:
        return None
    left = _TASK_DEADLINE - time.time()
    return left if left > 0 else 0


def run_opencli(args, timeout=None, cwd=None):
    """执行 opencli 命令，返回 (returncode, stdout)。cwd 指定子进程工作目录。
    超时上限取 min(调用方指定/CMD_TIMEOUT, 当前任务剩余时间)，超时返回 124。"""
    if timeout is None:
        timeout = CMD_TIMEOUT
    left = _time_left()
    if left is not None:
        timeout = max(1, min(int(timeout), int(left)))
    try:
        proc = subprocess.run(
            ["opencli"] + args,
            capture_output=True,
            text=True,
            timeout=timeout,
            cwd=cwd,
        )
        return proc.returncode, proc.stdout.strip()
    except subprocess.TimeoutExpired:
        return 124, ""
    except FileNotFoundError:
        return 125, ""


def parse_json(text):
    """尽力把 stdout 解析为 JSON 对象，失败返回 None。"""
    if not text:
        return None
    try:
        return json.loads(text)
    except (json.JSONDecodeError, ValueError):
        idx = text.find("{")
        if idx >= 0:
            try:
                return json.loads(text[idx:])
            except (json.JSONDecodeError, ValueError):
                return None
        return None


def sanitize(name, max_len=90):
    """清洗文件名中的非法字符并截断。"""
    if not name:
        return ""
    name = name.strip()
    for ch, rep in [("/", "／"), (":", "："), ("*", "＊"), ("?", "？"),
                    ('"', "＂"), ("<", "＜"), (">", "＞"), ("|", "｜")]:
        name = name.replace(ch, rep)
    name = re.sub(r"[\x00-\x1f]", "", name).strip().strip(".")
    if len(name) > max_len:
        name = name[:max_len]
    return name


def unique_path(path):
    """同名文件已存在时追加 -1 / -2 序号（仅用于新增文件）。"""
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    i = 1
    while True:
        candidate = "%s-%d%s" % (base, i, ext)
        if not os.path.exists(candidate):
            return candidate
        i += 1


def domain_of(url):
    """从 URL 提取主域名（去掉 www. 前缀）。"""
    try:
        host = urlparse(url).netloc
        if host.startswith("www."):
            host = host[4:]
        return host
    except Exception:
        return "unknown"


def fingerprint_of(markdown):
    """内容指纹：剔除常见动态噪音（问候语、星期日期行）后压平空白做哈希。"""
    noise_re = re.compile(r"(上午好|下午好|晚上好|星期[一二三四五六日天])")
    date_start = re.compile(r"^\s*20\d{2}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日.*")
    kept = []
    for line in markdown.splitlines():
        s = line.strip()
        if not s:
            continue
        if noise_re.search(s):
            continue
        # 以「20xx年x月x日」开头且行很短（如 2026年09月06日 星期日 晚上好）
        # 视为时间戳噪音；正文中较长句子的日期开头不受影响
        if date_start.match(s) and len(s) <= 30:
            continue
        kept.append(s)
    flat = re.sub(r"\s+", "", "\n".join(kept))
    return hashlib.sha256(flat.encode("utf-8")).hexdigest()


# ---------- 历史记录 ----------
def load_history():
    if os.path.exists(HISTORY_FILE):
        try:
            with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                return data if isinstance(data, dict) else {}
        except Exception:
            return {}
    return {}


def save_history(history):
    tmp = HISTORY_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(history, f, ensure_ascii=False, indent=2)
    os.replace(tmp, HISTORY_FILE)


# ---------- 前置检查 ----------
def check_opencli():
    log("=" * 62)
    log("网页增量抓取脚本启动  " + datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    log("=" * 62)
    log()
    log("[前置检查] 正在检查 opencli 运行环境...")
    code, out = run_opencli(["doctor"], timeout=30)
    text = out or ""
    if code == 125:
        log("  ✗ 未找到 opencli 命令，请先安装 opencli。")
        return False
    if "Extension: not connected" in text or "FAIL" in text or "MISSING" in text:
        log("  ⚠ opencli 浏览器扩展未连接，尝试自动启动 Chrome 并加载扩展...")
        if launch_chrome_with_extension():
            import time as _time
            for _ in range(5):
                _time.sleep(3)
                code, out = run_opencli(["doctor"], timeout=30)
                if code == 0 and "Extension: connected" in (out or ""):
                    log("  ✓ 扩展已自动连接，环境就绪")
                    log()
                    return True
        log("  ✗ 自动连接失败。请手动处理：")
        log()
        log("  修复步骤：")
        log("    1. 完全退出 Chrome（Cmd+Q）")
        log("    2. 重新双击「启动抓取.command」，脚本会自动带扩展启动 Chrome")
        log("    3. 若仍失败，在 Chrome 手动加载扩展：")
        log("       chrome://extensions → 开发者模式 → 加载已解压的扩展程序")
        log("       → 选择 ~/.opencli/extension 文件夹")
        log("    4. 之后重新双击「启动抓取.command」")
        log()
        log("  doctor 原始输出：")
        for line in text.splitlines():
            if line.strip():
                log("    " + line)
        return False
    log("  ✓ opencli 环境正常")
    log()
    return True


def launch_chrome_with_extension():
    """若 Chrome 未运行，则带调试端口与 opencli 扩展启动它。"""
    ext_dir = os.path.expanduser("~/.opencli/extension")
    chrome_bin = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
    if not os.path.isdir(ext_dir):
        log("    （未找到扩展目录 %s，跳过自动启动）" % ext_dir)
        return False
    if not os.path.exists(chrome_bin):
        log("    （未找到 Chrome，请确认已安装）")
        return False
    if subprocess.run(["pgrep", "-x", "Google Chrome"],
                      capture_output=True).returncode != 0:
        log("    正在启动 Chrome 并加载 OpenCLI 扩展...")
        try:
            subprocess.Popen(
                [chrome_bin, "--remote-debugging-port=9222",
                 "--load-extension=" + ext_dir],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except Exception as e:
            log("    （启动 Chrome 失败: %s）" % e)
            return False
    else:
        log("    Chrome 已在运行但扩展未连接（可能未加载扩展）。")
        log("    建议：完全退出 Chrome（Cmd+Q）后重新运行本脚本，")
        log("    脚本会自动带扩展启动 Chrome。")
    return True


# ---------- 输入解析 ----------
def parse_input():
    """解析 input.txt（每行：类型 | 来源 | 主题 | 链接 | 文件夹名称 [| 附件]）。
    可选第 6 列填「附件」表示该链接走附件下载（docx 优先、pdf 兜底），
    缺省为网页正文抓取。类型/来源/主题留空时后续自动兜底。
    返回 (tasks, errors)。"""
    tasks, errors = [], []
    if not os.path.exists(INPUT_FILE):
        log("✗ 未找到输入文件：%s" % INPUT_FILE)
        return None, None
    with open(INPUT_FILE, "r", encoding="utf-8") as f:
        raw_lines = f.read().splitlines()
    for lineno, raw in enumerate(raw_lines, 1):
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        parts = [p.strip() for p in line.split("|")]
        if len(parts) not in (5, 6):
            errors.append((lineno, raw, "字段数量应为 5 或 6 个（当前 %d 个）" % len(parts)))
            continue
        typ, source, topic, url, folder = parts[:5]
        attach_flag = parts[5] if len(parts) == 6 else ""
        if not url.lower().startswith(("http://", "https://")):
            errors.append((lineno, raw, "链接不是有效的 http/https 地址"))
            continue
        if not folder:
            errors.append((lineno, raw, "文件夹名称为空"))
            continue
        tasks.append({
            "lineno": lineno,
            "type": typ or "网页",
            "source": source,
            "topic": topic,
            "url": url,
            "folder": folder,
            "attach": bool(attach_flag == "附件"),
        })
    return tasks, errors


# ---------- 抓取 ----------
def fetch_page(url):
    """抓取单个页面正文。返回 (title, markdown) 或 None。"""
    method_log = []
    try:
        result = fetch_via_browser(url)
        if result is not None and not is_error_page(result):
            method_log.append("browser extract")
            return result[0], result[1], method_log
    except Exception as e:
        log("  ! 主链路异常: %s" % e)
    # 兜底
    log("  ⚠ 主链路未取到内容，尝试 web read 兜底...")
    try:
        result = fetch_via_webread(url)
        if result is not None and not is_error_page(result):
            method_log.append("web read (兜底)")
            return result[0], result[1], method_log
    except Exception as e:
        log("  ! 兜底链路异常: %s" % e)
    return None


def is_error_page(result):
    """识别浏览器错误页/404 页，避免把错误信息当正文保存。"""
    title, markdown = result
    probe = (title or "") + "\n" + markdown[:600]
    markers = ["无法访问此网站", "ERR_CONNECTION_REFUSED", "ERR_NAME_NOT_RESOLVED",
               "ERR_INTERNET_DISCONNECTED", "404 Not Found", "404 not found",
               "Error code: 404", "File not found", "Page not found",
               "页面不存在", "连接被拒绝", "错误响应", "错误代码：404",
               "没有找到与给定 URI 匹配的内容"]
    for m in markers:
        if m in probe:
            return True
    return False


def fetch_via_browser(url):
    code, out = run_opencli(["browser", SESSION, "open", url], timeout=60)
    if code != 0:
        return None
    run_opencli(["browser", SESSION, "wait", "time", "3"], timeout=30)
    run_opencli(["browser", SESSION, "wait", "networkidle", "--timeout", "15000"],
                timeout=30)
    title = ""
    code, out = run_opencli(["browser", SESSION, "get", "title"], timeout=30)
    if code == 0 and out:
        title = out.strip()
    chunks, start, guard = [], 0, 0
    while guard < 200:
        guard += 1
        code, out = run_opencli(
            ["browser", SESSION, "extract", "--chunk-size", "8000",
             "--start", str(start)], timeout=90)
        data = parse_json(out) if code == 0 else None
        if not data:
            break
        content = data.get("content", "")
        if content:
            chunks.append(content)
        nxt = data.get("next_start_char")
        if nxt is None or nxt <= start:
            break
        start = nxt
    markdown = "\n".join(chunks).strip()
    if markdown:
        return title, markdown
    return None


def fetch_via_webread(url):
    # 在临时目录运行，避免 opencli web read 把下载产物散落到工具目录
    tmp_dir = tempfile.mkdtemp(prefix="wbread-")
    try:
        code, out = run_opencli(["web", "read", "--url", url],
                                timeout=120, cwd=tmp_dir)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    if code != 0 or not out:
        return None
    text = out
    data = parse_json(text)
    if isinstance(data, dict):
        title = data.get("title", "") or ""
        content = data.get("content", "") or data.get("markdown", "") or ""
        if content:
            return title, content
        return None
    lines = text.splitlines()
    title = ""
    if lines and lines[0].startswith("#"):
        title = lines[0].lstrip("# ").strip()
    if text.strip():
        return title, text.strip()
    return None


def build_filename(typ, date_str, source, topic):
    """按 类型-日期-来源-主题 生成文件名（不含扩展名）。"""
    fname = sanitize("%s-%s-%s-%s" % (typ, date_str, source, topic))
    if not fname:
        fname = sanitize("%s-%s-%s" % (typ, date_str, source)) or ("网页-%s" % date_str)
    return fname


# =============== YAML front matter 与 metadata.json（互为备份） ===============
# 法律法规类型记录要求六字段：title、文号、发布日期、现行状态、效力层级、来源
METADATA_FILE = os.path.join(KB_ROOT, "metadata.json")
SXX_MAP = {1: "已废止", 2: "已修改", 3: "有效", 4: "尚未生效"}
FRONT_FIELDS = ["title", "文号", "发布日期", "现行状态", "效力层级", "来源",
                "制定机关", "url", "folder", "type",
                "first_scraped_at", "last_updated_at", "method"]


def _yaml_str(v):
    """YAML 安全标量（用 JSON 引号，天然兼容 YAML）。"""
    import json as _j
    return _j.dumps(str(v).strip() if v not in (None, "") else "",
                    ensure_ascii=False)


def fetch_flk_meta(url):
    """国家法律法规数据库详情 JSON：title/效力层级/公布日期/状态/制定机关。"""
    m = re.search(r"[?&]id=([0-9a-fA-F]+)", url or "")
    if not m:
        return {}
    api = "https://flk.npc.gov.cn/law-search/search/flfgDetails?bbbs=" + m.group(1)
    try:
        import urllib.request as _ur
        req = _ur.Request(api, headers={"User-Agent": "Mozilla/5.0"})
        with _ur.urlopen(req, timeout=20) as r:
            d = json.loads(r.read().decode("utf-8")).get("data") or {}
    except Exception:
        return {}
    return {
        "title": (d.get("title") or "").strip(),
        "pub_date": (d.get("gbrq") or "").strip(),
        "level": (d.get("flxz") or "").strip(),
        "status": SXX_MAP.get(d.get("sxx")) or "",
        "organ": (d.get("zdjgName") or "").strip(),
    }


def _cn_date_to_iso(text):
    """把「2016年2月24日」类中文日期规范为 2016-02-24；失败返回空。"""
    m = re.search(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", text or "")
    if m:
        return "%04d-%02d-%02d" % (int(m.group(1)), int(m.group(2)), int(m.group(3)))
    return ""


_STATUS_MAP = {"现行有效": "有效", "有效": "有效", "已失效": "已废止",
               "失效": "已废止", "已废止": "已废止", "已修改": "已修改",
               "尚未生效": "尚未生效"}


def extract_struct_meta(markdown):
    """全球法规网等页面自带的【发布文号/效力级别/时效状态/发布日期】结构块。"""
    head = (markdown or "")[:3000]
    out = {}

    def grab(label):
        m = re.search(r"【%s】\s*([^\n【]{1,80})" % label, head)
        return m.group(1).strip() if m else ""

    w = grab("发布文号")
    if w:
        out["number"] = w
    date_raw = grab("发布日期")
    if date_raw:
        out["pub_date"] = (date_raw if re.match(r"^\d{4}-\d{2}-\d{2}$", date_raw)
                           else _cn_date_to_iso(date_raw))
    lv = grab("效力级别")
    if lv:
        out["level"] = lv
    st = _STATUS_MAP.get(grab("时效状态"), "")
    if st:
        out["status"] = st
    org = grab("发布部门")
    if org:
        out["organ"] = org
    return out


def _first_law_heading(markdown):
    """正文首个疑似法规标题的 Markdown 标题（含 法/条例/规定…等特征词）。"""
    kw = r"(法|条例|规定|办法|规则|细则|决定|公约|协定|意见)"
    skip = r"(网|首页|库|登录|更多|English|English|搜索)"
    for m in re.finditer(r"^#{1,4}\s+(.+?)\s*#*\s*$", markdown or "", re.M):
        h = m.group(1).strip()
        h = re.sub(r"\[(.*?)\]\(.*?\)", r"\1", h)
        if len(h) < 6 or re.search(skip, h):
            continue
        # 法规名允许后带「（2025修订）」等括号；特征词需出现在标题主体前 20 字内
        if re.search(kw, h[:20]):
            return h
    return ""


def extract_legal_meta(markdown):
    """从法规正文开头尽力提取 文号/发布日期/现行状态；取不到留空由人工补。"""
    head = (markdown or "")[:4000]
    number, pub, status = "", "", ""
    for p in (r"[\u4e00-\u9fa5]{2,14}\s*〔?\s*20\d{2}\s*〕?\s*第?\s*\d+\s*号",
              r"[\u4e00-\u9fa5]{2,14}(?:令|公告)\s*第?\s*\d+\s*号",
              r"〔\s*20\d{2}\s*〕\s*第?\s*\d+\s*号"):
        m = re.search(p, head)
        if m:
            number = re.sub(r"^[（(]|[）)]$", "", m.group(0)).strip()
            break
    m = re.search(r"20\d{2}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日", head)
    if m:
        pub = _cn_date_to_iso(m.group(0))
    if re.search(r"已废止", head[:400]):
        status = "已废止"
    elif re.search(r"(现行有效|仍然有效|继续有效)", head[:400]):
        status = "有效"
    return {"number": number, "pub_date": pub, "status": status}


def assemble_meta(task, url, source, topic, page_title, markdown):
    """组装 front matter/metadata 通用记录（法律法规六字段自动提取）。"""
    flk = fetch_flk_meta(url) if "flk.npc.gov.cn" in (url or "") else {}
    struct = extract_struct_meta(markdown)
    reg = extract_legal_meta(markdown)
    heading = _first_law_heading(markdown)
    # title：flk 接口全称 > 正文法规标题 > 网页标题 > 手动主题
    title = (flk.get("title") or heading or page_title or topic or source)
    return {
        "title": title,
        "文号": struct.get("number") or reg.get("number", ""),
        "发布日期": (flk.get("pub_date") or struct.get("pub_date")
                    or reg.get("pub_date", "")),
        "现行状态": (flk.get("status") or struct.get("status")
                    or reg.get("status", "")),
        "效力层级": flk.get("level") or struct.get("level", ""),
        "来源": (task.get("source") or "").strip() or flk.get("organ")
                or struct.get("organ") or source,
        "制定机关": flk.get("organ") or struct.get("organ", ""),
        "url": url,
        "folder": task.get("folder", ""),
        "type": task.get("type", "网页"),
    }


def render_md(meta, markdown, first_scraped, last_updated, method):
    """按固定字段顺序渲染 YAML front matter + 正文。"""
    fm = dict(meta)
    fm["first_scraped_at"] = first_scraped
    fm["last_updated_at"] = last_updated
    fm["method"] = method
    lines = ["---"]
    for k in FRONT_FIELDS:
        v = fm.get(k)
        if v not in (None, ""):
            lines.append("%s: %s" % (k, _yaml_str(v)))
    lines.append("---")
    return "\n".join(lines) + "\n\n" + (markdown or "") + "\n"


def _load_metadata():
    if os.path.exists(METADATA_FILE):
        try:
            with open(METADATA_FILE, "r", encoding="utf-8") as f:
                d = json.load(f)
            if isinstance(d, dict):
                return d
        except Exception:
            pass
    return {"schema": "webscraper-metadata", "version": 2,
            "updated_at": "", "records": {}}


def _save_metadata(data):
    tmp = METADATA_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, METADATA_FILE)


def metadata_upsert(meta, path, first_scraped, last_updated, method):
    """把一条记录写入 knowledge 根目录 metadata.json（与 md front matter 同步）。"""
    try:
        rec = {k: meta.get(k, "") for k in FRONT_FIELDS}
        rec["file"] = os.path.relpath(path, KB_ROOT)
        rec["first_scraped_at"] = first_scraped
        rec["last_updated_at"] = last_updated
        rec["method"] = method
        data = _load_metadata()
        data.setdefault("records", {})[rec["file"]] = rec
        data["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        _save_metadata(data)
    except Exception:
        pass


def metadata_remove(path):
    """删除 metadata.json 中对应记录（文件被改名/移除时同步）。"""
    try:
        rel = os.path.relpath(path, KB_ROOT)
        data = _load_metadata()
        if rel in data.get("records", {}):
            del data["records"][rel]
            data["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            _save_metadata(data)
    except Exception:
        pass


def _write_md(path, meta, markdown, method, first_scraped, last_updated):
    """写 md（YAML front matter + 正文）并同步 metadata.json。"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(render_md(meta, markdown, first_scraped, last_updated, method))
    metadata_upsert(meta, path, first_scraped, last_updated, method)


def _maybe_upgrade_frontmatter(path, meta, markdown, method, entry):
    """旧 schema 的 md（front matter 无「文号」）下次命中时自动升级，正文不变。"""
    try:
        with open(path, "r", encoding="utf-8") as f:
            head = f.read(1500)
        if "文号:" in head:
            return False
    except Exception:
        return False
    _write_md(path, meta, markdown, method,
              entry.get("first_scraped_at") or "",
              entry.get("last_updated_at") or "")
    log("  ↻ [元数据升级] 已为 %s 补齐法规字段 front matter" % os.path.basename(path))
    return True


# ===================== 类型子文件夹解析 =====================
def type_subfolder(typ):
    """类型 → 子文件夹名：按 TYPE_FOLDER_ORDER 顺序编号，法律法规→00-法律法规、
    裁判文书→01-裁判文书 … 未登记的类型回退 00-原始材料。"""
    typ = (typ or "").strip()
    if typ in TYPE_FOLDER_ORDER:
        return "%02d-%s" % (TYPE_FOLDER_ORDER.index(typ), typ)
    return LEGACY_SUB_FOLDER


def target_dir_of(folder, typ):
    """知识库目标目录：KB_ROOT/<folder>/<类型子文件夹>。"""
    return os.path.join(KB_ROOT, folder, type_subfolder(typ))


def maybe_relocate_entry(entry):
    """把历史记录里存放在旧位置（00-原始材料 等）的文件，迁移到其类型对应的
    子文件夹。策略：
      - 目标路径不存在 → 直接移动；
      - 目标已存在同名且比当前文件旧（历史重复下载）→ 以当前文件覆盖（去重）；
      - 目标已存在同名且比当前文件新（可能被人工编辑过）→ 跳过，绝不覆盖。
    移动成功会同步 metadata.json 与 entry.file。返回移动后的路径或原路径。"""
    if not entry:
        return None
    file_path = entry.get("file", "")
    folder = entry.get("folder", "")
    typ = entry.get("type", "")
    if not file_path or not os.path.exists(file_path):
        return file_path
    sub = type_subfolder(typ)
    if not sub or sub == LEGACY_SUB_FOLDER:
        return file_path
    current_dir = os.path.dirname(file_path)
    target_dir = os.path.join(KB_ROOT, folder, sub)
    if os.path.abspath(current_dir) == os.path.abspath(target_dir):
        return file_path
    target = os.path.join(target_dir, os.path.basename(file_path))
    if os.path.exists(target):
        try:
            src_m = os.path.getmtime(file_path)
            dst_m = os.path.getmtime(target)
        except OSError:
            return file_path
        if dst_m > src_m:
            log("  ⚠ 目标目录已有较新的同名文件，跳过迁移（未覆盖）：%s" % target)
            return file_path
        log("  ↻ 目标目录存在更旧重复文件，用当前版本覆盖：%s" % target)
    try:
        os.makedirs(target_dir, exist_ok=True)
        # 先取出旧记录（按旧相对路径），再移动文件并重建索引（单次写盘）
        data = _load_metadata()
        rel_old = os.path.relpath(file_path, KB_ROOT)
        records = data.get("records", {})
        rec = records.get(rel_old)
        os.replace(file_path, target)
        if rec is not None:
            records.pop(rel_old, None)
            rel_new = os.path.relpath(target, KB_ROOT)
            rec["file"] = rel_new
            records[rel_new] = rec
            data["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            _save_metadata(data)
        entry["file"] = target
        log("  ↻ [目录归类] %s → %s" % (
            os.path.basename(file_path), os.path.relpath(target, KB_ROOT)))
        # 源目录若因此变空（如旧 00-原始材料 被清空）则顺手移除空目录
        try:
            if os.path.isdir(current_dir) and not os.listdir(current_dir):
                os.rmdir(current_dir)
        except OSError:
            pass
        return target
    except OSError as e:
        log("  ! 目录迁移失败: %s" % e)
        return file_path


# ===================== 数据清洗模块（两层） =====================
# 目标：不改变原文实质内容，仅删除固定噪声、统一标点、修复断行、补标题层级。
# 第一层用系统 sed 处理“固定模式”的超大文件/批量文本（最快，零逻辑）；
# 第二层用 Python 处理需要上下文判断的逻辑。

# sed 第一层默认规则（BSD sed -E，适用于 macOS/Linux）。每条是一段 sed 程序。
# 顺序即执行顺序；如需调整规则，改这里即可。
SED_RULES = [
    # --- 1. 删除页眉页脚/页码行（锚定行首，避免误删正文）---
    # 注意：BSD/GNU sed -E 为 ERE，量词写作 + 而非 \+。
    "/^[[:space:]]*第[[:space:]]*[0-9]+[[:space:]]*页[[:space:]]*共[[:space:]]*[0-9]+[[:space:]]*页/d",
    "/^[[:space:]]*第[[:space:]]*[0-9]+[[:space:]]*页[[:space:]]*$/d",
    "/^[[:space:]]*共[[:space:]]*[0-9]+[[:space:]]*页[[:space:]]*$/d",
    "/^[[:space:]]*-[[:space:]]*[0-9]+[[:space:]]*-[[:space:]]*$/d",
    "/^[[:space:]]*-{2,}/d",
    "/^[[:space:]]*—+[[:space:]]*[0-9]+[[:space:]]*—+[[:space:]]*$/d",
    "/^[[:space:]]*—{2,}/d",
    # --- 2. 删除出版社等固定页脚行 ---
    "/^[[:space:]]*法律出版社/d",
    "/^[[:space:]]*人民法院出版社/d",
    "/^[[:space:]]*中国法制出版社/d",
    "/^[[:space:]]*中国民主法制出版社/d",
    # --- 3. 删除脚注：行首 [n] 的整行（脚注条目行）与行尾 [n] 标记 ---
    # 条文正文里的数字不以 [n] 形式出现（条文用“第一条”），故安全。
    "/^[[:space:]]*\\[[0-9]+\\]/d",
    "s/[[:space:]]*\\[[0-9]+\\][[:space:]]*$//",
    # --- 4. 删除可见乱码符号 � ---
    "s/�//g",
    # --- 5. 行尾空白清理 ---
    "s/[[:space:]]*$//",
]

# 标题层级规则：编/章 → #，节 → ##，条 → ##（可自行调整）
HEADING_MAP = {"编": "#", "章": "#", "节": "##", "条": "##"}


def sed_layer1(text):
    """第一层：subprocess 调系统 sed 处理固定模式。失败时原样返回。"""
    if not text:
        return text
    if shutil.which("sed") is None:
        return text
    try:
        proc = subprocess.run(
            ["sed", "-E"] + [e for rule in SED_RULES for e in ("-e", rule)],
            input=text, capture_output=True, text=True, timeout=60)
        if proc.returncode == 0:
            return proc.stdout
    except Exception:
        pass
    return text


# ---------- 第二层：Python 上下文逻辑 ----------
_FW = {
    "A": "Ａ", "B": "Ｂ", "C": "Ｃ", "D": "Ｄ", "E": "Ｅ", "F": "Ｆ",
    "G": "Ｇ", "H": "Ｈ", "I": "Ｉ", "J": "Ｊ", "K": "Ｋ", "L": "Ｌ",
    "M": "Ｍ", "N": "Ｎ", "O": "Ｏ", "P": "Ｐ", "Q": "Ｑ", "R": "Ｒ",
    "S": "Ｓ", "T": "Ｔ", "U": "Ｕ", "V": "Ｖ", "W": "Ｗ", "X": "Ｘ",
    "Y": "Ｙ", "Z": "Ｚ", "a": "ａ", "b": "ｂ", "c": "ｃ", "d": "ｄ",
    "e": "ｅ", "f": "ｆ", "g": "ｇ", "h": "ｈ", "i": "ｉ", "j": "ｊ",
    "k": "ｋ", "l": "ｌ", "m": "ｍ", "n": "ｎ", "o": "ｏ", "p": "ｐ",
    "q": "ｑ", "r": "ｒ", "s": "ｓ", "t": "ｔ", "u": "ｕ", "v": "ｖ",
    "w": "ｗ", "x": "ｘ", "y": "ｙ", "z": "ｚ",
    "0": "０", "1": "１", "2": "２", "3": "３", "4": "４",
    "5": "５", "6": "６", "7": "７", "8": "８", "9": "９",
}
_HW = {v: k for k, v in _FW.items()}
_CJK = r"\u4e00-\u9fff\u3400-\u4dbf"


def _unify_punct(text):
    """统一标点规则：中文语境统一为全角中文标点，避免误伤数字/编号/URL。

    - 半角 , ; : ? ! 与中文相邻 → 全角 ，；：？！；
    - 半角 . 若前为中文且后非数字/字母（句号位置）→ 。
    - 半角圆括号内含中文 → （）；ASCII 括号（如 [1]、(2001)）不受影响；
    - 全角 ASCII 数字/字母 → 半角（更利于后续检索与正则）。
    """
    # 全角 ASCII → 半角（数字/字母）
    out = []
    for ch in text:
        out.append(_HW.get(ch, ch))
    text = "".join(out)
    # 半角 → 全角中文标点（相邻为中文才转）
    text = re.sub(
        r"(?<=[%s]),|,(?=[%s])" % (_CJK, _CJK), "，", text)
    text = re.sub(r"(?<=[%s])\.(?=[^0-9A-Za-z]|$)" % _CJK, "。", text)
    text = re.sub(r"(?<=[%s]);|;(?=[%s])" % (_CJK, _CJK), "；", text)
    text = re.sub(r"(?<=[%s]):(?=[^0-9/])|:(?=[%s])" % (_CJK, _CJK), "：", text)
    text = re.sub(r"(?<=[%s])!|!(?=[%s])" % (_CJK, _CJK), "！", text)
    text = re.sub(r"(?<=[%s])\?|\?(?=[%s])" % (_CJK, _CJK), "？", text)
    text = re.sub(
        r"\(([^()]{0,60}?[%s][^()]{0,60}?)\)" % _CJK, "（\\1）", text)
    # 行首残留的 “(” 后接中文 → 全角（PDF 断行导致括号被切开时的兜底）
    text = re.sub(r"\((?=[%s])" % _CJK, "（", text)
    return text


def _has_struct_prefix(s):
    """判断一行是不是 第X章/节/条/（一）/一、/（1992年…）等结构行（合并断行时不得吞掉）。"""
    s = s.strip()
    if not s:
        return True
    if re.match(r"^(第[0-9一二三四五六七八九十百千]+[章节编条]|附则|附件|目录|目\s*录)", s):
        return True
    if s.startswith("　") or s.startswith(" "):
        # 行首有缩进（全角空格/空格）→ 视为独立段落/条目起点
        return True
    if s.startswith("【"):
        return True
    if re.match(r"^[（(]", s):
        return True
    if re.match(r"^[一二三四五六七八九十百]+[、.．]", s):
        return True
    if re.match(r"^#{1,6}\s", s):
        return True
    if re.match(r"^[-*+]\s", s):
        return True
    if re.match(r"^[0-9]{1,3}[.、．)]", s):
        return True
    # （2001年12月11日…公布）类颁布/日期整行不并入正文
    if re.match(r"^（.+年.+月.+日.*[）)]?$", s) and len(s) <= 90:
        return True
    return False


def clean_with_python(text):
    """第二层：Python 处理需要上下文逻辑的部分（断行合并/标题层级/编码/零宽）。"""
    if not text:
        return text

    # 1) 编码异常：移除零宽空格、BOM、Unicode 替代字符、不可见控制字符
    text = re.sub(r"[\u200b\u200c\u200d\u2060\ufeff]", "", text)
    text = text.replace("\ufffd", "")
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", text)

    # 2) 修复换行错乱（按行处理，保留空行分段）
    #    若某行以中文标点结尾、下一行非空且不是新结构行/标题/编号 → 属于
    #    “一句话被切到下一行”，合并。同时处理无标点但明显是续行的折行。
    lines = text.split("\n")
    merged = []
    i = 0
    while i < len(lines):
        cur = lines[i]
        nxt = lines[i + 1] if i + 1 < len(lines) else ""
        if cur.strip() and nxt.strip() and not _has_struct_prefix(nxt):
            # 规则：当前行以中文标点结尾 → 合并；
            # 或当前行不以标点结尾、下一行顶格且上一行本身就是续行特征（较短、无编号）
            if re.search(r"[。！？；”]$", cur) or (
                    re.search(r"[，、：]$", cur) and not _has_struct_prefix(cur)):
                merged.append(cur + nxt.strip())
                i += 2
                continue
            # PDF 按行宽硬折行：两行都无结尾标点且都不像结构行 → 拼回
            if (not re.search(r"[。！？；”]$", cur)
                    and not re.search(r"[。！？；”]$", nxt)
                    and not _has_struct_prefix(cur)
                    and len(cur) > 5):
                merged.append(cur + nxt.strip())
                i += 2
                continue
        merged.append(cur)
        i += 1
    text = "\n".join(merged)

    # 3) 修复标题层级：把行首 “第X章/节/条” 转为 Markdown 标题；
    #    条的正文若在同一行，则拆为 “## 第X条” 标题行 + 正文段落行。
    lines = []
    for ln in text.split("\n"):
        s = ln.strip()
        m = re.match(r"^第([0-9一二三四五六七八九十百千]+)([章节编条])(.*)$", s)
        if m and not s.startswith("#"):
            num, unit, rest = m.group(1), m.group(2), m.group(3)
            mark = HEADING_MAP.get(unit, "##")
            rest = re.sub(r"^[　\s]*", "", rest or "")
            title = "%s 第%s%s" % (mark, num, unit)
            m2 = re.match(r"^(之[一二三四五六七八九十百千]+)[　\s]*(.*)$", rest)
            if m2:
                title += m2.group(1)
                rest = m2.group(2)
            rest = re.sub(r"^[　\s]*", "", rest)
            if unit == "条" and rest:
                # 条文号作标题，正文放下一行，避免标题行被拉成超长
                lines.append(title)
                lines.append(rest)
            else:
                lines.append((title + ("　" + rest if rest else "")))
            continue
        lines.append(ln)
    text = "\n".join(lines)

    # 4) 标点统一（中文语境 → 全角）
    text = _unify_punct(text)

    # 5) 清理连续空行 → 最多保留一个空行分段
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def clean_markdown(markdown):
    """对抓取得到的原始 markdown 执行两层数据清洗。幂等（可重复执行）。"""
    if not markdown or not markdown.strip():
        return markdown or ""
    out = sed_layer1(markdown)
    out = clean_with_python(out)
    return out or markdown


def split_frontmatter(text):
    """把 md 拆成 (frontmatter块含---, 正文)。无 frontmatter 时返回 ("", 全文)。"""
    if text.startswith("---\n"):
        idx = text.find("\n---\n", 4)
        if idx > 0:
            return text[:idx + 5], text[idx + 5:]
    return "", text


def upgrade_existing_files(history, allowed_urls=None):
    """存量升级：对历史中已有文件做（1）类型子文件夹归位、（2）一次性本地清洗。
    清洗只作用于正文、保留 YAML front matter，并同步更新指纹（无需联网重下）。
    allowed_urls: 若给定 URL 集合，则只处理这些链接的条目（默认全部）。
    返回清洗/归位计数用于日志。"""
    cleaned_n, moved_n = 0, 0
    for url, entry in (history or {}).items():
        if not entry:
            continue
        if allowed_urls is not None and url not in allowed_urls:
            continue
        old = entry.get("file", "")
        if not old or not os.path.exists(old):
            continue
        if maybe_relocate_entry(entry) != old:
            moved_n += 1
        path = entry.get("file", "")
        if not path or not os.path.exists(path):
            continue
        try:
            with open(path, "r", encoding="utf-8") as f:
                text = f.read()
        except Exception:
            continue
        head, body = split_frontmatter(text)
        if not body.strip():
            continue
        cleaned = clean_markdown(body)
        if cleaned != body.strip("\n"):
            try:
                with open(path, "w", encoding="utf-8") as f:
                    if head:
                        f.write(head + "\n" + cleaned + "\n")
                    else:
                        f.write(cleaned + "\n")
                entry["fingerprint"] = fingerprint_of(cleaned)
                log("  ↻ [存量清洗] %s" % os.path.basename(path))
                cleaned_n += 1
            except Exception:
                continue
    return cleaned_n, moved_n


# ===================== 附件下载与转换 =====================
DOWNLOAD_DIR = os.path.join(os.path.expanduser("~"), "Downloads")
# 各类网站"下载入口"的候选定位方式（按顺序尝试）
TRIGGER_QUERIES = [
    ("semantic", None),          # find --role button --name 下载
    ("css", "span[aria-haspopup=menu]"),
    ("text", "下载"),
]
# 附件菜单项关键词：docx 优先 / pdf 兜底
DOCX_TOKENS = ["点击下载", "WPS版本", "Word版本", "WPS", "Word", "下载Word",
               "下载文档", "下载文字版", "word版", "下载docx"]
PDF_TOKENS = ["公报原版", "PDF版", "下载PDF", "公报", "pdf版", "PDF"]


def find_ref(args_list):
    """执行 opencli find 并返回第一个命中的 ref，失败返回 None。"""
    code, out = run_opencli(["browser", SESSION, "find"] + args_list, timeout=40)
    data = parse_json(out) if code == 0 else None
    if isinstance(data, dict):
        data = data.get("entries") or data.get("results") or []
    if isinstance(data, list) and data:
        first = data[0]
        return str(first.get("ref") or first.get("nth") or "")
    return None


def click_download_trigger():
    """打开页面上的下载入口。返回 True 表示已点击。"""
    # 语义按钮优先
    ref = find_ref(["--role", "button", "--name", "下载"])
    if ref:
        code, _ = run_opencli(["browser", SESSION, "click", ref], timeout=30)
        return code == 0
    ref = find_ref(["--css", "span[aria-haspopup=menu]"])
    if ref:
        code, _ = run_opencli(["browser", SESSION, "click", ref], timeout=30)
        return code == 0
    ref = find_ref(["--text", "下载"])
    if ref:
        code, _ = run_opencli(["browser", SESSION, "click", ref], timeout=30)
        return code == 0
    return False


def click_attachment_option(tokens):
    """在下拉/菜单里点击第一个匹配关键词的选项。返回点击到的 token 或 None。"""
    for tok in tokens:
        ref = find_ref(["--text", tok])
        if ref:
            code, _ = run_opencli(["browser", SESSION, "click", ref], timeout=30)
            if code == 0:
                return tok
    return None


ATTACH_EXTS = (".docx", ".doc", ".pdf", ".ofd", ".txt", ".md", ".wps")
_SEEN_DOWNLOADS = set()   # 本轮脚本检测到（曾出现在下载文件夹）的附件绝对路径


def move_to_trash(path, trash_dir=None):
    """把文件移入 macOS 废纸篓（可恢复，不彻底删除）。
    优先 Finder（语义正确、可“放回原处”）；失败则回退 mv 到 ~/.Trash。
    返回 True 表示已移走。trash_dir 仅供测试注入。"""
    if not path or not os.path.exists(path):
        return True
    # 方式 1：Finder delete（走系统废纸篓）
    try:
        esc = path.replace('"', '\\"')
        proc = subprocess.run(
            ["osascript", "-e",
             'tell application "Finder" to delete POSIX file "%s"' % esc],
            capture_output=True, text=True, timeout=30)
        if proc.returncode == 0:
            return True
    except Exception:
        pass
    # 方式 2：直接 mv 到 ~/.Trash（同名则加 -N 后缀）
    try:
        trash = trash_dir or os.path.join(os.path.expanduser("~"), ".Trash")
        os.makedirs(trash, exist_ok=True)
        base = os.path.basename(path)
        dst = os.path.join(trash, base)
        n = 1
        while os.path.exists(dst):
            root, ext = os.path.splitext(base)
            dst = os.path.join(trash, "%s-%d%s" % (root, n, ext))
            n += 1
        shutil.move(path, dst)
        return True
    except Exception:
        return False


def sweep_attachment_downloads():
    """整轮结束后兜底：把本轮检测到、仍残留在下载文件夹的附件移入废纸篓。
    只处理本脚本运行期间自己看到的新附件，绝不碰无关下载文件。"""
    if not _SEEN_DOWNLOADS:
        return 0
    moved = 0
    for p in sorted(_SEEN_DOWNLOADS):
        try:
            if os.path.isfile(p) and not p.endswith(".crdownload"):
                if move_to_trash(p):
                    log("  ↻ [附件入废纸篓] %s" % os.path.basename(p))
                    moved += 1
        except Exception:
            continue
    return moved


def trash_new_attachments(before):
    """把【某次快照之后】新出现、仍残留在下载文件夹的附件文件移入废纸篓。
    只处理扩展名匹配且不在快照中的新文件（即本脚本/人工点下载产生），
    避免误删用户其他下载。返回移动数量。"""
    moved = 0
    try:
        for f in os.listdir(DOWNLOAD_DIR):
            if f.endswith(".crdownload"):
                continue
            p = os.path.join(DOWNLOAD_DIR, f)
            try:
                key = (f, os.path.getmtime(p))
            except OSError:
                continue
            if key in before:
                continue
            if os.path.splitext(f)[1].lower() not in ATTACH_EXTS:
                continue
            if os.path.isfile(p) and move_to_trash(p):
                _SEEN_DOWNLOADS.discard(p)
                log("  ↻ [附件入废纸篓] %s" % f)
                moved += 1
    except Exception:
        pass
    return moved


def downloads_snapshot():
    """记录下载目录当前文件快照 {(文件名, 修改时间)}。"""
    snap = set()
    try:
        for f in os.listdir(DOWNLOAD_DIR):
            if not f.endswith(".crdownload"):
                snap.add((f, os.path.getmtime(os.path.join(DOWNLOAD_DIR, f))))
    except Exception:
        pass
    return snap


def wait_new_download(before, timeout, hints=()):
    """轮询下载目录，等待快照之后出现的新附件文件。返回绝对路径或 None。
    timeout 受当前任务剩余预算约束（set_task_timeout 之后），避免永久阻塞。"""
    import time as _t
    left = _time_left()
    if left is not None:
        timeout = min(timeout, max(1, int(left)))
    start = _t.time()
    while _t.time() - start < timeout:
        try:
            for f in os.listdir(DOWNLOAD_DIR):
                if f.endswith(".crdownload"):
                    continue
                p = os.path.join(DOWNLOAD_DIR, f)
                if (f, os.path.getmtime(p)) in before:
                    continue
                ext = os.path.splitext(f)[1].lower()
                if ext not in ATTACH_EXTS:
                    continue
                if hints and not any(h.lower() in f.lower() for h in hints):
                    continue
                _SEEN_DOWNLOADS.add(p)
                return p
        except Exception:
            pass
        _t.sleep(2)
    return None


def wait_download_file(before, timeout=60):
    """点击后的短轮询：等待快照之后出现的新附件文件。返回 (路径, ext) 或 None。
    默认 60 秒（旧默认 8000 秒会造成近乎永久阻塞，已修正）。"""
    p = wait_new_download(before, timeout)
    if not p:
        return None
    return p, os.path.splitext(p)[1].lower()


def try_auto_download(prefer):
    """自动化尝试：点击下载入口 + 菜单选项，等待下载目录出现新文件。
    返回 (路径, ext) 或 None。"""
    if not click_download_trigger():
        # 无下拉入口：可能页面直接放了 .docx/.pdf 链接
        for ext in ([".docx", ".doc"] if prefer == "docx" else [".pdf", ".ofd"]):
            ref = find_ref(["--css", "a[href*='%s']" % ext])
            if not ref:
                ref = find_ref(["--css", "[download*='%s']" % ext])
            if ref:
                before = downloads_snapshot()
                run_opencli(["browser", SESSION, "click", ref], timeout=30)
                got = wait_download_file(before)
                if got:
                    return got
        return None
    run_opencli(["browser", SESSION, "wait", "time", "1"], timeout=20)
    primary = DOCX_TOKENS if prefer == "docx" else PDF_TOKENS
    fallback = PDF_TOKENS if prefer == "docx" else DOCX_TOKENS
    order = (primary + fallback)[:6]   # 自动尝试次数有限，避免等待过久
    for idx, tok in enumerate(order):
        if idx > 0:
            click_download_trigger()
            run_opencli(["browser", SESSION, "wait", "time", "1"], timeout=20)
        clicked = click_attachment_option([tok])
        if not clicked:
            continue
        before = downloads_snapshot()
        got = wait_download_file(before)
        if got:
            return got
    return None


def obtain_attachment_file(url):
    """附件获取总入口：先自动点击下载；不奏效则提示用户在可见 Chrome 窗口
    手动点击下载，脚本轮询取文件。返回 (本地绝对路径, 扩展名) 或 None。"""
    log("  · 已在浏览器打开页面，尝试自动点击下载（WPS/dox 优先，PDF 兜底）...")
    got = try_auto_download("docx")
    if got is None:
        got = try_auto_download("pdf")
    if got is None:
        log("  · 自动点击未能触发下载（Chrome 安全限制所致）。")
        log("  · 请在刚才弹出的 Chrome 窗口里：点页面「下载」→「点击下载」，")
        log("    附件落到下载文件夹后脚本会自动取走并转换，最长等待 150 秒。")
        before = downloads_snapshot()
        p = wait_new_download(before, 150, hints=("",))
        if p:
            got = (p, os.path.splitext(p)[1].lower())
    return got


def convert_docx_to_md(path):
    """把 .docx 提取为 markdown（保留标题层级与表格）。"""
    d = _pydocx.Document(path)

    def block_items():
        from docx.document import Document as _Doc
        from docx.table import Table
        from docx.text.paragraph import Paragraph
        from docx.oxml.table import CT_Tbl
        from docx.oxml.text.paragraph import CT_P
        parent = d._element.body
        for child in parent.iterchildren():
            if isinstance(child, CT_P):
                yield Paragraph(child, d)
            elif isinstance(child, CT_Tbl):
                yield Table(child, d)

    lines = []
    for block in block_items():
        cls = block.__class__.__name__
        if cls == "Paragraph":
            text = block.text.strip()
            if not text:
                continue
            style = (block.style.name or "") if block.style else ""
            m = re.match(r"^Heading\s*(\d)$", style)
            if m:
                lines.append("#" * int(m.group(1)) + " " + text)
            elif style and style.lower().startswith("heading"):
                lines.append("## " + text)
            else:
                lines.append(text)
        elif cls == "Table":
            rows = []
            for r in block.rows:
                cells = [c.text.strip().replace("|", "\\|")
                         for c in r.cells]
                rows.append("| " + " | ".join(cells) + " |")
            if rows:
                lines.append(rows[0])
                ncols = len(rows[0].split("|")) - 2
                lines.append("|" + "---|" * ncols)
                lines.extend(rows[1:])
                lines.append("")
    return "\n\n".join(lines)


def convert_pdf_to_md(path):
    """把 .pdf 提取为 markdown 文本。无文本层时抛异常（提示为扫描件）。"""
    reader = _pypdf.PdfReader(path)
    parts = []
    for page in reader.pages:
        t = page.extract_text() or ""
        if t.strip():
            parts.append(t.strip())
    md = "\n\n".join(parts).strip()
    if len(md) < 40:
        raise ValueError("PDF 无文本层（可能为扫描版），无法自动转文字，"
                         "请改用 WPS 文字版附件或人工 OCR")
    return md


def convert_attachment_to_md(path):
    """按扩展名把下载的附件转为 markdown 文本。"""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".docx", ".doc"):
        # .doc 老格式 python-docx 不支持 → 尝试按 docx 解析，失败则按文本读取
        try:
            return convert_docx_to_md(path)
        except Exception:
            if ext == ".doc":
                raise ValueError(".doc 老格式暂不支持自动转换，请改下 .docx 附件")
            raise
    if ext == ".pdf":
        return convert_pdf_to_md(path)
    if ext in (".txt", ".md", ".html", ".htm"):
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read().strip()
    raise ValueError("暂不支持 %s 附件转换" % (ext or "未知格式"))


def _opencli_session(name, foreground=False):
    """切换 opencli 浏览器会话；附件下载用前台可见窗口以便必要时人工点击。"""
    global SESSION
    SESSION = name
    if foreground:
        os.environ["OPENCLI_WINDOW"] = "foreground"
    else:
        os.environ.pop("OPENCLI_WINDOW", None)


def process_attachment(task, history):
    """附件下载模式主流程。返回 (status, filepath 或原因)。"""
    url, folder = task["url"], task["folder"]
    typ = task["type"]
    sub = type_subfolder(typ)
    log("-" * 62)
    log("[第 %d 条][附件] %s" % (task["lineno"], url))
    log("  命名要素: %s | 目标文件夹: %s/%s" % (typ, folder, sub))
    if not HAS_CONVERT:
        return "failed", "缺少 docx/pdf 转换依赖，请用「启动抓取.command」运行"
    entry = history.get(url)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    today = datetime.now().strftime("%Y%m%d")

    title, markdown, method, raw_path = "", "", "", None
    try:
        _opencli_session("attach", foreground=True)
        run_opencli(["browser", SESSION, "open", url], timeout=60)
        run_opencli(["browser", SESSION, "wait", "time", "3"], timeout=30)
        run_opencli(["browser", SESSION, "wait", "networkidle",
                     "--timeout", "15000"], timeout=30)
        got = obtain_attachment_file(url)
        if not got:
            return "failed", "未能在页面取到附件（已尝试自动点击与手动下载）"
        raw_path, raw_ext = got
        log("  ✓ 附件已就绪: %s" % os.path.basename(raw_path))
        markdown = convert_attachment_to_md(raw_path)
        if not markdown.strip():
            return "failed", "附件转换后内容为空"
        markdown = clean_markdown(markdown)   # 保存前清洗（去页码/脚注/修复断行/标题层级）
        code, out = run_opencli(["browser", SESSION, "get", "title"], timeout=30)
        if code == 0 and out:
            title = out.strip()
        method = "附件下载(%s)" % raw_ext.lstrip(".")
    except Exception as e:
        return "failed", "附件下载/转换失败: %s" % e
    finally:
        # 附件已转换为 markdown 入库，将下载的原始附件（docx/pdf 等）移入废纸篓，
        # 便于需要时找回（不再直接删除）。
        if raw_path and os.path.exists(raw_path):
            if move_to_trash(raw_path):
                log("  ↻ [附件入废纸篓] 已清理原始附件 %s" % os.path.basename(raw_path))
            else:
                log("  ! 附件移入废纸篓失败，保留原文件: %s" % raw_path)
        try:
            run_opencli(["browser", "attach", "close"], timeout=20)
        except Exception:
            pass
        _opencli_session("scraper")   # 释放前台会话，还原正文会话

    source = task["source"] or domain_of(url)
    topic = task["topic"] or title or source
    page_title = title or topic
    fingerprint = fingerprint_of(markdown)
    meta = assemble_meta(task, url, source, topic, page_title, markdown)
    log("  · 元数据 | 效力层级:%s 发布日期:%s 状态:%s 文号:%s" % (
        meta.get("效力层级") or "-", meta.get("发布日期") or "-",
        meta.get("现行状态") or "-", meta.get("文号") or "-"))

    # ---- 与正文模式一致的状态机：新增 / 重下 / 无更新 / 更新 ----
    if entry is None:
        target_dir = target_dir_of(folder, typ)
        os.makedirs(target_dir, exist_ok=True)
        fname = build_filename(typ, today, source, topic)
        path = unique_path(os.path.join(target_dir, fname + ".md"))
        _write_md(path, meta, markdown, method, now_str, now_str)
        history[url] = {
            "folder": folder, "file": path, "type": typ, "source": source,
            "topic": topic, "first_scraped_at": now_str,
            "last_checked_at": now_str, "last_updated_at": now_str,
            "first_date": today, "fingerprint": fingerprint,
        }
        log("  ✓ [新增] 附件已转换保存，正文 %d 字" % len(markdown))
        log("  ✓ 已保存: %s" % path)
        return "new", path

    if not os.path.exists(entry.get("file", "")):
        first_date = entry.get("first_date", today)
        first_at = entry.get("first_scraped_at", now_str)
        old_path = entry["file"]
        e_typ = entry.get("type") or typ
        e_src = entry.get("source") or source
        e_topic = entry.get("topic") or topic
        target_dir = target_dir_of(entry.get("folder", folder), e_typ)
        os.makedirs(target_dir, exist_ok=True)
        fname = build_filename(e_typ, first_date, e_src, e_topic)
        path = os.path.join(target_dir, fname + ".md")
        if (os.path.abspath(path) != os.path.abspath(old_path)
                and os.path.exists(old_path)):
            try:
                os.remove(old_path)
                metadata_remove(old_path)
                log("  （移除旧格式文件 %s）" % os.path.basename(old_path))
            except OSError as e:
                log("  ! 移除旧格式文件失败: %s" % e)
        _write_md(path, meta, markdown, method, first_at, now_str)
        entry["file"] = path
        entry["last_checked_at"] = now_str
        entry["last_updated_at"] = now_str
        entry["fingerprint"] = fingerprint
        log("  ✓ [重下] 本地文件丢失，附件已重新下载转换（正文 %d 字）" % len(markdown))
        log("  ✓ 已保存: %s" % path)
        return "recovered", path

    if entry.get("fingerprint") == fingerprint:
        entry["last_checked_at"] = now_str
        _maybe_upgrade_frontmatter(entry.get("file", ""), meta, markdown,
                                   method, entry)
        # 目录归位：历史遗留存放在 00-原始材料 的附件文件，安全迁入类型子文件夹
        maybe_relocate_entry(entry)
        log("  ✓ [无更新] 附件内容与本地版一致，跳过")
        log("     上次更新: %s | 本地: %s" % (
            entry.get("last_updated_at", "?"),
            os.path.basename(entry["file"])))
        return "unchanged", entry["file"]

    # 有更新：覆盖保存（命名要素与日期沿用首次登记）
    old_path = entry["file"]
    first_date = entry.get("first_date", today)
    first_at = entry.get("first_scraped_at", now_str)
    e_typ = entry.get("type") or typ
    e_src = entry.get("source") or source
    e_topic = entry.get("topic") or topic
    if (typ, source, topic) != (e_typ, e_src, e_topic):
        e_typ, e_src, e_topic = typ, source, topic
        entry["type"], entry["source"], entry["topic"] = e_typ, e_src, e_topic
    target_dir = target_dir_of(entry.get("folder", folder), e_typ)
    os.makedirs(target_dir, exist_ok=True)
    fname = build_filename(e_typ, first_date, e_src, e_topic)
    new_path = os.path.join(target_dir, fname + ".md")
    if os.path.abspath(new_path) != os.path.abspath(old_path):
        if os.path.exists(old_path):
            try:
                os.remove(old_path)
                metadata_remove(old_path)
                log("  （命名要素变化，移除旧文件 %s）" % os.path.basename(old_path))
            except OSError as e:
                log("  ! 移除旧文件失败: %s" % e)
    _write_md(new_path, meta, markdown, method, first_at, now_str)
    entry["folder"] = entry.get("folder", folder)
    entry["file"] = new_path
    entry["last_checked_at"] = now_str
    entry["last_updated_at"] = now_str
    entry["fingerprint"] = fingerprint
    log("  ✓ [更新] 附件有变化，已覆盖为最新版（正文 %d 字）" % len(markdown))
    log("  ✓ 已保存: %s" % new_path)
    return "updated", new_path


def process_task(task, history):
    """处理一条链接。返回 (status, filepath 或原因)。"""
    # 附件下载模式（第 6 列「附件」）走独立流程
    if task.get("attach"):
        return process_attachment(task, history)
    url, folder = task["url"], task["folder"]
    typ = task["type"]
    sub = type_subfolder(typ)
    log("-" * 62)
    log("[第 %d 条] %s" % (task["lineno"], url))
    log("  命名要素: %s | 目标文件夹: %s/%s" % (typ, folder, sub))

    entry = history.get(url)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    today = datetime.now().strftime("%Y%m%d")

    # ---- 抓取页面 ----
    fetched = fetch_page(url)
    if fetched is None:
        msg = "两条链路均未抓到内容（页面可能需要登录或加载失败）"
        if entry and not os.path.exists(entry.get("file", "")):
            msg += "；本地文件也不存在"
        return "failed", msg

    title, markdown, method_log = fetched
    method = method_log[-1] if method_log else "browser extract"
    # 来源/主题：手动输入优先，留空则自动取域名/页面标题
    source = task["source"] or domain_of(url)
    topic = task["topic"] or title or source
    page_title = title or topic
    # 数据清洗（落盘内容 = 清洗后文本；指纹基于清洗后文本，确保增量判定稳定，
    # 且升级后首次运行会自动把所有存量文件清洗一遍，无需额外重下）
    markdown = clean_markdown(markdown)
    fingerprint = fingerprint_of(markdown)
    meta = assemble_meta(task, url, source, topic, page_title, markdown)
    log("  · 元数据 | 效力层级:%s 发布日期:%s 状态:%s 文号:%s" % (
        meta.get("效力层级") or "-", meta.get("发布日期") or "-",
        meta.get("现行状态") or "-", meta.get("文号") or "-"))

    # ---- 无历史 → 新增下载 ----
    if entry is None:
        target_dir = target_dir_of(folder, typ)
        os.makedirs(target_dir, exist_ok=True)
        fname = build_filename(typ, today, source, topic)
        path = unique_path(os.path.join(target_dir, fname + ".md"))
        _write_md(path, meta, markdown, method, now_str, now_str)
        history[url] = {
            "folder": folder,
            "file": path,
            "type": typ,
            "source": source,
            "topic": topic,
            "first_scraped_at": now_str,
            "last_checked_at": now_str,
            "last_updated_at": now_str,
            "first_date": today,
            "fingerprint": fingerprint,
        }
        log("  ✓ [新增] 首次下载，正文 %d 字" % len(markdown))
        log("  ✓ 已保存: %s" % path)
        return "new", path

    # ---- 有历史：文件已丢失 → 重新下载（按当前规范 .md + 首次登记要素命名）----
    if not os.path.exists(entry.get("file", "")):
        first_date = entry.get("first_date", today)
        first_at = entry.get("first_scraped_at", now_str)
        old_path = entry["file"]
        # 用当前规范重建期望路径（避免沿用历史里过时的 .txt 扩展名）
        e_typ = entry.get("type") or typ
        e_src = entry.get("source") or source
        e_topic = entry.get("topic") or topic
        target_dir = target_dir_of(entry.get("folder", folder), e_typ)
        os.makedirs(target_dir, exist_ok=True)
        fname = build_filename(e_typ, first_date, e_src, e_topic)
        path = os.path.join(target_dir, fname + ".md")
        if os.path.abspath(path) != os.path.abspath(old_path) and os.path.exists(old_path):
            try:
                os.remove(old_path)
                metadata_remove(old_path)
                log("  （移除旧格式文件 %s）" % os.path.basename(old_path))
            except OSError as e:
                log("  ! 移除旧格式文件失败: %s" % e)
        _write_md(path, meta, markdown, method, first_at, now_str)
        entry["file"] = path
        entry["last_checked_at"] = now_str
        entry["last_updated_at"] = now_str
        entry["fingerprint"] = fingerprint
        log("  ✓ [重下] 本地文件丢失，已重新下载为最新格式（正文 %d 字）" % len(markdown))
        log("  ✓ 已保存: %s" % path)
        return "recovered", path

    # ---- 有历史且文件在：比对指纹 ----
    if entry.get("fingerprint") == fingerprint:
        entry["last_checked_at"] = now_str
        _maybe_upgrade_frontmatter(entry.get("file", ""), meta, markdown,
                                   method, entry)
        # 目录归位：若文件仍在旧的 00-原始材料（历史遗留），尝试迁入类型子文件夹
        maybe_relocate_entry(entry)
        cur = entry["file"]
        # 内容一致但仍是旧格式（.txt）→ 仅做格式转换，避免残留旧扩展名
        if cur.lower().endswith(".txt") and os.path.exists(cur):
            new_path = os.path.splitext(cur)[0] + ".md"
            try:
                os.rename(cur, new_path)
                entry["file"] = new_path
                metadata_remove(cur)
                metadata_upsert(meta, new_path,
                                entry.get("first_scraped_at", now_str),
                                entry.get("last_updated_at", now_str), method)
                log("  ↻ [格式转换] 内容一致，%s → %s" % (
                    os.path.basename(cur), os.path.basename(new_path)))
            except OSError as e:
                log("  ! 格式转换失败: %s" % e)
        log("  ✓ [无更新] 内容与本地版一致，跳过下载")
        log("     上次更新: %s | 本地: %s" % (
            entry.get("last_updated_at", "?"),
            os.path.basename(entry["file"])))
        return "unchanged", entry["file"]

    # ---- 有更新：覆盖保存（命名要素与日期均沿用首次登记，避免文件漂移）----
    old_path = entry["file"]
    first_date = entry.get("first_date", today)
    first_at = entry.get("first_scraped_at", now_str)
    # 以首次登记的命名要素生成为准；用户本次输入变化时同样更新登记值
    e_typ = entry.get("type") or typ
    e_src = entry.get("source") or source
    e_topic = entry.get("topic") or topic
    if (typ, source, topic) != (e_typ, e_src, e_topic):
        e_typ, e_src, e_topic = typ, source, topic
        entry["type"], entry["source"], entry["topic"] = e_typ, e_src, e_topic
    target_dir = target_dir_of(entry.get("folder", folder), e_typ)
    os.makedirs(target_dir, exist_ok=True)
    fname = build_filename(e_typ, first_date, e_src, e_topic)
    new_path = os.path.join(target_dir, fname + ".md")
    # 命名要素变化导致文件名变化时，删除旧文件避免残留
    if os.path.abspath(new_path) != os.path.abspath(old_path):
        if os.path.exists(old_path):
            try:
                os.remove(old_path)
                metadata_remove(old_path)
                log("  （命名要素变化，移除旧文件 %s）" % os.path.basename(old_path))
            except OSError as e:
                log("  ! 移除旧文件失败: %s" % e)
    _write_md(new_path, meta, markdown, method, first_at, now_str)
    entry["folder"] = entry.get("folder", folder)
    entry["file"] = new_path
    entry["last_checked_at"] = now_str
    entry["last_updated_at"] = now_str
    entry["fingerprint"] = fingerprint
    log("  ✓ [更新] 内容有变化，已覆盖为最新版（正文 %d 字）" % len(markdown))
    log("  ✓ 已保存: %s" % new_path)
    return "updated", new_path


# ---------- 主流程 ----------
def main():
    log("[输入解析] 读取 %s" % INPUT_FILE)
    tasks, errors = parse_input()
    if tasks is None:
        return 1

    if errors:
        log()
        log("⚠ 以下 %d 行格式有误，已跳过：" % len(errors))
        for lineno, raw, reason in errors:
            log("  第 %d 行: %s" % (lineno, reason))
            log("    原文: %s" % raw)

    # 存量升级（无需浏览器/联网）：① 按类型归位到 00-法律法规 等子文件夹；
    # ② 对已下载文件做一次本地清洗并更新指纹。
    # 仅处理本次 input.txt 涉及的链接，避免误动无关历史文件。
    history = load_history()
    task_urls = {t["url"] for t in tasks}
    log("[存量升级] 检查历史文件归位与清洗 ...")
    cleaned_n, moved_n = upgrade_existing_files(history, allowed_urls=task_urls)
    if cleaned_n or moved_n:
        log("  已完成：清洗 %d 个文件，归位 %d 个文件" % (cleaned_n, moved_n))
        save_history(history)
    else:
        log("  无需处理（本次链接的文件均已在类型子文件夹且已清洗）")

    if not tasks:
        log()
        log("没有可执行的任务。请检查 input.txt（# 开头与空行会被忽略）。")
        return 0

    log()
    log("共 %d 条任务待处理。" % len(tasks))
    log()

    if not check_opencli():
        return 1

    stats = {"new": [], "updated": [], "recovered": [],
             "unchanged": [], "failed": []}

    for task in tasks:
        try:
            set_task_timeout(TASK_TIMEOUT)   # 每条任务 3 分钟预算，防止永久阻塞
            status, info = process_task(task, history)
        except Exception as e:
            status, info = "failed", "未预期异常: %s" % e
        finally:
            clear_task_timeout()
        if status == "failed":
            record_error("%s | %s" % (task.get("url", ""), info))
        stats.setdefault(status, []).append(info)
        save_history(history)  # 每条处理完即落盘，中断可续跑

    # 释放浏览器会话
    run_opencli(["browser", SESSION, "close"], timeout=30)

    # 兜底：本轮检测到但仍残留在下载文件夹的附件（docx/pdf 等）统一移入废纸篓
    try:
        leftover = sweep_attachment_downloads()
        if leftover:
            log()
            log("  ↻ 已把 %d 个本轮下载附件移入废纸篓（可在废纸篓中找回）" % leftover)
    except Exception:
        pass

    # 汇总
    log()
    log("=" * 62)
    log("运行汇总  " + datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    log("=" * 62)
    log("  新增: %d 条 | 更新: %d 条 | 文件丢失重下: %d 条 | "
        "无更新跳过: %d 条 | 失败: %d 条 | 格式错误: %s 行" % (
            len(stats["new"]), len(stats["updated"]), len(stats["recovered"]),
            len(stats["unchanged"]), len(stats["failed"]),
            len(errors) if errors else 0))
    labels = [("new", "新增"), ("updated", "更新"), ("recovered", "文件丢失重下"),
              ("unchanged", "无更新跳过"), ("failed", "失败")]
    for key, label in labels:
        items = stats.get(key, [])
        if items:
            log()
            log("  %s清单（%d）：" % (label, len(items)))
            for it in items:
                log("    · %s" % it)
    log()

    # 写运行报告
    report_name = "运行报告-%s.log" % datetime.now().strftime("%Y%m%d-%H%M%S")
    report_path = os.path.join(TOOL_DIR, report_name)
    with open(report_path, "w", encoding="utf-8") as f:
        f.write("\n".join(LOG_LINES) + "\n")
    log("运行报告已保存: %s" % report_path)
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\n已手动中断。")
        sys.exit(130)
