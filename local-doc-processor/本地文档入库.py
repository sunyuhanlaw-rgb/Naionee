# -*- coding: utf-8 -*-
"""
本地文档入库工具（单文件整合版）
---------------------------------
输入配置：本地.txt，每行一条任务，竖线 | 分隔（# 开头为注释）：
  类型 | 主题 | 源文件夹路径 | 知识库文件夹[/子文件夹] | [可选子文件夹] | [备用字段]
例：合同文本 | 货代 | /Users/<你的用户名>/Desktop/学习素材/海事海商 | 海事海商与涉外/03-合同文本
类型=合同文本 的文档还会额外脱敏：船名（如“海通交6”轮）、具体年月日、具体金额。
用法：双击 双击启动-本地文档入库.command 即可运行，无需打开终端。
如需调整 清洗/脱敏/白名单/我方当事人名单/专项脱敏范围，改本文件顶部 “★ 配置区”。
"""
"""
local_doc_processor / py —— 可配置项中心
================================================
双击运行前可以按需修改本文件：
  * 输入文件 本地.txt 放“要抓取的本地文件夹路径”（每行一个，# 开头为注释）
  * 输出位置、清洗开关、脱敏开关与白名单、裁判文书/合同字段抽取相关阈值都集中在这里。
修改后保存，重新双击启动即可生效（无需改其它文件）。
"""
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
# 知识库根目录 = 本工具目录的父目录（工具位于：知识库/local_doc_processor）
KB_ROOT = os.path.dirname(BASE_DIR)

# ---------------------------------------------------------------------------
# 一、输入 / 输出
# ---------------------------------------------------------------------------
# 任务清单（本地.txt）：每行一条，竖线 | 分隔，# 开头为注释：
#   类型 | 主题 | 源文件夹路径 | 知识库文件夹[/子文件夹] | [可选子文件夹] | [备用字段]
# 例：合同文本 | 货代 | /Users/<你的用户名>/Desktop/学习素材/海事海商 | 海事海商与涉外/03-合同文本
# （可用环境变量 LDP_INPUT 临时指定其它清单，供测试/批处理使用）
INPUT_FILE = os.environ.get("LDP_INPUT", os.path.join(BASE_DIR, "本地.txt"))

# 双击运行时“直接回车”使用的默认输出子目录名（建在 知识库 根目录下）：
#   若运行时输入的是纯名称（如 入库输出），则建在 <知识库>/入库输出 下；
#   若输入的是以 / 开头的完整路径，则直接使用该路径作为输出根目录。
OUTPUT_DEFAULT_NAME = "本地文档入库"
KB_KNOWN_SUBDIRS = ("典型案例", "海事海商与涉外", "商事纠纷", "劳动纠纷", "婚姻家事",
                    "公司非诉", "普通合同纠纷", "执行", "00-法律法规")  # 提示用：可输出到这些既有分类下

# 每次运行后在工具目录生成的报告文件前缀
REPORT_PREFIX = "转换报告-"
ERROR_LOG = os.path.join(BASE_DIR, "转换错误.log")

# 参与转换的文件类型（不修改原文件，只在输出目录生成 .md）
SUPPORTED_EXTS = (".pdf", ".doc", ".docx")

# 遍历时跳过的目录名
SKIP_DIR_NAMES = {".git", "__pycache__", ".DS_Store", ".workbuddy", ".venv"}

# PDF 解析引擎：'pypdf'（默认，轻量）或 'pdfplumber'（更稳，需已安装 pdfplumber）
# 引擎提取不到文本时，若另一引擎可用会自动兜底尝试一次。
PDF_ENGINE = "pypdf"
# macOS 系统自带的文档转换工具（老式 .doc 解析用，无需额外安装）
TEXTUTIL = "/usr/bin/textutil"

# ---------------------------------------------------------------------------
# 二、清洗开关（cleaner.py）
# ---------------------------------------------------------------------------
USE_SED = True                 # 第一层固定模式清洗：优先用系统 sed（macOS/Linux 自带），失败自动回落 Python
CLEAN_HEADER_FOOTER = True     # 删除页眉页脚整行（页码、分隔线、“机密/内部资料”落款等）
CLEAN_LINEBREAK = True         # 修复断行（中文标点后断行 / 无标点被拆行的合并）
CLEAN_PUNCT = True             # 统一标点（默认统一为中文标点，见 PUNCT_TARGET）
CLEAN_GARBAGE = True           # 删除零宽字符、Unicode 替换符、控制符等乱码
PUNCT_TARGET = "zh"            # 'zh'=转为中文标点；'en'=转为半角标点（小数/编号不动）
MAX_BLANK_LINES = 1            # 连续空行最多保留几行（1=单空行分段）
DETECT_HEADINGS = True         # 简单标题识别：文档开头短行（无句读、含关键词）自动转为 # 一级标题

# 页眉页脚“整行删除”模式（Python 正则；sed 层只取其中 ASCII 安全子集，二者结果一致）
HEADER_FOOTER_PATTERNS = [
    r"^\s*[-–—_~=]{3,}\s*$",                                  # 纯分隔线
    r"^\s*第\s*[0-9０-９一二三四五六七八九十百千]+\s*页\s*(?:共\s*[0-9０-９一二三四五六七八九十百千]+\s*页)?\s*$",
    r"^\s*[-–—]?\s*[0-9０-９]{1,3}\s*[-–—]?\s*$",             # 独立页码（- 3 - / 12）
    r"^\s*(?:Page|PAGE|page)\s*\d+\s*(?:of|/)\s*\d+\s*$",      # Page 1 of 10
    r"^\s*(?:机密|绝密|秘密|内部资料|内部文件|仅供参考|仅限内部使用|对外提供需审批|公司内部机密)[^。\n]{0,24}$",
    r"^\s*(?:Confidential|STRICTLY PRIVATE|INTERNAL ONLY|COPYRIGHT.*RESERVED)\s*$",
]

# 断行合并时的“行尾”判断：以这些标点结尾的行视为段落结束，不与其后行合并
SENTENCE_END_CHARS = "。！？；：”’）》】」〕！？;:"
# 行首缩进保护：下一行若以这些字符开头，则视为新段（不并入上一行）
BREAK_PROTECT_STARTS = ("（", "(", "【", "第", "一、", "二、", "三、", "四、", "五、", "六、", "七、", "八、", "九、", "十、", "答", "原", "被", "上", "下", "代", "委")

# 需要转成 # 一级标题的“文档首部标题”关键词（出现于前 N 行的短行）
TITLE_KEYWORDS = ("判决书", "裁定书", "调解书", "决定书", "起诉状", "上诉状", "答辩状", "反诉状", "代理词",
                  "法律意见书", "律师函", "质证意见", "补充协议", "合同", "协议", "承诺书", "声明", "公证书")

# ---------------------------------------------------------------------------
# 三、脱敏开关（masker.py）——每类可单独开关
# ---------------------------------------------------------------------------
MASK_ENABLED = True
# 姓名遮盖方式：'keep_surname'=保留姓氏（张**）；'full'=整体替换为 [姓名]
NAME_MASK_MODE = "keep_surname"
# 各类脱敏开关（名称见 masker.py 中 RULES 的 key）
MASK_ON = {
    "company":   True,   # 公司/机构名称
    "name":      True,   # 自然人姓名（角色上下文触发，如 原告：张三）
    "idcard":    True,   # 居民身份证号（15/18 位，含尾号 X）
    "credit":    True,   # 统一社会信用代码（18 位字母数字）
    "bankcard":  True,   # 银行卡号（13~19 位，Luhn 校验）
    "mobile":    True,   # 手机号（1 开头 11 位）
    "landline":  True,   # 固定电话（含区号）
    "swift":     True,   # SWIFT/BIC 代码
    "email":     True,   # 电子邮箱
    "address":   True,   # 详细地址（到路/街/小区一级，避免误伤机构名）
    # —— 合同文本专项（仅对 EXTRA_MASK_TYPES 内的“类型”生效，见下方）——
    "ship":      True,   # 船名（如“海通交6”轮 / 新海通10轮）→ 保留引号与“轮”，船名换 [船名]
    "date":      True,   # 具体年月日（2021年6月30日 / 二〇二一年六月三十日 / 2021-06-30）→ [日期]
    "amount":    True,   # 具体金额（人民币120000元 / USD 12,500.00 / 88000元）→ 保留币种词 + [金额]
}
# 脱敏白名单：脱敏完成后按原样恢复。发布版默认留空；
# 个人使用请填入“不希望被遮盖的名称”（如本所名称、本人姓名等）。
MASK_WHITELIST = []
# “我方当事人/委托方”名单：合同类文档命中后可自动判断“代表哪方”（甲方/乙方）；也会自动加入白名单
CLIENT_NAMES = []
# 脱敏占位标签（展示用；姓名类按 NAME_MASK_MODE 处理）
TAG = {"company": "[公司]", "idcard": "[身份证]", "credit": "[统一代码]", "bankcard": "[银行卡]",
       "mobile": "[手机号]", "landline": "[电话]", "swift": "[SWIFT]", "email": "[邮箱]", "address": "[地址]",
       "ship": "[船名]", "date": "[日期]", "amount": "[金额]"}

# ---------------------------------------------------------------------------
# 四、文档类型识别与字段抽取（meta.py）
# ---------------------------------------------------------------------------
# 文书种类识别：文件名/正文命中任一关键词即归为该种类；顺序靠前者优先
DOC_KIND_RULES = [
    ("判决书",  ("民事判决书", "刑事判决书", "行政判决书", "判决书")),
    ("裁定书",  ("民事裁定书", "刑事裁定书", "行政裁定书", "裁定书")),
    ("调解书",  ("民事调解书", "调解书")),
    ("决定书",  ("决定书",)),
    ("起诉状",  ("民事起诉状", "刑事自诉状", "起诉状", "起诉书")),
    ("上诉状",  ("上诉状", "上诉书")),
    ("反诉状",  ("反诉状",)),
    ("答辩状",  ("答辩状",)),
    ("代理词",  ("代理词",)),
    ("质证意见", ("质证意见", "质证提纲")),
    ("法律意见书", ("法律意见书", "法律意见")),
    ("律师函",  ("律师函", "律师函告")),
    ("强制执行申请书", ("强制执行申请书", "执行申请书", "执行异议申请书")),
    ("合同",    ("合同",)),
    ("协议书",  ("协议书", "补充协议", "合作框架协议")),
    ("承诺函",  ("承诺函", "担保函", "保函")),
    ("通知函",  ("催告函", "通知函", "告知函")),
    ("会议纪要", ("会议纪要", "备忘录")),
]
KIND_CATEGORY = {  # 种类 -> 大类型（决定 front matter 必填字段组）
    "判决书": "法律文书", "裁定书": "法律文书", "调解书": "法律文书", "决定书": "法律文书",
    "起诉状": "法律文书", "上诉状": "法律文书", "反诉状": "法律文书", "答辩状": "法律文书",
    "代理词": "法律文书", "质证意见": "法律文书", "法律意见书": "法律文书", "律师函": "法律文书",
    "强制执行申请书": "法律文书", "会议纪要": "其他",
    "合同": "合同", "协议书": "合同", "承诺函": "合同", "通知函": "合同",
}
DEFAULT_KIND = "其他"

# 裁判文书当事人角色（正文抽取 / 姓名脱敏共用）
PARTY_ROLES = ("原告", "被告", "上诉人", "被上诉人", "第三人", "申请人", "被申请人",
               "申诉人", "被申诉人", "原审原告", "原审被告", "再审申请人", "被执行人", "申请执行人")
# 姓名脱敏的角色上下文（比 PARTY_ROLES 更宽，含代理人/法定代表人/合同双方等）
NAME_ROLES = PARTY_ROLES + ("法定代表人", "委托诉讼代理人", "委托代理人", "诉讼代理人", "辩护人",
                            "负责人", "董事长", "总经理", "执行董事", "监事", "出借人", "借款人",
                            "保证人", "抵押人", "出质人", "出租人", "承租人", "托运人", "承运人",
                            "收货人", "出卖人", "买受人", "委托人", "受托人", "用人单位", "甲方", "乙方", "丙方",
                            "审判长", "审判员", "代理审判员", "人民陪审员", "书记员", "助理审判员",
                            "合议庭成员")
# 公司/机构名称后缀（含中英文，长后缀在前避免贪心错切）
COMPANY_SUFFIXES = (
    "股份有限公司", "有限责任公司", "集团有限公司", "有限公司", "股份有限公司分公司", "分行", "支行",
    "律师事务所", "会计师事务所", "事务所", "合作社", "集团有限公司", "集团", "总公司", "公司",
    "银行", "保险公司", "船务公司", "物流公司", "贸易公司",
)
COMPANY_SUFFIX_EN = (r"LTD\.?", r"LLC", r"INC\.?", r"LIMITED", r"CO\.?\s*,?\s*LTD\.?")

# 法院名称识别（判决书开头第一行通常为法院名，须保留不脱敏）
COURT_RE = r"[\u4e00-\u9fa5]{2,14}(?:高级人民法院|中级人民法院|海事法院|铁路运输法院|知识产权法院|金融法院|人民法院)"

# 邮箱域名保留与否等已在 masker.py 内实现；此处仅占位说明
HIDE_EMAIL_USER = True  # True=整个邮箱替换为 [邮箱]；False=仅隐藏@前用户名

# 裁判结果摘要截取长度（字）
SUMMARY_MAX_LEN = 600
SUMMARY_FROM_KEYWORDS = ("判决如下", "裁定如下", "调解协议如下", "裁判如下", "判决、裁定如下")
SUMMARY_STOP_KEYWORDS = ("如不服本判决", "如不服本裁定", "本判决为终审", "本裁定为终审", "审判长", "以上", "本调解书经")

# 合同文本专项脱敏的应用范围：任务行“类型”（front matter 类型）属于该集合时才执行
# 船名 / 具体日期 / 具体金额 三组遮盖（默认仅“合同文本”；如也用于“合同”可自行加项）
EXTRA_MASK_TYPES = ("合同文本",)

# ---------------------------------------------------------------------------
# ★ 三层检测机制（架构参考开源项目 legal-anonymizer）
#   第1层 正则规则层：始终启用，见上方 MASK_ON 各项与 masker 段全量正则/角色规则
#   第2层 中文 NER 层（CLUENER）：CN_NER_ENABLED=True 时尝试加载
#        transformers + uer/roberta-base-finetuned-cluener2020-chinese；
#        依赖(torch/transformers)或模型缺失/加载失败时自动降级为仅正则层，
#        不影响结果正确性、只影响“无角色上下文的姓名/公司”召回，运行报告会给出启用方法。
#   第3层 英文 LLM 层（可选，默认关闭）：处理英文/拉丁文字法律文本中的
#        人名/公司/邮箱/电话/地址/密钥等；走 OpenAI 兼容 chat 接口（可用
#        OpenAI / DeepSeek / Kimi / 本地 Ollama(vLLM) 等），密钥建议用环境变量提供。
# ---------------------------------------------------------------------------
CN_NER_ENABLED = True
CN_NER_MODEL = os.environ.get("LDP_CN_NER_MODEL",
                              "uer/roberta-base-finetuned-cluener2020-chinese")
CN_NER_MIN_SCORE = 0.70            # CLUENER 置信阈值（≥0.7 压低误报）
CN_NER_MAX_CHARS = 380             # 单段最大字符数（模型 max_position 512，留安全余量）

LLM_ENABLED = False                # 英文 LLM 层总开关（默认关闭）
LLM_API_KEY = os.environ.get("LDP_LLM_API_KEY", "")     # 建议用环境变量，勿硬编码
LLM_BASE_URL = os.environ.get("LDP_LLM_BASE_URL", "https://api.openai.com/v1")
LLM_MODEL = os.environ.get("LDP_LLM_MODEL", "gpt-4o-mini")
LLM_TIMEOUT = 60


# 输出 metadata.json 的 schema 标记（与既有知识库风格一致）
METADATA_SCHEMA = "localdoc-metadata"
METADATA_VERSION = 1


# =====================================================================
# 模块：parser 解析模块
# =====================================================================

"""
local_doc_processor / parser.py —— 文档解析模块
==================================================
支持 .pdf / .doc / .docx，输出为“尽量保留段落结构的纯文本”，供 cleaner 清洗。

引擎策略：
  * PDF   ：pypdf（默认，纯 Python）；提取为空时若安装了 pdfplumber 自动兜底一次。
  * DOCX  ：python-docx（段落 + 表格 -> Markdown 管道表；Word 标题样式 -> # 前缀）。
  * DOC   ：macOS 用系统 /usr/bin/textutil（无额外依赖，中文支持好）；
            Windows/Linux 依次尝试 antiword -> LibreOffice(soffice) 转换；
            都不可用时抛 ParserError，由主流程记录后跳过。

任何文件解析失败都只抛 ParserError，绝不改动原文件。
"""
import os
import shutil
import subprocess
import tempfile



class ParserError(Exception):
    """解析失败（原因已可读）。"""


def list_source_files(paths):
    """遍历用户给出的文件夹列表，产出 (绝对路径, 相对路径) 的待处理文件。

    relative_to = 该源文件夹本身（输出时用于镜像子目录结构）。
    """
    results = []
    for root in paths:
        root = os.path.abspath(root)
        if not os.path.isdir(root):
            continue
        for dirpath, dirnames, filenames in os.walk(root):
            dirnames[:] = [d for d in dirnames if d not in SKIP_DIR_NAMES]
            for fn in sorted(filenames):
                if fn.lower().endswith(SUPPORTED_EXTS):
                    full = os.path.join(dirpath, fn)
                    rel = os.path.relpath(full, root)
                    results.append((full, rel, root))
    return results


def get_text(path):
    """按扩展名分派解析，返回纯文本。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        return parse_pdf(path)
    if ext == ".docx":
        return parse_docx(path)
    if ext == ".doc":
        return parse_doc(path)
    raise ParserError(f"不支持的文件类型：{ext}")


# ---------------------------------------------------------------------------
# PDF
# ---------------------------------------------------------------------------
def parse_pdf(path):
    text = _parse_pdf_pypdf(path)
    if text is None or not text.strip():
        text = _parse_pdf_plumber(path)  # 未安装时内部返回 None
    if not (text or "").strip():
        raise ParserError("PDF 无文本层（疑似扫描件/图片型 PDF），请先 OCR")
    return text


def _parse_pdf_pypdf(path):
    try:
        from pypdf import PdfReader
    except ImportError as e:
        raise ParserError("缺少依赖 pypdf，请安装：pip install pypdf") from e
    try:
        reader = PdfReader(path)
        parts = []
        for page in reader.pages:
            try:
                parts.append(page.extract_text() or "")
            except Exception:
                parts.append("")
        return "\n".join(parts)
    except Exception as e:
        raise ParserError(f"pypdf 读取失败：{e}") from e


def _parse_pdf_plumber(path):
    try:
        import pdfplumber  # noqa
    except ImportError:
        return None
    try:
        parts = []
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                parts.append(page.extract_text(x_tolerance=2, y_tolerance=3) or "")
        return "\n".join(parts)
    except Exception:
        return None


# ---------------------------------------------------------------------------
# DOCX
# ---------------------------------------------------------------------------
def parse_docx(path):
    try:
        import docx
    except ImportError as e:
        raise ParserError("缺少依赖 python-docx，请安装：pip install python-docx") from e

    _LEVEL_BY_NAME = {
        "Title": 0, "标题": 0, "标题 1": 1, "Heading 1": 1, "Heading 2": 2, "标题 2": 2,
        "Heading 3": 3, "标题 3": 3, "Heading 4": 4, "标题 4": 4, "Heading 5": 5, "标题 5": 5,
        "Heading 6": 6, "标题 6": 6, "Heading 7": 7, "标题 7": 7, "Heading 8": 8, "标题 8": 8,
        "Heading 9": 9, "标题 9": 9,
    }
    try:
        document = docx.Document(path)
    except Exception as e:
        raise ParserError(f"python-docx 打开失败：{e}") from e

    lines = []

    def _paragraph_text(p):
        # p 可能是 Paragraph 包装对象或底层 CT_P 元素；只取 w:t 叶子文本，
        # 避免把段落元素自身的 text 属性重复拼接（否则整段会 3 倍重复）
        el = p._p if hasattr(p, "_p") else p
        parts = []
        for node in el.iter():
            tag = node.tag.rsplit("}", 1)[-1]
            if tag == "t" and node.text:
                parts.append(node.text)
            elif tag == "tab":
                parts.append(" ")
            elif tag == "br":
                parts.append("\n")
        return "".join(parts)

    # 按文档真实顺序遍历段落与表格（CT_P/CT_Tbl 需先包装成 Paragraph/Table）
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    def _flush_para(p):
        style = (p.style.name or "") if p.style is not None else ""
        text = _paragraph_text(p).strip()
        if not text:
            lines.append("")
            return
        lvl = _LEVEL_BY_NAME.get(style)
        if lvl is not None:
            lines.append("#" * (lvl + 1) + " " + text)
            return
        if style.startswith("Heading") or "标题" in style:
            import re as _re
            m = _re.search(r"(\d+)", style)
            lvl = int(m.group(1)) if m else 1
            lines.append("#" * (lvl + 1) + " " + text)
            return
        lines.append(text)

    for child in document.element.body.iterchildren():
        if isinstance(child, CT_P):
            _flush_para(Paragraph(child, document))
        elif isinstance(child, CT_Tbl):
            table = Table(child, document)
            for row in table.rows:
                cells = []
                for cell in row.cells:
                    t = " ".join(_paragraph_text(p) for p in cell.paragraphs).strip()
                    t = t.replace("|", "\\|").replace("\n", " ")
                    cells.append(t)
                lines.append("| " + " | ".join(cells) + " |")
            lines.append("")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# DOC（老式二进制 Word）
# ---------------------------------------------------------------------------
def parse_doc(path):
    if TEXTUTIL and os.path.exists(TEXTUTIL):
        txt = _doc_via_textutil(path)
        if txt is not None:
            return txt
    if shutil.which("antiword"):
        try:
            proc = subprocess.run(["antiword", "-m", "UTF-8.txt", path],
                                  capture_output=True, timeout=60)
            if proc.returncode == 0:
                return proc.stdout.decode("utf-8", errors="replace")
        except Exception:
            pass
    # LibreOffice 兜底：doc -> docx -> python-docx
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        tmpdir = tempfile.mkdtemp(prefix="ldp_doc_")
        try:
            proc = subprocess.run([soffice, "--headless", "--convert-to", "docx",
                                   "--outdir", tmpdir, path], capture_output=True,
                                  timeout=120)
            if proc.returncode == 0:
                out = os.path.join(tmpdir, os.path.splitext(os.path.basename(path))[0] + ".docx")
                if os.path.exists(out):
                    return parse_docx(out)
        except Exception:
            pass
        finally:
            try:
                shutil.rmtree(tmpdir, ignore_errors=True)
            except Exception:
                pass
    raise ParserError(
        ".doc 解析不可用：请安装 antiword（或 LibreOffice），本机为 macOS 时应能使用 textutil")


def _doc_via_textutil(path):
    """macOS textutil：/usr/bin/textutil -convert txt -output <tmp> <file>"""
    tmpdir = tempfile.mkdtemp(prefix="ldp_doc_")
    out_path = os.path.join(tmpdir, "doc.txt")
    try:
        proc = subprocess.run([TEXTUTIL, "-convert", "txt",
                               "-output", out_path, "-encoding", "UTF-8", path],
                              capture_output=True, timeout=60)
        if proc.returncode != 0 or not os.path.exists(out_path):
            return None
        with open(out_path, encoding="utf-8", errors="replace") as f:
            return f.read()
    except Exception:
        return None
    finally:
        try:
            shutil.rmtree(tmpdir, ignore_errors=True)
        except Exception:
            pass


# =====================================================================
# 模块：cleaner 清洗模块
# =====================================================================

"""
local_doc_processor / cleaner.py —— 格式清洗模块
==================================================
流水线：解析出的纯文本 -> 清洗（页眉页脚/断行/标点/乱码）-> 脱敏 -> Markdown

清洗采用“黄金搭档”两层策略：
  第一层 固定模式：优先调用系统 sed（subprocess）按行删除固定噪音（页码、分隔线、
         机密落款、行尾空白），sed 不可用或执行失败时自动回落 Python 正则实现；
  第二层 上下文逻辑：换行修复、标点统一、乱码清除、连续空行压缩（Python 实现，
         不依赖 sed，避免对中文/编号误伤）。

所有操作只作用于内存中的文本，绝不修改原始文件。
"""
import os
import re
import shutil
import subprocess
import sys
import tempfile


# ---------------------------------------------------------------------------
# sed 固定规则（POSIX ERE，均为“整行删除”或行尾裁剪；刻意保持 ASCII 安全，
# 含中文区间的页眉页脚由 Python 层的 HEADER_FOOTER_PATTERNS 全量兜底）
# ---------------------------------------------------------------------------
SED_RULES = [
    "/^[[:space:]]*[-_~=]{3,}[[:space:]]*$/d",                              # 纯分隔线
    "/^[[:space:]]*-?[[:space:]]*[0-9]{1,3}[[:space:]]*-?[[:space:]]*$/d",  # 独立页码
    "/^[[:space:]]*(Page|PAGE|page)[[:space:]]*[0-9]+([[:space:]]*(of|/)[[:space:]]*[0-9]+)?[[:space:]]*$/d",
    "/^[[:space:]]*(Confidential|STRICTLY PRIVATE|INTERNAL ONLY)[[:space:]]*$/d",
    "/^[[:space:]]*(机密|绝密|秘密|内部资料|内部文件|仅供参考|仅限内部使用|公司内部机密|对外提供需审批)[[:space:]]*$/d",
    "/^[[:space:]]*[0-9]{1,3}[[:space:]]*$/d",                              # 纯数字行（PDF 页码残留）
    "s/[[:space:]]+$//",                                                    # 行尾空白
]


def _run_sed(text):
    """把 text 交给系统 sed 处理；失败返回 None（调用方回落 Python 实现）。"""
    if shutil.which("sed") is None:
        return None
    tmp_in = tmp_out = None
    try:
        with tempfile.NamedTemporaryFile("w", suffix=".txt", delete=False,
                                         encoding="utf-8") as f:
            f.write(text)
            tmp_in = f.name
        fd, tmp_out = tempfile.mkstemp(suffix=".txt")
        os.close(fd)
        cmd = ["sed", "-E"]
        for rule in SED_RULES:
            cmd += ["-e", rule]
        with open(tmp_out, "w", encoding="utf-8") as out_f:
            proc = subprocess.run(cmd + [tmp_in], stdout=out_f,
                                  stderr=subprocess.PIPE, timeout=30)
        if proc.returncode != 0:
            return None
        with open(tmp_out, encoding="utf-8", errors="replace") as f:
            return f.read()
    except Exception:
        return None
    finally:
        for p in (tmp_in, tmp_out):
            if p:
                try:
                    os.remove(p)
                except OSError:
                    pass


# ---------------------------------------------------------------------------
# 1. 删除页眉页脚整行（Python 全量实现；sed 成功后仍会再跑一遍，双保险）
# ---------------------------------------------------------------------------
def _remove_header_footer_lines(text):
    for pat in HEADER_FOOTER_PATTERNS:
        try:
            text = re.sub(re.compile(pat, re.M), "", text)
        except re.error:
            continue
    return text


# ---------------------------------------------------------------------------
# 2. 修复断行（把被解析器切断的句子重新拼回段落）
# ---------------------------------------------------------------------------
def _join_break_lines(text):
    lines = text.split("\n")
    out = []
    for line in lines:
        stripped = line.rstrip()
        if not stripped.strip():
            out.append("")
            continue
        if out:
            prev = out[-1]
            if prev and prev != "":
                # 上一行以句读结尾 -> 新段
                if prev.endswith(tuple(SENTENCE_END_CHARS)):
                    out.append(stripped)
                    continue
                # 本行是新段开头（缩进、编号、角色词等）-> 不并入上一行
                if stripped.startswith(BREAK_PROTECT_STARTS) or stripped.startswith(" "):
                    out.append(stripped)
                    continue
                # Markdown 标题/表格行不参与拼接
                if prev.startswith("#") or stripped.startswith("#"):
                    out.append(stripped)
                    continue
                if prev.startswith("|") or stripped.startswith("|"):
                    out.append(stripped)
                    continue
                # 两个都很短的连续行（标题/法院名/审判人员/日期落款/行尾数字）视为独立行，
                # 避免“宁波海事法院民 事 判 决 书”“审判长王强审判员陈静”粘连
                if len(prev) < 16 and len(stripped) < 16:
                    out.append(stripped)
                    continue
                # 英文连字符断词：abc-<nl>def
                if prev.endswith("-") and stripped[:1].isascii() and stripped[:1].isalnum():
                    out[-1] = prev[:-1] + stripped
                    continue
                # 普通断行合并：中文间不加空格，ASCII 词间加空格
                sep = " " if (_is_ascii_word(prev[-1:]) and _is_ascii_word(stripped[:1])) else ""
                out[-1] = prev + sep + stripped
                continue
        out.append(stripped)
    return "\n".join(out)


def _is_ascii_word(ch):
    return bool(ch) and ch.isascii() and (ch.isalnum() or ch in "%&@#.")


# ---------------------------------------------------------------------------
# 3. 统一标点（默认统一为中文标点；仅在“中文语境”内转换，避免误伤数字/编号）
# ---------------------------------------------------------------------------
_ZH = {"，": ",", "？": "?", "；": ";", "：": ":"}
_EN = {",": "，", "?": "？", ";": "；", ":": "："}

# 左邻 = 中文/中文标点/全角闭括号/右引号/数字；右邻 = 中文/中文标点/全角开括号/左引号/数字
_LEFT_ZH = "[\u4e00-\u9fa5\u3001\uff09\u3011\u300d\u2019\u201d]"
_RIGHT_ZH = "[\u4e00-\u9fa5\u3001\uff08\u3010\u300c\u2018\u201c]"
_LEFT_EN = _LEFT_ZH
_RIGHT_EN = _RIGHT_ZH


def _normalize_punct(text, target="zh"):
    """统一标点：仅在“中文语境（两侧为中文/括号/引号/数字）”内转换。

    数字之间（3,200 / 2021:2022 / a:b）与纯英文段落保持原样，避免误伤编号。
    """
    def conv(m):
        left, punct, right = m.group("l"), m.group("p"), m.group("r")
        if (re.fullmatch(r"[0-9０-９A-Za-z．·%]", left)
                and re.fullmatch(r"[0-9０-９A-Za-z．·%]", right)):
            return m.group(0)
        if target == "zh":
            punct = _EN.get(punct, punct)
        else:
            punct = _ZH.get(punct, punct)
        return left + punct + right

    if target == "zh":
        pattern = re.compile(r"(?P<l>%s|[0-9０-９])\s*(?P<p>[,?;:])\s*(?P<r>%s|[0-9０-９])"
                             % (_LEFT_ZH, _RIGHT_ZH))
    else:
        pattern = re.compile(r"(?P<l>%s|[0-9０-９])\s*(?P<p>[，？；：])\s*(?P<r>%s|[0-9０-９])"
                             % (_LEFT_EN, _RIGHT_EN))
    return pattern.sub(conv, text)


# ---------------------------------------------------------------------------
# 4. 乱码 / 不可见字符清除
# ---------------------------------------------------------------------------
_GARBAGE_RE = re.compile(
    r"[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f\ufeff\u200b-\u200f\u202a-\u202e"
    r"\ufffd\ufffe\uffff\u00ad\u061c\u2060-\u206f]"
)


def _remove_garbage(text):
    text = _GARBAGE_RE.sub("", text)
    text = text.replace("\u00a0", " ")
    text = re.sub(r"\u0009+ +", " ", text)
    return text


# ---------------------------------------------------------------------------
# 5. 连续空行压缩
# ---------------------------------------------------------------------------
def _collapse_blank_lines(text, keep=1):
    lines, blank = [], 0
    for ln in text.split("\n"):
        if ln.strip():
            blank = 0
            lines.append(ln.rstrip())
        else:
            blank += 1
            if blank <= keep:
                lines.append("")
    while lines and lines[0] == "":
        lines.pop(0)
    while lines and lines[-1] == "":
        lines.pop()
    return "\n".join(lines)


def _ensure_para_gaps(text):
    """让相邻的正文段落之间补一个空行（Markdown 段落分隔）。

    Word 类源文件每一行本身即一个段落；PDF 合并后的每一行即一个自然段。
    表格行（|…| 相邻）不插入空行，保持表格完整。
    """
    lines = text.split("\n")
    out = []
    for i, ln in enumerate(lines):
        out.append(ln)
        nxt = lines[i + 1] if i + 1 < len(lines) else ""
        if ln.strip() and nxt.strip():
            if not (ln.lstrip().startswith("|") and nxt.lstrip().startswith("|")):
                out.append("")
    return _collapse_blank_lines("\n".join(out), keep=1)


# ---------------------------------------------------------------------------
# 对外主函数
# ---------------------------------------------------------------------------
def clean_text(text, use_sed=None, join_lines=True):
    """清洗解析出的原始文本，返回可写入 md 正文的干净文本。

    join_lines=True  （PDF）：把被解析器切断的行合并回自然段；
    join_lines=False （DOC/DOCX）：每行本身即一个段落，不做行合并。
    """
    if text is None:
        text = ""
    if use_sed is None:
        use_sed = USE_SED and sys.platform != "win32"

    # 第一层：固定模式（sed 优先；失败自动回落 Python 全量实现）
    if CLEAN_HEADER_FOOTER and use_sed:
        sed_ok = _run_sed(text)
        text = sed_ok if sed_ok is not None else _remove_header_footer_lines(text)
    # 第二层：上下文逻辑
    if CLEAN_GARBAGE:
        text = _remove_garbage(text)
    if CLEAN_LINEBREAK and join_lines:
        text = _join_break_lines(text)
    if CLEAN_PUNCT:
        text = _normalize_punct(text, PUNCT_TARGET)
    if CLEAN_HEADER_FOOTER:
        text = _remove_header_footer_lines(text)
    text = _collapse_blank_lines(text, keep=MAX_BLANK_LINES)
    text = _ensure_para_gaps(text)
    return text.strip()


def text_to_markdown(text):
    """把清洗后的正文整理成结构清晰的 Markdown 正文（不含 front matter）。

    - 空行分段保留；Word 标题样式在 parser 中已转为 '#'/'##' 前缀；
    - 简单标题识别：正文最前面的短行（无句读、命中“判决书/合同…”等关键词、
      不是“原告：”式当事人行）自动提升为 # 一级标题。
    """
    if not text:
        return "（无法提取到可读文本——疑似扫描件，建议先做 OCR 再入库。）"
    out, title_done = [], False
    for ln in text.split("\n"):
        ln = ln.strip()
        if not ln:
            out.append("")
            continue
        if ln.startswith("#"):
            out.append(ln)
            continue
        if (DETECT_HEADINGS and not title_done and len(ln) <= 34
                and not ln.endswith(tuple(SENTENCE_END_CHARS))
                and "：" not in ln and not re.match(r"^[（(]?\s*[0-9]+", ln)
                and not ln.startswith(BREAK_PROTECT_STARTS)
                and any(k in ln for k in TITLE_KEYWORDS)):
            out.append(f"# {ln}")
            title_done = True
            continue
        out.append(ln)
    return "\n".join(out)


# =====================================================================
# 模块：masker 脱敏模块（含合同文本专项）
# =====================================================================

"""
local_doc_processor / masker.py —— 敏感信息脱敏模块
====================================================
在“清洗后、写入 md 前”对全文执行遮盖，只影响生成的 .md，绝不动原文件。

遮盖类型与规则（顺序即执行顺序，先长后短避免误伤）：
  公司/机构     后缀识别（有限公司/事务所/银行/分行/LTD…），尽量保留“原告/被告/甲方…”角色词
  自然人姓名    “角色词 + 姓名”上下文触发（原告：张三 / 被告李四 / 委托诉讼代理人…），
                默认保留姓氏为 “张**”，避免误伤地名与机构名
  身份证号      15/18 位（含生日段校验、尾号 X）→ [身份证]
  统一社会信用代码  18 位字母数字（含字母或 91 开头）→ [统一代码]
  银行卡号      13~19 位纯数字 + Luhn 校验 → [银行卡]
  手机号        1 开头 11 位 → [手机号]
  固定电话      区号 + 7/8 位 → [电话]
  SWIFT/BIC     8/11 位（知名行前缀或含数字或临近银行字样才判）→ [SWIFT]
  邮箱          -> [邮箱]
  详细地址      到“路/街/大道 + 门牌/室”一级 → [地址]（不匹配“XX人民法院”等机构名）

设计取舍：
  * 采取“宁可漏、不可错伤”的原则——脱敏最怕把判决书里的法院名、案号、程序性用语
    一起盖掉；对拿不准的（如中段叙事的公司名）宁可保持原文，靠白名单与人工复核兜底。
  * 白名单（MASK_WHITELIST，默认含本所名称）在脱敏前替换为哨兵、脱敏后原样还原。
"""
import re


_START = "\ue000"  # 哨兵标记段（私用区字符，正常文档不会出现）
_END = "\ue001"


# ---------------------------------------------------------------------------
# 通用工具
# ---------------------------------------------------------------------------
_HAN = "一-鿿"
_SFX = sorted(set(COMPANY_SUFFIXES), key=len, reverse=True)
_SFX_ALT = "(?:" + "|".join(re.escape(s) for s in _SFX) + ")"
_SFX_EN_ALT = "(?:" + "|".join(COMPANY_SUFFIX_EN) + ")"


def _is_cjk(ch):
    return bool(ch) and ("\u4e00" <= ch <= "\u9fff")


def _mask_person(name, mode=None):
    """自然人姓名遮盖：默认保留姓氏（张三 -> 张**）；full 模式整体替换为 [姓名]。"""
    mode = mode or NAME_MASK_MODE
    name = name.strip("·")
    if mode == "full":
        return TAG.get("name", "[姓名]") or "[姓名]"
    if len(name) <= 1:
        return "*"
    return name[0] + "**"


# ---------------------------------------------------------------------------
# 0. 白名单哨兵
# ---------------------------------------------------------------------------
def _protect_whitelist(text):
    tokens = []
    wl = list(MASK_WHITELIST or []) + list(CLIENT_NAMES or [])
    wl = [t for t in dict.fromkeys(t for t in wl if t and len(t) >= 2)]
    for i, tok in enumerate(wl):
        repl = f"{_START}W{i}{_END}"
        text = text.replace(tok, repl)
        tokens.append((repl, tok))
    return text, tokens


def _restore_whitelist(text, tokens):
    for repl, tok in tokens:
        text = text.replace(repl, tok)
    return text


# ---------------------------------------------------------------------------
# 1. 公司/机构（全局，行首/标点边界；含角色词时尽量保留角色）
# ---------------------------------------------------------------------------
_RE_COMPANY = re.compile(
    r"(?<![\u4e00-\u9fa5A-Za-z0-9])"
    r"(?:" +
    r"[\u4e00-\u9fa5A-Za-z0-9（）()·]{2,40}?" + _SFX_ALT +   # 中文/混合公司
    r"|" +
    r"\b[A-Z][A-Z0-9&.,\s]{0,30}?" + _SFX_EN_ALT +          # 英文公司
    r")",
    re.IGNORECASE,
)
_ROLE_SORTED = tuple(sorted(PARTY_ROLES + ("甲方", "乙方", "丙方"), key=len, reverse=True))


def _strip_leading_role(run):
    """若整段以“原告/被告/甲方…”开头，拆出角色词返回 (角色, 剩余)；否则 (None, run)。"""
    for role in _ROLE_SORTED:
        if run.startswith(role):
            rest = run[len(role):].lstrip("：: ")
            return role, rest
    return None, run


# 防止把“保险公司 / 银行 / 我司”等类型词及“甲方向… / 由…代…”等过拟合串
# 误当具体公司名遮盖（宁漏勿错伤）：名称部分必须足够“像具体商号”。
_COMPANY_OVERREACH = "向与及的之代由在被从为是去来按依就把给到协助负责"
_COMPANY_GENERIC = {"保险", "银行", "物流", "航运", "运输", "船务", "货代", "货运",
                    "车队", "代理", "报关", "清关", "装卸", "仓储", "码头", "港口",
                    "船", "我", "你", "贵", "本", "商", "银", "公司", "集团", "工厂"}


def _company_inner(run):
    """剥离尾部公司后缀，返回商号部分（宁波永航船务有限公司 -> 宁波永航船务）。"""
    for sfx in _SFX:
        if run.endswith(sfx) and len(run) > len(sfx):
            return run[:-len(sfx)]
    return run


def _company_specific(run):
    """run 是否为可安全遮盖的具体公司名。"""
    inner = _company_inner(run)
    if not (1 < len(inner) <= 40):
        return False
    if inner in _COMPANY_GENERIC:
        return False
    if any(ch in inner for ch in _COMPANY_OVERREACH):
        return False
    return True


def _company_cb(m):
    run = m.group(0)
    if not _company_specific(run):
        return run
    role, _ = _strip_leading_role(run)
    if role:
        return role + TAG["company"]
    return TAG["company"]


# ---------------------------------------------------------------------------
# 2. 角色词 + 公司（无标点紧邻：被告宁波XX公司）& 角色词 + 姓名
# ---------------------------------------------------------------------------
# 角色词匹配（支持“审 判 员”这类字符间带空格的文书排版）
def _spaced(tok):
    return r"\s*".join(tok)


_ROLE_ALT = "|".join(sorted((_spaced(r) for r in NAME_ROLES), key=len, reverse=True))

# 2a. 角色 + 公司（公司后缀在 34 字内）
_RE_ROLE_COMPANY = re.compile(
    r"(?P<role>" + _ROLE_ALT + r")[ \t\u3000]*(?P<pre>[:：]?)[ \t\u3000]*"
    r"(?P<body>[\u4e00-\u9fa5A-Za-z0-9（）()·]{1,34}?" + _SFX_ALT + r")"
)
# 2b. 角色 + 姓名（可到 18 字再回退切短；带词尾动作剔除与纯姓名校验）
_ACTION_WORDS = ("诉讼代理人", "辩护人", "法定代表人", "委托代理人", "诉称", "辩称", "上诉", "反诉",
                 "主张", "认为", "提出", "起诉", "答辩")
_STOP_BEFORE = "，。；、：\n）)（(与并向于的及" 
_RE_ROLE_PERSON = re.compile(
    r"(?P<role>" + _ROLE_ALT + r")[ \t\u3000]*(?P<pre>[:：]?)[ \t\u3000]*"
    r"(?P<body>[\u4e00-\u9fa5·]{2,18}?)(?=[" + _STOP_BEFORE + r"]|$)"
)
# 姓名后的“非姓名特征字”：动词（应/于/称…）或案由首字（海/货/运…），用于长句切名
_FOLLOW_CHARS = set("应于称辩诉主张认为提出向在已未签支偿付收系为将可以不无对由按依提请答到庭"
                    "海货运买卖租赁借贷保证保险侵权委托代理服务劳动劳务承揽建设股权证券票据船舶仓储")
# 姓名中不应出现的功能字（的/之/委托/与被告…等虚词或角色字）
_FUNC_FORBID = set("的之其未已按约应向在由经与和及并且到庭参加为系可不无对被原上委托代"
                   "理辩称主张认为提出起诉诉讼")
_SURNAMES = set("赵钱孙李周吴郑王冯陈褚卫蒋沈韩杨朱秦尤许何吕施张孔曹严华金魏陶姜戚谢邹喻柏水窦章云苏潘葛奚范彭郎鲁韦昌马苗凤花方俞任袁柳鲍史唐费廉岑薛雷贺倪汤滕殷罗毕郝邬安常乐于时傅皮卞齐康伍余元卜顾孟平黄和穆萧尹姚邵湛汪祁毛禹狄米贝明臧计伏成戴谈宋茅庞熊纪舒屈项祝董梁杜阮蓝闵席季麻强贾路娄危江童颜郭梅盛林刁钟徐邱骆高夏蔡田樊胡凌霍虞万支柯昝管卢莫经房裘缪干解应宗丁宣贲邓郁单杭洪包诸左石崔吉钮龚程嵇邢滑裴陆荣翁荀羊於惠甄曲家封芮羿储靳汲邴糜松井段富巫乌焦巴弓牧隗山谷车侯宓蓬全郗班仰秋仲伊宫宁仇栾暴甘斜厉戎祖武符刘景詹束龙叶幸司韶郜黎蓟薄印宿白怀蒲邰从鄂索咸籍赖卓蔺屠蒙池乔阴郁胥能苍双闻莘党翟谭贡劳逄姬申扶堵冉宰郦雍却璩桑桂濮牛寿通边扈燕冀郏浦尚农温别庄晏柴瞿阎充慕连茹习宦艾鱼容向古易慎戈廖庾终暨居衡步都耿满弘匡国文寇广禄阙东欧殳沃利蔚越夔隆师巩厍聂晁勾敖融冷訾辛阚那简饶空曾毋沙乜养鞠须丰巢关蒯相查后荆红游竺权逯盖益桓公")


_NAME_BLACKLIST = {"上诉", "诉称", "辩称", "主张", "认为", "提出", "起诉", "答辩",
                   "答辩称", "辩称其", "诉称其", "之间", "未按约", "其已"}
# 角色词后紧跟的“动词/行为短语”开头（承运/委托/主张…）——说明该处没有姓名，直接放弃遮盖
_START_BLOCK_BODY = ("承运", "运输", "委托", "要求", "主张", "诉称", "辩称", "上诉", "反诉", "认为",
                     "提出", "负责", "从事", "经营", "办理", "承担", "支付", "结算", "开具", "交付",
                     "赔偿", "参加", "到庭", "已向", "未按", "依法", "应于", "于本", "以其", "其已",
                     "进行", "准备", "签字", "索赔", "自理", "变更", "更改", "收货", "通知", "安排",
                     "接受", "通报", "住所", "履行", "负责", "承运", "结算")


def _resolve_name(body):
    """把“角色词后的长串”解析成可遮盖的姓名：

    1) 剔除句尾动作词后若为 2~6 字纯姓名 -> 用之；
    2) 否则在串首 2~6 字内找“姓名 + 动词/案由首字”边界（如 李明应于…、李明海上…）；
    3) 含功能字/角色字的候选一律拒绝（宁漏勿错伤）。
    """
    def _plausible(cand):
        if not (2 <= len(cand) <= 6 and re.fullmatch(r"[\u4e00-\u9fa5·]{2,6}", cand)):
            return False
        if cand in _NAME_BLACKLIST:
            return False
        if cand[0] not in _SURNAMES:
            return False
        if set(cand) & _FUNC_FORBID:
            return False
        return True

    cand = body.strip("·")
    for blk in _START_BLOCK_BODY:
        if cand.startswith(blk):
            return None
    for act in sorted(_ACTION_WORDS, key=len, reverse=True):
        if cand.endswith(act) and len(cand) > len(act):
            cand = cand[:-len(act)]
            break
    if _plausible(cand):
        return cand
    # 回退切短：在串首 2~6 字内找“姓名 + 动词/案由首字”边界（李明应于… / 李明海上…）
    upto = min(6, len(body) - 1)
    for k in range(2, upto + 1):
        head = body[:k]
        if body[k] in _FOLLOW_CHARS and _plausible(head):
            return head
    return None


# ---------------------------------------------------------------------------
# 3~10. 各类号码/代码/地址
# ---------------------------------------------------------------------------
# 3. 身份证号（15/18 位；生日段 + 尾号 X）——允许前接“身份证/号”等汉字说明词
_RE_IDCARD = re.compile(
    r"(?<![A-Za-z0-9])"
    r"(?:"
    r"\d{6}(?:18|19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx]"   # 18 位
    r"|"
    r"\d{6}\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}"                     # 15 位
    r")(?![\d])"
)


# 4. 统一社会信用代码（18 位；含字母或 91 开头）
_RE_CREDIT = re.compile(r"(?<![A-Za-z0-9])([0-9A-Z]{18})(?![A-Za-z0-9])")


def _credit_cb(m):
    tok = m.group(1)
    if re.search(r"[A-Z]", tok) or tok.startswith("91"):
        return TAG["credit"]
    return m.group(0)  # 纯数字交银行卡/身份证逻辑，此处不动


# 5. 银行卡号（13~19 位：Luhn 校验通过，或 16~19 位且卡 BIN 前缀常见）
_RE_BANK = re.compile(r"(?<![0-9A-Za-z])((?:\d[ -]?){12,18}\d)(?![0-9A-Za-z])")
_BIN_PREFIX = ("62", "60", "58", "55", "54", "53", "52", "51", "50",
               "45", "44", "43", "42", "41", "40", "37", "36", "35", "34", "30")


def _luhn_ok(digits):
    if not (13 <= len(digits) <= 19):
        return False
    total, parity = 0, len(digits) % 2
    for i, ch in enumerate(digits):
        n = ord(ch) - 48
        if i % 2 == parity:
            n *= 2
            if n > 9:
                n -= 9
        total += n
    return total % 10 == 0


def _bank_cb(m):
    raw = re.sub(r"[ -]", "", m.group(1))
    if _luhn_ok(raw):
        return TAG["bankcard"]
    if 16 <= len(raw) <= 19 and raw.startswith(_BIN_PREFIX):
        return TAG["bankcard"]
    return m.group(0)


# 6. 手机号
_RE_MOBILE = re.compile(r"(?<![\d])(?<!1)1[3-9]\d{9}(?![\d])")


# 7. 固定电话（可选括号区号 + 7/8 位）
_RE_LANDLINE = re.compile(r"(?<![\d])(?:\(?0\d{2,3}\)?|0\d{2,3})[- ]?\d{7,8}(?![\d])")

# 8. SWIFT/BIC（8/11 位）
_RE_SWIFT = re.compile(r"\b([A-Z]{4}[A-Z]{2}[A-Z0-9]{2}(?:[A-Z0-9]{3})?)\b")
_SWIFT_PREFIXES = ("ICBK", "BKCH", "ABOC", "COMM", "CMBC", "CITI", "HSBC", "DEUT", "UBSW",
                   "CHAS", "BOFA", "MHCB", "PCBCCNBJ", "SPDB", "MSBCCNBJ", "GDBK", "CIBK")


def _swift_cb(m, text, pos):
    tok = m.group(1)
    if len(tok) not in (8, 11):
        return tok
    if re.search(r"\d", tok):
        return TAG["swift"]
    if tok[:4] in _SWIFT_PREFIXES:
        return TAG["swift"]
    # 邻近出现银行字样才判
    ctx = text[max(0, pos - 6):pos] + text[pos + len(tok):pos + len(tok) + 6]
    if re.search(r"(BANK|SWIFT|BIC|银行|代码|账号|开户行)", ctx, re.IGNORECASE):
        return TAG["swift"]
    return tok


# 9. 邮箱（注意：\w 会匹配中文，边界必须用 ASCII 字符集，避免紧贴汉字的邮箱漏网）
_RE_EMAIL = re.compile(
    r"(?<![A-Za-z0-9_.+-])[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+(?![A-Za-z0-9_-])")


# 10. 详细地址（到路/街/大道 + 门牌/室一级；街道级为必需，避免误伤“XX人民法院”）
_ADDR_STREET = r"(?:[\u4e00-\u9fa5]{2,12}(?:路|街|大道|公路|巷|弄|胡同|小区))"
_ADDR_TAIL = r"[0-9０-９\-—～至之号室栋幢楼层单元]{1,16}"
_RE_ADDRESS = re.compile(
    r"(?<![\u4e00-\u9fa5A-Za-z0-9])"
    r"(?:[\u4e00-\u9fa5]{2,14}(?:省|市|自治区|自治州))?"
    r"(?:[\u4e00-\u9fa5]{2,14}(?:市|区|县|旗|镇|街道))?"
    + _ADDR_STREET +
    r"(?:" + _ADDR_TAIL + r")?"
)


# ---------------------------------------------------------------------------
# 对外主入口
# ---------------------------------------------------------------------------
def _seq_mask(text, patterns):
    """patterns: list[(regex, repl_or_callable)]；返回 (text, 各类别命中计数)。"""
    stats = {}
    for name, rx, repl in patterns:
        if not MASK_ON.get(name, True):
            continue
        def sub_cb(m, _rx=rx, _name=name, _repl=repl):
            out = _repl(m)
            if out != m.group(0):
                stats[_name] = stats.get(_name, 0) + 1
            return out
        text = rx.sub(sub_cb, text)
    return text, stats


def mask_text(text):
    """对清洗后的正文执行全套脱敏，返回 (遮盖后文本, 命中统计 dict)。"""
    if not MASK_ENABLED or not text:
        return text or "", {}
    text, tokens = _protect_whitelist(text)
    stats = {}

    def bump(key):
        stats[key] = stats.get(key, 0) + 1

    # 1. 公司（全局，行首/标点边界）
    if MASK_ON.get("company", True):
        def _cb_company(m):
            out = _company_cb(m)
            if out != m.group(0):
                bump("company")
            return out
        text = _RE_COMPANY.sub(_cb_company, text)

    # 2a. 角色 + 公司
    if MASK_ON.get("company", True):
        def _cb_role_company(m):
            body = m.group("body")
            # 剥掉可能提前出现的角色词（如 上诉人（原审被告））
            inner = re.sub(r"^(?:" + _ROLE_ALT + r")[ \t\u3000]*[:：]?[ \t\u3000]*", "", body) or body
            if not _company_specific(inner):
                return m.group(0)
            out = m.group("role") + m.group("pre") + TAG["company"]
            if out != m.group(0):
                bump("company")
            return out
        text = _RE_ROLE_COMPANY.sub(_cb_role_company, text)

    # 2b. 角色 + 姓名
    if MASK_ON.get("name", True):
        def _cb_role_person(m):
            body = m.group("body")
            name = _resolve_name(body)
            if name is None:
                return m.group(0)
            masked = _mask_person(name)
            remainder = body[len(name):] if len(name) < len(body) else ""
            out = m.group("role") + m.group("pre") + masked + remainder
            if out != m.group(0):
                bump("name")
            return out
        text = _RE_ROLE_PERSON.sub(_cb_role_person, text)

    # 3. 身份证号
    if MASK_ON.get("idcard", True):
        def _cb_id(m):
            bump("idcard")
            return TAG["idcard"]
        text = _RE_IDCARD.sub(_cb_id, text)

    # 4. 统一社会信用代码
    if MASK_ON.get("credit", True):
        def _cb_credit(m):
            if _credit_cb(m) == TAG["credit"]:
                bump("credit")
                return TAG["credit"]
            return m.group(0)
        text = _RE_CREDIT.sub(_cb_credit, text)

    # 5. 银行卡（Luhn）
    if MASK_ON.get("bankcard", True):
        def _cb_bank(m):
            out = _bank_cb(m)
            if out != m.group(0):
                bump("bankcard")
            return out
        text = _RE_BANK.sub(_cb_bank, text)

    # 6. 手机号
    if MASK_ON.get("mobile", True):
        def _cb_mobile(m):
            bump("mobile")
            return TAG["mobile"]
        text = _RE_MOBILE.sub(_cb_mobile, text)

    # 7. 固定电话
    if MASK_ON.get("landline", True):
        def _cb_land(m):
            bump("landline")
            return TAG["landline"]
        text = _RE_LANDLINE.sub(_cb_land, text)

    # 8. SWIFT
    if MASK_ON.get("swift", True):
        def _cb_swift(m, _rx=_RE_SWIFT):
            pos = m.start()
            out = _swift_cb(m, text, pos)
            if out != m.group(0):
                bump("swift")
            return out
        text = _RE_SWIFT.sub(_cb_swift, text)

    # 9. 邮箱
    if MASK_ON.get("email", True):
        def _cb_email(m):
            bump("email")
            return TAG["email"]
        text = _RE_EMAIL.sub(_cb_email, text)

    # 10. 详细地址
    if MASK_ON.get("address", True):
        def _cb_addr(m):
            bump("address")
            return TAG["address"]
        text = _RE_ADDRESS.sub(_cb_addr, text)

    text = _restore_whitelist(text, tokens)
    return text, stats

# =====================================================================
# 三层检测机制（架构参考开源项目 legal-anonymizer）
#   ① 正则规则层：上方 mask_text（全量正则 + 角色上下文）—— 始终启用
#   ② 中文 NER 层（CLUENER）：基于原文先识别 姓名/公司，再交规则层；
#      法院/检察院/政府/机构 一律保留不盖；依赖缺失自动降级（宁漏勿错伤）。
#   ③ 英文 LLM 层（可选，默认关闭）：OpenAI 兼容接口处理英文/拉丁法律文本。
# 入口：mask_with_layers(text) —— 白名单保护 → NER 层 → 正则层 → 还原白名单。
# =====================================================================
_CN_ORG_STOP = ("人民法院", "人民检察院", "中级法院", "高级法院", "海事法院", "法院",
                "检察院", "公安局", "公安厅", "司法局", "司法厅", "人民政府", "政府",
                "管理委员会", "委员会", "管理局", "办事处", "街道办事处", "镇党委",
                "党委", "监察委员会", "纪检组")
_CN_NAME_TAIL = "的了过是为与和或及在向对此本等所人员"
_CN_NAME_STOP = {"人民法院", "人民检察院", "中级人民法院", "高级人民法院", "海事法院",
                 "一审", "二审", "再审", "上诉", "抗诉", "诉讼", "法律"}
_CN_LLM_STATE = {"state": "待检测", "detail": ""}
_EN_LLM_STATE = {"state": "待检测", "detail": ""}


class _CnNerLayer(object):
    """CLUENER 中文命名实体识别遮盖层：懒加载 + 进程单例 + 优雅降级。"""
    _shared = None

    def __init__(self):
        self._pipe = None
        self._tried = False

    @classmethod
    def shared(cls):
        if cls._shared is None:
            cls._shared = cls()
        return cls._shared

    def _ensure(self):
        """加载 pipeline；缺失依赖/加载失败时记录原因并返回 False（不抛异常）。"""
        if self._pipe is not None:
            return True
        if self._tried:
            return False
        self._tried = True
        try:
            import torch  # noqa: F401
            from transformers import AutoModelForTokenClassification, AutoTokenizer, pipeline
        except Exception as e:
            name = getattr(e, "name", "")
            _CN_LLM_STATE.update(
                state="未启用(缺依赖: %s)" % (name or e.__class__.__name__),
                detail="请安装：pip install torch transformers")
            return False
        try:
            import torch
            if torch.cuda.is_available():
                dev = "cuda"
            elif getattr(torch.backends, "mps", None) and torch.backends.mps.is_available():
                dev = "mps"
            else:
                dev = "cpu"
            tok = AutoTokenizer.from_pretrained(CN_NER_MODEL)
            mdl = AutoModelForTokenClassification.from_pretrained(CN_NER_MODEL)
            self._pipe = pipeline(task="token-classification", model=mdl, tokenizer=tok,
                                  aggregation_strategy="simple", device=dev)
            _CN_LLM_STATE.update(state="已启用(%s, %s)" % (dev, CN_NER_MODEL), detail="")
            return True
        except Exception as e:
            _CN_LLM_STATE.update(state="未启用(模型加载失败)",
                                 detail="%s（%s）" % (CN_NER_MODEL, e))
            return False

    @staticmethod
    def _ok(ent, label):
        """实体是否参与遮盖：只放行 姓名/含商号后缀的公司；法院/机构/地址等一律保留。"""
        if not ent or not any("\u4e00" <= c <= "\u9fff" for c in ent):
            return False
        if label == "name":
            if not (2 <= len(ent) <= 6):
                return False
            if ent[-1] in _CN_NAME_TAIL or ent in _CN_NAME_STOP:
                return False
            if any(w in ent for w in _CN_ORG_STOP):
                return False
            return True
        if label == "company":
            if len(ent) < 3:
                return False
            if any(w in ent for w in _CN_ORG_STOP):
                return False
            # 无商号后缀的片段（简写/误报）不盖：宁漏勿错伤
            if not any(k in ent for k in ("公司", "集团", "厂", "事务所", "银行")):
                return False
            return True
        return False  # address / government / institution / position / book / movie ... 不盖

    def detect(self, text):
        """返回 [(实体, label, start), ...]，label ∈ {name, company}，长实体优先。"""
        if not text or not self._ensure():
            return []
        hits = []
        offset = 0
        for chunk in _cn_layer_chunks(text, CN_NER_MAX_CHARS):
            try:
                spans = self._pipe(chunk)
            except Exception:
                offset += len(chunk)
                continue
            for sp in spans:
                label = sp.get("entity_group") or sp.get("entity") or ""
                for pre in ("B-", "I-", "E-", "S-"):
                    if label.startswith(pre):
                        label = label[len(pre):]
                        break
                try:
                    score = float(sp.get("score", 1.0))
                except Exception:
                    score = 0.0
                if score < CN_NER_MIN_SCORE:
                    continue
                st = int(sp.get("start", 0)) + offset
                en = int(sp.get("end", 0)) + offset
                ent = text[st:en].strip()
                if len(ent) < 2 or not self._ok(ent, label):
                    continue
                hits.append((ent, label, st))
            offset += len(chunk)
        seen = set()
        out = []
        for h in sorted(hits, key=lambda x: -len(x[0])):
            if h[0] in seen:
                continue
            seen.add(h[0])
            out.append(h)
        return out

    def mask(self, text):
        """对文本执行 NER 层遮盖，返回 (新文本, {name:n, company:n})。"""
        stats = {"name": 0, "company": 0}
        if not text:
            return text or "", stats
        if not self._ensure():
            return text, stats
        hits = self.detect(text)
        for ent, label, _ in hits:
            cnt = text.count(ent)
            if cnt <= 0:
                continue
            masked = _mask_person(ent) if label == "name" else TAG.get("company", "[公司]")
            if masked == ent:
                continue
            if cnt >= 2:
                text = text.replace(ent, masked)
            else:
                pos = text.find(ent)
                if pos >= 0:
                    text = text[:pos] + masked + text[pos + len(ent):]
            stats["name" if label == "name" else "company"] += 1
        return text, stats


def _cn_layer_chunks(text, size):
    """按句子边界切块，避免跨句切坏实体。"""
    if len(text) <= size:
        return [text]
    out = []
    i = 0
    while i < len(text):
        end = min(i + size, len(text))
        if end < len(text):
            for sep in ("\n\n", "\n", "。", "；", "！", "？"):
                cut = text.rfind(sep, i, end)
                if cut > i + size // 2:
                    end = cut + len(sep)
                    break
        out.append(text[i:end])
        i = end
    return out


def _cn_ner_mask(text):
    """中文 NER 层入口：返回 (新文本, 命中统计)。"""
    if not CN_NER_ENABLED:
        _CN_LLM_STATE.update(state="已关闭(CN_NER_ENABLED=False)", detail="")
        return text or "", {}
    layer = _CnNerLayer.shared()
    if text and not layer._pipe:
        layer._ensure()
    if not layer._pipe:
        return text or "", {}
    return layer.mask(text)


# ---------------------------------------------------------------------------
# ③ 英文 LLM 层（OpenAI 兼容，零第三方依赖：标准库 urllib 调用）
# ---------------------------------------------------------------------------
_EN_TAG = {
    "person": None, "name": None,
    "company": "[公司]", "organization": "[公司]", "law_firm": "[公司]",
    "email": "[邮箱]", "phone": "[手机号]", "telephone": "[电话]", "fax": "[电话]",
    "address": "[地址]", "url": "[网址]", "website": "[网址]",
    "id_card": "[身份证]", "idcard": "[身份证]", "passport": "[护照]",
    "credit_code": "[统一代码]", "bank_account": "[银行卡]", "bankcard": "[银行卡]",
    "secret": "[密钥]", "api_key": "[密钥]", "token": "[密钥]",
    "username": "[账号]", "account": "[账号]", "date": "[日期]", "amount": "[金额]",
}
_EN_LLM_SYSTEM = (
    "You are a PII/redaction assistant for English legal documents. "
    "Return ONLY a JSON object with no markdown fences: "
    '{"entities": [{"original": <exact substring in the text>, '
    '"type": <one of person|company|email|phone|address|url|id_card|bank_account|'
    "credit_code|secret|username|amount|date>}]}. "
    "Include every sensitive entity you find; keep 'original' byte-exact to the input."
)

def _en_llm_call(prompt):
    import json as _json
    import urllib.request as _req
    payload = {
        "model": LLM_MODEL,
        "messages": [
            {"role": "system", "content": _EN_LLM_SYSTEM},
            {"role": "user", "content": prompt},
        ],
        "temperature": 0,
    }
    req = _req.Request(
        LLM_BASE_URL.rstrip("/") + "/chat/completions",
        data=_json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json",
                 "Authorization": "Bearer " + LLM_API_KEY},
        method="POST")
    with _req.urlopen(req, timeout=LLM_TIMEOUT) as r:
        data = _json.loads(r.read().decode("utf-8"))
    content = data["choices"][0]["message"]["content"]
    start = content.find("{")
    end = content.rfind("}")
    if start < 0 or end <= start:
        return []
    parsed = _json.loads(content[start:end + 1])
    return parsed.get("entities") or []


def _en_llm_cover(etype, ent):
    tag = _EN_TAG.get(etype)
    if tag is None:                      # person/name
        if any("\u4e00" <= c <= "\u9fff" for c in ent):
            return _mask_person(ent)
        if len(ent) <= 2:
            return "[PERSON]" if len(ent) > 1 else ent
        return ent[0] + "*" * (len(ent) - 1)
    return tag


def _en_llm_mask(text):
    """英文 LLM 层入口：处理含拉丁字母的文本块，返回 (新文本, 命中统计)。"""
    stats = {}
    if not LLM_ENABLED:
        _EN_LLM_STATE.update(state="已关闭(LLM_ENABLED=False)",
                             detail="英文文本启用方法见 readme / 使用说明")
        return text or "", stats
    if not LLM_API_KEY:
        _EN_LLM_STATE.update(state="已启用但未配置 API Key",
                             detail="请设置环境变量 LDP_LLM_API_KEY（及 LDP_LLM_BASE_URL/LDP_LLM_MODEL）")
        return text or "", stats
    if not text or not any(ch.isascii() and ch.isalpha() for ch in text):
        _EN_LLM_STATE.update(state="已启用(%s)：本次无英文文本，跳过" % LLM_MODEL, detail="")
        return text or "", stats
    try:
        items = _en_llm_call(text[:12000])
    except Exception as e:
        _EN_LLM_STATE.update(state="已启用(%s)：调用失败" % LLM_MODEL, detail=str(e)[:300])
        return text or "", stats
    hit = 0
    for it in items or []:
        try:
            ent = str(it.get("original", "") or "").strip()
            etype = str(it.get("type", "") or "").strip()
        except Exception:
            continue
        if len(ent) < 2 or not etype:
            continue
        # 英文层只处理含拉丁字符的命中；纯中文交给 NER/正则层
        if not any(ch.isascii() and ch.isalnum() for ch in ent):
            continue
        if any(w in ent for w in _CN_ORG_STOP) and etype in ("company", "organization"):
            continue
        cover = _en_llm_cover(etype, ent)
        if cover == ent:
            continue
        cnt = text.count(ent)
        if cnt >= 2:
            text = text.replace(ent, cover)
        elif cnt == 1:
            pos = text.find(ent)
            text = text[:pos] + cover + text[pos + len(ent):]
        else:
            continue
        key = "llm_" + etype
        stats[key] = stats.get(key, 0) + 1
        hit += 1
    _EN_LLM_STATE.update(state="已启用(%s)：本次命中 %d 处" % (LLM_MODEL, hit), detail="")
    return text, stats


# ---------------------------------------------------------------------------
# 三层检测统一入口
# ---------------------------------------------------------------------------
def mask_with_layers(text):
    """三层检测遮盖入口（正文用）：
    白名单保护 → ②中文NER层 → ①正则规则层 → 合同专项/还原在调用方完成。
    返回 (遮盖后文本, 统计 dict)；统计的 name/company 已含两层命中。
    """
    if not MASK_ENABLED or not text:
        if MASK_ENABLED:
            if CN_NER_ENABLED:
                _CnNerLayer.shared()._ensure()
        return text or "", {}
    stats = {}
    prot, tokens = _protect_whitelist(text)
    ner_text, ner_stats = _cn_ner_mask(prot)
    for k, v in ner_stats.items():
        stats[k] = stats.get(k, 0) + v
    rule_text, rule_stats = mask_text(ner_text)
    for k, v in rule_stats.items():
        stats[k] = stats.get(k, 0) + v
    text = _restore_whitelist(rule_text, tokens)
    return text, stats


def layer_status_text():
    """三层检测当前启用状态（写运行报告 / 控制台）。"""
    cn = _CN_LLM_STATE.get("state", "")
    if CN_NER_ENABLED and cn in ("待检测", ""):
        _CnNerLayer.shared()._ensure()
        cn = _CN_LLM_STATE.get("state", "未知")
    if not CN_NER_ENABLED:
        cn = "已关闭(CN_NER_ENABLED=False)"
    ll = _EN_LLM_STATE.get("state", "")
    if ll in ("待检测", ""):
        _en_llm_mask("")  # 触发一次状态预检（不加载任何模型）
        ll = _EN_LLM_STATE.get("state", "未知")
    return "三层检测：① 正则规则层 ✓ | ② 中文NER层(CLUENER): %s | ③ 英文LLM层(可选): %s" % (cn, ll)


# =====================================================================
# 合同文本专项脱敏：船名 / 具体日期 / 具体金额
# 说明：仅在“类型”属于 EXTRA_MASK_TYPES 时由主流程调用；
#       船名保留引号与“轮”，日期/金额整体遮盖，金额保留币种词。
# =====================================================================
_SHIP_NONSTART = set("车一两三每这那上下货数多几本前后转返周代")
_SHIP_BADWORDS = {"车轮", "货轮", "三轮", "一轮", "海轮", "木轮", "砂轮", "沙轮",
                  "齿轮", "叶轮", "滑轮", "飞轮", "转轮", "火轮", "汽轮", "涡轮",
                  "货轮船", "集装箱轮"}
_RE_SHIP_QUOTED = re.compile(r'[“"]([一-鿿A-Za-z0-9·]{2,16})[”"]轮')
_RE_SHIP_BARE = re.compile(
    r'(?<![一-鿿A-Za-z0-9])([一-鿿A-Za-z0-9·]{2,14})轮'
    r'(?=[，。；、：\s\n]|号|的|上|靠|航行|承运|装载|停靠|抵|离|进|出|经|由|在|于)')
_RE_DATE_CN = re.compile(r"[〇零一二三四五六七八九两]{4}年[〇零一二三四五六七八九十两]{1,3}月[〇零一二三四五六七八九十两]{1,3}日")
_RE_DATE_CNY = re.compile(r"\d{4}年\d{1,2}月\d{1,2}日")
_RE_DATE_SEP = re.compile(r"(?<![0-9A-Za-z-])(?:19|20)\d{2}[-/.年]\d{1,2}[-/.月]\d{1,2}日?(?![0-9A-Za-z-])")
_RE_AMT_CUR = re.compile(
    r"(人民币|美元|港元|港币|欧元|英镑|日元|新币|新加坡元|RMB|CNY|USD|HKD|EUR|GBP|JPY|SGD|US\$|￥|¥)"
    r"\s*([\d,，. \t]*\d)(?:\s*(?:万|亿)?\s*(?:元|圆))?")
_RE_AMT_BARE = re.compile(
    r"(?<![0-9A-Za-z,，.])(\d[\d,，]*)(?:\.\d{1,4})?\s*(?:万|亿)?\s*元")


def _ship_name_ok(name):
    return (len(name) >= 2 and name[0] not in _SHIP_NONSTART
            and name not in _SHIP_BADWORDS
            and not name.endswith("船"))


def mask_contract_extra(text):
    """合同文本专项遮盖：船名、具体日期、具体金额。

    返回 (遮盖后文本, {船名/日期/金额 命中数})；各开关由 MASK_ON 控制。
    """
    if not text:
        return text or "", {}
    stats = {}

    def _bump(key):
        stats[key] = stats.get(key, 0) + 1

    # 1) 船名
    if MASK_ON.get("ship", True):
        def _cb_ship_q(m):
            name = m.group(1)
            if not _ship_name_ok(name):
                return m.group(0)
            _bump("ship")
            return m.group(0).replace(name, TAG["ship"], 1)

        text = _RE_SHIP_QUOTED.sub(_cb_ship_q, text)

        def _cb_ship_bare(m):
            name = m.group(1)
            if not _ship_name_ok(name):
                return m.group(0)
            _bump("ship")
            return TAG["ship"] + "轮"

        text = _RE_SHIP_BARE.sub(_cb_ship_bare, text)

    # 2) 具体年月日
    if MASK_ON.get("date", True):
        for rx in (_RE_DATE_CN, _RE_DATE_CNY, _RE_DATE_SEP):
            def _cb_date(m, _rx=rx):
                _bump("date")
                return TAG["date"]

            text = rx.sub(_cb_date, text)

    # 3) 具体金额
    if MASK_ON.get("amount", True):
        def _cb_amt_cur(m):
            cur, num = m.group(1), m.group(2)
            num = re.sub(r"[ \t,，]", "", num)
            if not re.fullmatch(r"\d+(?:\.\d+)?", num):
                return m.group(0)
            _bump("amount")
            return cur + TAG["amount"]

        text = _RE_AMT_CUR.sub(_cb_amt_cur, text)

        def _cb_amt_bare(m):
            _bump("amount")
            return TAG["amount"]

        text = _RE_AMT_BARE.sub(_cb_amt_bare, text)

    return text, stats



    """对短字段（如 metadata 中的当事人名称）做同规则脱敏，返回脱敏后文本。"""
    if not text:
        return ""
    masked, _ = mask_text(text)
    return masked


def mask_fragment(text):
    """对短字段（如文件名主干）做同规则脱敏，返回脱敏后文本。"""
    if not text:
        return ""
    masked, _ = mask_text(text)
    return masked


def mask_party(value, role="当事人"):
    """对“无角色词”的当事人名称/摘要等元数据字段做脱敏（临时补一个角色上下文）。"""
    value = (value or "").strip()
    if not value:
        return ""
    masked, _ = mask_text(f"{role}：{value}")
    prefix = f"{role}："
    return masked[len(prefix):] if masked.startswith(prefix) else masked


# 模块加载时的自检（防止正则书写笔误）

# =====================================================================
# 模块：meta 元数据模块
# =====================================================================

"""
local_doc_processor / meta.py —— 元数据：类型识别 / 字段抽取 / front matter / metadata.json
=============================================================================================
职责：
  * 从“清洗后原文”识别文书种类（判决书/合同/…）与大类型（法律文书/合同/其他）；
  * 按类型抽取字段（裁判文书：法院/审级/案号/原告/被告/上诉人/被上诉人/判决日期/裁判结果摘要；
    合同：主题/关键字/代表哪方）；
  * 生成 md 的 YAML front matter，并在输出根目录写/同步 metadata.json —— 二者字段完全一致，
    互为备份：md 是编辑入口（可直接手改），每次运行都从各 md 的 front matter 重建 metadata.json。
"""
import datetime
import json
import os
import re



# ---------------------------------------------------------------------------
# 一、日期工具（含中文数字）
# ---------------------------------------------------------------------------
_CN_DIG = {"〇": 0, "零": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4,
           "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
_CN_DATE = re.compile(
    r"([〇零一二三四五六七八九两]{4}|[一二三四五六七八九]{1,2})年"
    r"([〇零一二三四五六七八九十两]{1,3})月"
    r"([〇零一二三四五六七八九十两]{1,3})日"
)
_NUM_DATE = re.compile(r"(\d{4})年(\d{1,2})月(\d{1,2})日")


def _cn_int(s):
    """中文数字（<1000）转 int：二十=20、二十三=23、十二=12。"""
    if not s:
        return None
    if all(ch in _CN_DIG for ch in s):  # 纯位数字：二〇二一 / 一二三
        return int("".join(str(_CN_DIG[ch]) for ch in s))
    total, cur = 0, 0
    for ch in s:
        if ch in _CN_DIG:
            cur = _CN_DIG[ch]
        elif ch == "十":
            total += (cur if cur else 1) * 10
            cur = 0
        elif ch == "百":
            total += (cur if cur else 1) * 100
            cur = 0
        else:
            return None
    return total + cur


def _cn_year(s):
    if all(ch in _CN_DIG for ch in s):
        return int("".join(str(_CN_DIG[ch]) for ch in s))
    return None


def _iso(y, m, d):
    try:
        dt = datetime.date(y, m, d)
        if not (1949 <= y <= 2100):
            return None
        return dt.isoformat()
    except ValueError:
        return None


def find_dates(text):
    """返回 [(iso 日期, 位置)]，中文/阿拉伯数字日期都识别。"""
    out = []
    for m in _NUM_DATE.finditer(text):
        iso = _iso(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if iso:
            out.append((iso, m.start()))
    for m in _CN_DATE.finditer(text):
        y, mo, d = _cn_year(m.group(1)), _cn_int(m.group(2)), _cn_int(m.group(3))
        if y and mo and d:
            iso = _iso(y, mo, d)
            if iso:
                out.append((iso, m.start()))
    return out


def pick_judgment_date(text):
    """取全文靠后位置的日期作为裁判文书落款日期。"""
    found = find_dates(text)
    if not found:
        return ""
    found.sort(key=lambda x: x[1])
    # 优先取位置 >= 55% 的最后日期（判决尾部落款）
    tail = [x for x in found if x[1] >= 0.55 * len(text)]
    return (tail or found)[-1][0]


# ---------------------------------------------------------------------------
# 二、类型识别
# ---------------------------------------------------------------------------
def detect_kind(filename, text):
    """在 DOC_KIND_RULES 中按优先级查找命中的文书种类。"""
    blob = (filename or "") + "\n" + (text[:800] or "")
    for kind, kws in DOC_KIND_RULES:
        for kw in kws:
            if kw in blob:
                return kind
    return DEFAULT_KIND


def category_of(kind):
    return KIND_CATEGORY.get(kind, "其他")


# ---------------------------------------------------------------------------
# 三、裁判文书字段抽取（基于清洗后、脱敏前的原文）
# ---------------------------------------------------------------------------
_COURT_LINE = re.compile(r"(?m)^[\u4e00-\u9fa5]{2,14}(?:高级人民法院|中级人民法院|海事法院|人民法院|法庭)$")
_CASE_NO = re.compile(r"[（(〔]\s*\d{4}\s*[）)〕][一-鿿A-Za-z0-9·]{1,24}?号")
_ROLE_CAPTURE = {
    "原告": r"原告",
    "被告": r"被告",
    "上诉人": r"上诉人",
    "被上诉人": r"被上诉人",
}


def _capture_party(text, role_re):
    """抓“原告：XXX”式当事人（取第一个直接当事人行，最多连取两个同角色）。"""
    results = []
    for m in re.finditer(role_re, text):
        # 只处理“角色词 + 可选冒号/空格”紧跟名称的行/段起始
        head = m.end()
        seg = text[head:head + 60]
        seg = re.sub(r"^[：:\s（(]*(?:原审原告|原审被告)?", "", seg)
        val, i, depth, started = [], 0, 0, False
        for ch in seg:
            if ch in "（(":
                depth += 1
            elif ch in "）)":
                depth = max(0, depth - 1)
            elif depth == 0 and ch in "，。；、：\n与诉向":
                break
            val.append(ch)
            started = True
        v = "".join(val).strip(" ：:·（")
        if v and len(v) <= 60 and not re.search(r"人民法院$", v):
            results.append(v)
        if len(results) >= 2:
            break
    return "、".join(dict.fromkeys(results))


def extract_legal_meta(text):
    """抽取裁判文书类字段，返回 dict（键为 front matter 中文键）。"""
    meta = {"法院": "", "审级": "", "案号": "", "原告": "", "被告": "",
            "上诉人": "", "被上诉人": "", "判决日期": "", "裁判结果摘要": ""}

    m = _COURT_LINE.search(text)
    if not m:
        m2 = re.search(COURT_RE, text[:2000])
        meta["法院"] = m2.group(0) if m2 else ""
    else:
        meta["法院"] = m.group(0).strip()

    cm = _CASE_NO.search(text)
    meta["案号"] = cm.group(0).strip() if cm else ""

    meta["原告"] = _capture_party(text, r"(?m)(?:^|。)\s*原告")
    meta["被告"] = _capture_party(text, r"(?m)(?:^|。)\s*被告")
    meta["上诉人"] = _capture_party(text, r"(?m)(?:^|。)\s*上诉人")
    meta["被上诉人"] = _capture_party(text, r"(?m)(?:^|。)\s*被上诉人")

    # 审级：优先以案号（民初/民终/民再…）判定；正文标记兜底；普通判决默认一审。
    _an = meta["案号"]
    if re.search(r"[民刑行](?:再)?初", _an):
        meta["审级"] = "再审" if "再初" in _an else "一审"
    elif re.search(r"[民刑行]终|民终字|刑终字", _an):
        meta["审级"] = "二审"
    elif re.search(r"[民刑行]再", _an):
        meta["审级"] = "再审"
    elif "再审" in text or "再审申请人" in text:
        meta["审级"] = "再审"
    elif meta["上诉人"] or "提起上诉" in text or "原审判决" in text or "本院经二审" in text:
        meta["审级"] = "二审"
    else:
        meta["审级"] = "一审"

    meta["判决日期"] = pick_judgment_date(text)
    meta["裁判结果摘要"] = extract_summary(text)
    return meta


_SUMMARY_START = re.compile("|".join(re.escape(k) for k in SUMMARY_FROM_KEYWORDS))
_SUMMARY_STOP = re.compile("|".join(re.escape(k) for k in SUMMARY_STOP_KEYWORDS))


def extract_summary(text):
    """摘取“判决如下：”之后到“如不服本判决/审判长”之前的裁判主文。"""
    m = _SUMMARY_START.search(text)
    if not m:
        return ""
    seg = text[m.end():]
    stop = _SUMMARY_STOP.search(seg)
    if stop:
        seg = seg[:stop.start()]
    seg = re.sub(r"\s+", " ", seg).strip(" ：:，。;\n")
    if not seg:
        return ""
    if len(seg) > SUMMARY_MAX_LEN:
        cut = seg[:SUMMARY_MAX_LEN]
        seg = cut[:max(cut.rfind("；"), cut.rfind("。"), cut.rfind("；"), 0) + 1] or cut
    return seg


# ---------------------------------------------------------------------------
# 四、合同“代表哪方”判断
# ---------------------------------------------------------------------------
def detect_represented_party(text):
    """在 CLIENT_NAMES 中查找我方当事人出现在甲方还是乙方一侧。"""
    clients = [c for c in (CLIENT_NAMES or []) if c]
    if not clients:
        return ""
    for name in clients:
        idx = text.find(name)
        if idx < 0:
            continue
        near = text[max(0, idx - 300):idx + 300]
        for side in ("甲方", "乙方", "丙方"):
            j = near.find(side)
            if j >= 0 and abs(j - 300) < 120:
                return side
    return ""


# ---------------------------------------------------------------------------
# 五、主题 / 关键字
# ---------------------------------------------------------------------------
_DISPUTE_ONE = re.compile(r"([\u4e00-\u9fa5（）()]{2,20}?(?:纠纷|争议))一案")
# 案由词表（海事海商 / 常见民商事）：用于从“与被告李明海上货物运输合同纠纷一案”中切出干净案由
_CASE_LEXICON = ("海上货物运输", "货运代理", "无单放货", "多式联运", "共同海损", "船舶碰撞", "海难救助",
                 "海上保险", "船舶租用", "船舶买卖", "光船租赁", "港口作业", "船舶建造", "船员劳务",
                 "海上人身损害", "船舶污染", "海事赔偿责任限制", "货物运输", "运输合同", "买卖合同",
                 "租赁合同", "借款合同", "保证合同", "保险合同", "委托合同", "居间合同", "承揽合同",
                 "建设工程施工", "劳务合同", "服务合同", "劳动合同", "股权转让", "公司决议", "票据",
                 "侵权责任", "产品责任", "机动车交通事故", "医疗损害", "房屋买卖", "民间借贷",
                 "仓储合同", "保管合同", "运输", "买卖", "租赁", "借贷", "保证", "保险", "侵权",
                 "委托", "服务", "劳动", "承揽", "股权", "海事", "船舶", "运费", "货款", "仓储", "代理")


def _clean_case_subject(seg):
    """从含当事人名/连接词的案由串中切出干净案由；切不出含角色词则放弃。"""
    seg = seg.strip("。；，与、及和")
    if re.search(r"(?:原告|被告|上诉人|被上诉人|第三人)", seg):
        # 用案由词表从最左锚点切起，保留完整案由（去掉前方当事人/连接词）
        pos = None
        for w in _CASE_LEXICON:
            i = seg.find(w)
            if i >= 0 and (pos is None or i < pos):
                pos = i
        if pos is not None:
            seg = seg[pos:]
        else:
            return ""
    seg = seg.strip("。；，与、及和：: ")
    return seg[:24] if seg else ""


def extract_subject(kind, filename, text):
    """主题优先级：案由（…纠纷一案）> 标题短行 > 文件名主干。text 应传“脱敏后”文本。"""
    m = _DISPUTE_ONE.search(text or "")
    if m:
        s = _clean_case_subject(m.group(1))
        if s:
            return s
    for ln in (text or "").split("\n"):
        ln = ln.strip().strip("#").strip()
        if 4 <= len(ln) <= 36 and "：" not in ln and not ln.startswith("第"):
            if any(k in ln for k in TITLE_KEYWORDS):
                return ln.strip("《》 “”\"'")
    stem = re.sub(r"\.(pdf|docx?)$", "", os.path.basename(filename), flags=re.I)
    stem = re.sub(r"^[（(]?\d+[）)]?\s*", "", stem)
    if stem:
        return stem[:30]
    return kind


def guess_keywords(subject, kind, text):
    """简单自动关键词：主题按案由分隔词拆解 + 去重；可人工在 md 头部补充。"""
    kws = []
    if subject:
        for part in re.split(r"(纠纷|争议|合同|协议|之诉|担保|借款|买卖|租赁)", subject):
            part = part.strip(" []（）()《》与和及诉、，,。")
            if (2 <= len(part) <= 10 and part not in ("纠纷", "争议", "合同", "协议", kind)
                    and not re.fullmatch(r"[与和及、，,。;；]+", part)):
                kws.append(part)
    kws = list(dict.fromkeys(kws))
    return kws[:6]


# ---------------------------------------------------------------------------
# 六、front matter 生成 / 解析
# ---------------------------------------------------------------------------
_COMMON_KEYS = ["类型", "文书种类", "主题", "关键字", "日期", "名称", "原文件", "文件",
                "解析方式", "清洗", "脱敏", "脱敏统计", "首次入库", "最后更新"]
_LEGAL_KEYS = ["法院", "审级", "案号", "原告", "被告", "上诉人", "被上诉人", "判决日期", "裁判结果摘要"]
_CONTRACT_KEYS = ["代表哪方"]


def ordered_meta(meta):
    keys = []
    category = meta.get("类型", "")
    keys.append("类型")
    keys.append("文书种类")
    keys.append("主题")
    keys.append("关键字")
    if category == "合同":
        keys += [k for k in _CONTRACT_KEYS if k in meta]
    elif category == "法律文书":
        keys += [k for k in _LEGAL_KEYS if k in meta]
    keys += ["日期", "名称", "原文件", "文件", "解析方式", "清洗", "脱敏", "脱敏统计",
             "首次入库", "最后更新"]
    out = {}
    for k in dict.fromkeys(keys):
        if k in meta:
            out[k] = meta[k]
    for k, v in meta.items():  # 未知键兜底追加
        if k not in out:
            out[k] = v
    return out


def _yaml_scalar(v):
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, (int, float)):
        return str(v)
    if isinstance(v, list):
        return "[" + ", ".join(_yaml_scalar(x) for x in v) + "]"
    if isinstance(v, dict):
        return "{" + ", ".join(f"{k}: {_yaml_scalar(x)}" for k, x in v.items()) + "}"
    s = "" if v is None else str(v)
    s = re.sub(r"[\r\n]+", " ", s)
    if s == "" or re.search(r"^[\s\-:?#\[\]{}&*,!|>'\"%@`]", s) or ": " in s or " #" in s:
        return json.dumps(s, ensure_ascii=False)
    return s


def render_frontmatter(meta):
    """把元数据渲染为 YAML front matter 文本（不含首尾 --- 行）。"""
    ordered = ordered_meta(meta)
    lines = []
    for k, v in ordered.items():
        lines.append(f"{k}: {_yaml_scalar(v)}")
    return "\n".join(lines)


def md_with_frontmatter(meta, body):
    fm = render_frontmatter(meta)
    return f"---\n{fm}\n---\n\n{body}\n"


_FM_RE = re.compile(r"\A---\s*\n(.*?)\n---\s*\n", re.S)


def _jsonable(obj):
    """把 YAML 解析出的 date/datetime 等对象递归转成可 JSON 序列化的基本类型。"""
    if isinstance(obj, (datetime.date, datetime.datetime)):
        return obj.isoformat()
    if isinstance(obj, dict):
        return {k: _jsonable(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [_jsonable(v) for v in obj]
    return obj


def read_frontmatter(md_path):
    """读取 md 文件的 front matter，返回 (meta_dict, 剩余正文)；无 front matter 返回 ({}, 全文)。"""
    try:
        with open(md_path, encoding="utf-8") as f:
            content = f.read()
    except Exception:
        return {}, ""
    m = _FM_RE.match(content)
    if not m:
        return {}, content
    try:
        import yaml
        meta = yaml.safe_load(m.group(1)) or {}
    except Exception:
        meta = {}
    if not isinstance(meta, dict):
        meta = {}
    return _jsonable(meta), content[m.end():]


# ---------------------------------------------------------------------------
# 七、metadata.json 读写 / 同步（md front matter 为编辑源，json 每次全量重建）
# ---------------------------------------------------------------------------
def _json_path(out_root):
    return os.path.join(out_root, "metadata.json")


def load_records(out_root):
    p = _json_path(out_root)
    if os.path.exists(p):
        try:
            with open(p, encoding="utf-8") as f:
                data = json.load(f)
            return data.get("records", {}) or {}
        except Exception:
            return {}
    return {}


def save_records(out_root, records):
    payload = {
        "schema": METADATA_SCHEMA,
        "version": METADATA_VERSION,
        "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "count": len(records),
        "records": records,
    }
    with open(_json_path(out_root), "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def sync_metadata(out_root):
    """从输出目录所有 .md 的 front matter 重建根目录 metadata.json。

    返回 (md 数, 跳过数, 记录数)。
    """
    records, md_count, skip = {}, 0, 0
    old = load_records(out_root)
    for dirpath, dirnames, filenames in os.walk(out_root):
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIR_NAMES]
        for fn in sorted(filenames):
            if not fn.lower().endswith(".md"):
                continue
            p = os.path.join(dirpath, fn)
            rel = os.path.relpath(p, out_root).replace(os.sep, "/")
            meta, _ = read_frontmatter(p)
            md_count += 1
            if not meta:
                skip += 1
                continue
            # 保留历史首次入库时间；以 md 文件 mtime 作为最后更新
            old_rec = old.get(rel, {})
            if not meta.get("首次入库") and old_rec.get("首次入库"):
                meta["首次入库"] = old_rec["首次入库"]
            mt = datetime.datetime.fromtimestamp(os.path.getmtime(p)).strftime("%Y-%m-%d %H:%M:%S")
            meta["最后更新"] = mt
            records[rel] = ordered_meta(meta)
    save_records(out_root, records)
    return md_count, skip, len(records)


# ---------------------------------------------------------------------------
# 八、文件名安全
# ---------------------------------------------------------------------------
_ILLEGAL = re.compile(r'[\\/:*?"<>|\r\n\t]+')


def safe_name(s, max_len=48):
    s = _ILLEGAL.sub("-", s or "")
    s = re.sub(r"\s+", " ", s).strip(" .-")
    if len(s) > max_len:
        s = s[:max_len].rstrip(" .-")
    return s or "未命名"


# =====================================================================
# 模块：main 主流程（任务行格式）
# =====================================================================

"""
本地文档入库工具 —— 入口：本地文档 -> Markdown（清洗 + 脱敏 + 元数据双写）
============================================================================
输入格式（本地.txt，每行一条任务，竖线 | 分隔，共 5~6 个字段，# 开头为注释）：

    类型 | 主题 | 源文件夹路径 | 知识库文件夹[/子文件夹] | [子文件夹] | [备用字段]

字段说明：
  1. 类型      ：写入文件名与 front matter（如 合同文本 / 法律法规 / 判决书…）
  2. 主题      ：写入文件名与 front matter（如 货代 / 海商法…）；可留空自动抽取
  3. 源文件夹路径：要抓取/转换的本地文件夹（扫描其中的 .pdf/.doc/.docx）
  4. 知识库文件夹：知识库下的目标文件夹，可带子目录，如 “海事海商与涉外/03-合同文本”
  5. 子文件夹（可选）：如第 4 列未带子目录，可在此再指定一层（如 00-法律法规）
  6. 备用字段（可选）：预留，暂不处理

示例：
    合同文本 | 货代 | /Users/<你的用户名>/Desktop/学习素材/海事海商 | 海事海商与涉外/03-合同文本
    法律法规 | 海商法 | /Users/<你的用户名>/Downloads/法规整理 | 海事海商与涉外 | 00-法律法规

流程：遍历源文件夹全部文件 -> 解析 -> 清洗 -> 脱敏 -> 生成 .md 存入
知识库/<第4/5列目标>/，并在该目标目录根部重建 metadata.json（互为备份）。
全程不修改任何原始文件。双击 双击启动-本地文档入库.command 即可运行。
"""
import argparse
import datetime
import os
import sys

# 下列名字来自同文件内合并的各模块（parser/cleaner/masker/meta），无需 import

# ---------------------------------------------------------------------------
# 读取任务
# ---------------------------------------------------------------------------
def _split_field(raw, n=6):
    parts = [p.strip() for p in raw.split("|")]
    while len(parts) < n:
        parts.append("")
    return parts[:n]


def read_tasks():
    """解析 本地.txt，返回任务列表；每任务：kind/topic/src/kb/sub/raw。"""
    tasks, skipped = [], []
    if not os.path.exists(INPUT_FILE):
        return tasks, [f"找不到输入文件：{INPUT_FILE}"]
    with open(INPUT_FILE, encoding="utf-8") as f:
        lines = f.readlines()
    for raw in lines:
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        if "|" in line:                      # 新格式：类型|主题|路径|知识库文件夹[/子夹]|[子夹]|[备用]
            fields = _split_field(line, 6)
            kind, topic, src = fields[0], fields[1], fields[2]
            kb, sub = fields[3], fields[4]
            # fields[5] 预留（备用），暂不处理
        else:                                # 兼容旧格式：整行就是源文件夹路径
            kind = topic = kb = sub = ""
            src = line
        if not src:
            skipped.append(f"缺少源文件夹路径：{line}")
            continue
        tasks.append({"kind": kind, "topic": topic, "src": os.path.abspath(src),
                      "kb": kb, "sub": sub, "raw": line})
    return tasks, skipped


def target_root_of(kb_field, sub_field):
    """把“知识库文件夹[/子夹]”+ 可选子夹解析成绝对输出目录（知识库根下）。"""
    segs = []
    for ch in (kb_field or "").split("/"):
        ch = ch.strip().strip("\\")
        if ch:
            segs.append(ch)
    if sub_field:
        segs.append(sub_field.strip().strip("\\"))
    if not segs:
        segs = [OUTPUT_DEFAULT_NAME]
    return os.path.normpath(os.path.join(KB_ROOT, *segs))


def target_label_of(kb_field, sub_field):
    """用于报告的简短目标描述。"""
    t = target_root_of(kb_field, sub_field)
    rel = os.path.relpath(t, KB_ROOT)
    return rel if rel != "." else os.path.basename(t)


# ---------------------------------------------------------------------------
# 单文档处理
# ---------------------------------------------------------------------------
def _unique_md_path(out_dir, stem_md, src_path, force):
    """目标已存在时：同一原文件 -> 幂等跳过（返回 (path, 'skip')）；不同源 -> 追加 -2/-3…。"""
    cand = os.path.join(out_dir, stem_md)
    if not os.path.exists(cand):
        return cand, "new"
    if force:
        try:
            os.remove(cand)
        except OSError:
            pass
        return cand, "new"
    try:
        old, _ = read_frontmatter(cand)
        if old.get("原文件") == src_path:
            return cand, "skip"
    except Exception:
        pass
    stem = stem_md[:-3] if stem_md.lower().endswith(".md") else stem_md
    for i in range(2, 200):
        c = os.path.join(out_dir, f"{stem}-{i}.md")
        if not os.path.exists(c):
            return c, "new"
    return os.path.join(out_dir, f"{stem}-{len(os.listdir(out_dir)) + 1}.md"), "new"


def process_one_task(src_path, task, stat):
    """转换单个文档：返回 (rel_out, md_meta, flag)；
    flag: 'ok' 已生成 / 'skip' 幂等跳过 / 'err' 失败。"""
    stem = os.path.splitext(os.path.basename(src_path))[0]
    ext = os.path.splitext(src_path)[1].lower()
    try:
        raw_text = get_text(src_path)
    except ParserError as e:
        return None, None, f"err|{src_path}: {e}"
    except Exception as e:
        return None, None, f"err|{src_path}: 未知异常 {e}"

    engine = {"pdf": PDF_ENGINE, "doc": "textutil/antiword",
              "docx": "python-docx"}.get(ext.lstrip("."), "?")

    clean = clean_text(raw_text, join_lines=(ext == ".pdf"))     # 清洗（不改原文件）
    if not clean.strip():
        return None, None, f"err|{src_path}: 清洗后无可用文本（疑似扫描件）"

    auto_kind = detect_kind(stem, clean)                          # 自动识别（文书种类用）
    category = category_of(auto_kind)                             # 大类型：法律文书/合同/其他

    # ---- 类型 / 主题：任务行显式指定优先，留空则自动 ----
    kind_label = safe_name(task["kind"] or auto_kind, max_len=18) or auto_kind
    kind_label = kind_label or auto_kind

    # ---- 字段抽取（基于清洗后原文，先于脱敏） ----
    extra = {}
    if category == "法律文书":
        extra = extract_legal_meta(clean)
        for key in ("原告", "被告", "上诉人", "被上诉人"):
            if extra.get(key):
                extra[key] = mask_party(extra[key], role=key)
        if extra.get("裁判结果摘要"):
            extra["裁判结果摘要"] = mask_text(extra["裁判结果摘要"])[0].strip()
        date_str = extra.get("判决日期") or ""
    elif category == "合同":
        extra = {"代表哪方": detect_represented_party(clean)}
        date_str = ""
    else:
        date_str = ""
    if not date_str:                                             # 兜底：文件修改日期
        date_str = datetime.date.fromtimestamp(
            os.path.getmtime(src_path)).isoformat()

    # ---- 脱敏正文（只影响 md） ----
    masked_body, stats = mask_with_layers(clean)   # 三层检测：白名单→中文NER→正则规则
    if kind_label in EXTRA_MASK_TYPES:  # 合同文本专项：船名/日期/金额
        masked_body, _extra_stat = mask_contract_extra(masked_body)
        for _k, _v in _extra_stat.items():
            stats[_k] = stats.get(_k, 0) + _v
    auto_subject = extract_subject(auto_kind, stem, masked_body)
    subject = safe_name(task["topic"] or auto_subject, max_len=36) or "未命名"
    name_part = safe_name(mask_fragment(stem), max_len=40) or "未命名"

    # ---- 目标路径（平铺到任务指定的知识库目录；同名自动 -2/-3…） ----
    out_root = task["target"]
    out_dir = out_root
    if not os.path.isdir(out_dir):
        os.makedirs(out_dir, exist_ok=True)

    ymd = date_str.replace("-", "")
    stem_md = f"{kind_label}-{ymd}-{subject}-{name_part}.md"
    target_path, flag = _unique_md_path(out_dir, stem_md, src_path, task.get("force", False))
    if flag == "skip":
        return None, None, f"skip|{src_path}: 已转换过（{stem_md}）"

    # ---- 组装元数据（front matter 与 json 记录字段完全一致） ----
    rel_out = os.path.relpath(target_path, out_root).replace(os.sep, "/")
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    mtime = datetime.datetime.fromtimestamp(os.path.getmtime(src_path)).strftime("%Y-%m-%d %H:%M:%S")
    md_meta = {
        "类型": kind_label,
        "文书种类": auto_kind,
        "主题": subject,
        "关键字": guess_keywords(subject, auto_kind, masked_body),
        "日期": date_str,
        "名称": name_part,
        "原文件": src_path,
        "文件": rel_out,
        "解析方式": engine,
        "清洗": CLEAN_HEADER_FOOTER or CLEAN_LINEBREAK or CLEAN_PUNCT,
        "脱敏": bool(MASK_ENABLED and stats),
        "脱敏统计": stats,
        "首次入库": now,
        "最后更新": mtime,
    }
    md_meta.update(extra)

    body_md = text_to_markdown(masked_body)
    content = md_with_frontmatter(md_meta, body_md)
    with open(target_path, "w", encoding="utf-8") as f:
        f.write(content)

    stat["converted"] += 1
    return rel_out, md_meta, "ok"


# ---------------------------------------------------------------------------
# 报告
# ---------------------------------------------------------------------------
def write_report(out_root, stat, errors, notes, ok_list, started, targets_desc):
    ts = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    rep = os.path.join(BASE_DIR, f"{REPORT_PREFIX}{ts}.log")
    lines = ["=" * 70,
             f"  本地文档转 Markdown  运行报告  {ts}",
             "=" * 70,
             f"任务目标目录 : {', '.join(targets_desc)}",
             f"转换成功     : {stat.get('converted', 0)}",
             f"幂等跳过     : {stat.get('skipped', 0)}",
             f"失败         : {stat.get('failed', 0)}",
             f"本次耗时     : {(datetime.datetime.now() - started).total_seconds():.1f}s",
             f"检测层       : {stat.get('layers', '')}",
             "-" * 70]
    for rel in ok_list:
        lines.append(f"  [OK] {rel}")
    if notes:
        lines.append("-" * 70)
        lines.append("跳过/提示：")
        for e in notes:
            lines.append(f"  [--] {e}")
    if errors:
        lines.append("-" * 70)
        lines.append("失败明细：")
        for e in errors:
            lines.append(f"  [!!] {e}")
    lines.append("=" * 70)
    try:
        with open(rep, "w", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
    except OSError:
        rep = ""
    if errors:
        try:
            with open(ERROR_LOG, "a", encoding="utf-8") as f:
                f.write(f"\n===== {ts} =====\n" + "\n".join(errors) + "\n")
        except OSError:
            pass
    return rep


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------
def run(args):
    started = datetime.datetime.now()
    tasks, skipped = read_tasks()
    if skipped:
        for s in skipped:
            print(f"[配置] {s}")
    if not tasks:
        print(f"[错误] {INPUT_FILE} 中没有任何任务行。请按如下格式填写：")
        print("       类型 | 主题 | 源文件夹路径 | 知识库文件夹[/子文件夹] | [子文件夹] | [备用]")
        return 1

    valid, invalid_src = [], []
    for t in tasks:
        if os.path.isdir(t["src"]):
            t["target"] = target_root_of(t["kb"], t["sub"])
            t["force"] = args.force
            valid.append(t)
        else:
            invalid_src.append(t["src"])
    if invalid_src:
        for s in invalid_src:
            print(f"[警告] 源文件夹不存在，已跳过：{s}")
    if not valid:
        print("[错误] 没有可用的源文件夹，程序退出。")
        return 1

    print("=" * 70)
    print(f"  本地文档入库工具  任务数：{len(valid)}")
    for t in valid:
        print(f"  - {t['kind'] or '自动'} | {t['topic'] or '自动主题'} | "
              f"{t['src']} -> 知识库/{target_label_of(t['kb'], t['sub'])}")
    print("=" * 70)

    stat = {"converted": 0, "skipped": 0, "failed": 0}
    errors, notes, ok_list = [], [], []
    total_files = 0
    file_jobs = []
    for t in valid:
        files = list_source_files([t["src"]])
        total_files += len(files)
        for full, rel, _top in files:
            file_jobs.append((full, t))
    print(f"共发现待处理文件 {total_files} 个。\n")

    for i, (full, t) in enumerate(file_jobs, 1):
        rel_out, _meta, flag = process_one_task(full, t, stat)
        if flag == "ok":
            ok_list.append(rel_out)
            print(f"[{i}/{total_files}] OK -> {os.path.join(target_label_of(t['kb'], t['sub']), rel_out)}")
        elif flag.startswith("skip"):
            stat["skipped"] += 1
            msg = flag.split("|", 1)[1] if "|" in flag else flag
            notes.append(msg)
            print(f"[{i}/{total_files}] 跳过（已转换过）{os.path.basename(full)}")
        else:
            stat["failed"] += 1
            errors.append(_err_msg(flag))
            print(f"[{i}/{total_files}] 失败：{_err_msg(flag).split('|', 2)[-1]}")

    # 每个任务目标目录分别重建 metadata.json
    for t in valid:
        try:
            sync_metadata(t["target"])
        except Exception as e:
            print(f"[警告] metadata.json 重建失败（{t['target']}）：{e}")

    layers_txt = layer_status_text()
    stat["layers"] = layers_txt
    print("\n" + "=" * 60)
    print(f"  完成：转换 {stat['converted']} / 幂等跳过 {stat['skipped']} / 失败 {stat['failed']}")
    print(f"  {layers_txt}")
    print("=" * 60)
    targets_desc = sorted({target_label_of(t["kb"], t["sub"]) for t in valid})
    rep = write_report(valid[0]["target"] if valid else KB_ROOT, stat, errors, notes,
                       ok_list, started, targets_desc)
    if rep:
        print(f"\n运行报告：{rep}")
    print("\n提示：改了 md 头部字段后，再双击运行一次即可重建 metadata.json"
          "（已转换过的文件会自动跳过）。")
    return 0 if stat["failed"] == 0 else 2


def _err_msg(flag):
    return flag.split("|", 1)[1] if "|" in flag else flag


def main():
    ap = argparse.ArgumentParser(description="本地文档 -> Markdown（清洗+脱敏+元数据双写）")
    ap.add_argument("--force", action="store_true", help="目标 md 已存在时覆盖重转")
    ap.add_argument("--no-mask", action="store_true", help="本次运行临时关闭脱敏")
    args = ap.parse_args()
    if args.no_mask:
        globals()["MASK_ENABLED"] = False
    try:
        code = run(args)
    except KeyboardInterrupt:
        print("\n\n已中断。")
        code = 130
    sys.exit(code)



if __name__ == "__main__":
    main()
