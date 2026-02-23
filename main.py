import pandas as pd
from playwright.sync_api import sync_playwright
from bs4 import BeautifulSoup
import re
from pathlib import Path

def extract_main_text(html: str) -> str:
    soup = BeautifulSoup(html, "lxml")

    # 去掉明显的噪声标签
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()

    # 方案1：如果你已知道正文容器的选择器，直接填这里（最稳）
    # 例如：node = soup.select_one("div.article-content")
    # 若 node 不为 None，则 return node.get_text("\n", strip=True)

    # 方案2：通用策略——找“文本最长”的块（通常就是正文）
    candidates = soup.find_all(["article", "section", "div"])
    best_text = ""
    for node in candidates:
        txt = node.get_text()
        # normalize newlines/spaces similar to previous behavior
        txt = re.sub(r"\r\n?", "\n", txt)
        txt = re.sub(r"[ \t]+", " ", txt).strip()
        # 过滤过短块
        if len(txt) > len(best_text) and len(txt) >= 300:
            best_text = txt

    # 兜底：拿 body
    if len(best_text) < 300 and soup.body:
        best_text = soup.body.get_text()
        best_text = re.sub(r"\r\n?", "\n", best_text)
        best_text = re.sub(r"[ \t]+", " ", best_text).strip()

    return best_text

def norm_text(s: str) -> str:
    s = s.replace("\u3000", " ")
    s = re.sub(r"\r\n?", "\n", s)
    s = re.sub(r"[ \t]+", " ", s)
    return s.strip()

# Use a Unicode-aware filter that keeps only XML-legal characters per XML 1.0
def _remove_illegal_xml_chars(s: str) -> str:
    if not isinstance(s, str):
        s = str(s)
    out_chars = []
    for ch in s:
        cp = ord(ch)
        # Allowed XML 1.0: #x9 | #xA | #xD | [#x20-#xD7FF] | [#xE000-#xFFFD] | [#x10000-#x10FFFF]
        if cp == 0x9 or cp == 0xA or cp == 0xD:
            out_chars.append(ch)
        elif 0x20 <= cp <= 0xD7FF:
            out_chars.append(ch)
        elif 0xE000 <= cp <= 0xFFFD:
            out_chars.append(ch)
        elif 0x10000 <= cp <= 0x10FFFF:
            out_chars.append(ch)
        else:
            # skip illegal char
            continue
    return "".join(out_chars)


def clean_cell_value(v):
    """Return a value safe to write into Excel (remove XML-illegal chars from strings).
    Keep numeric/NaN as-is to preserve types.
    """
    if v is None:
        return v
    if pd.isna(v):
        return v
    # Keep numeric and bool as-is
    if isinstance(v, (int, float, bool)):
        return v
    # Convert other values to str and sanitize
    s = str(v)
    s = _remove_illegal_xml_chars(s)
    return s


def sanitize_df_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    """Return a sanitized copy of df where all cells are safe for openpyxl."""
    out = df.copy()
    for col in out.columns:
        out[col] = out[col].apply(clean_cell_value)
    return out


def first_nonempty_line(text: str) -> str:
    for ln in text.splitlines():
        ln = ln.strip()
        if ln:
            return ln
    return ""


def label_pat(label: str) -> str:
    # 支持“办 公 室”这种带空格的标签：字符之间允许任意空白
    chars = [re.escape(c) for c in label if c.strip()]
    return r"\s*".join(chars)


def extract_after_label(text: str, label: str) -> str:
    """
    提取：
      标签：值
      标签：\n值
    返回标签后第一个非空值/非空行（单行）
    """
    pat = rf"{label_pat(label)}\s*[:：]?\s*(.*)"
    m = re.search(pat, text)
    if not m:
        return ""
    v = (m.group(1) or "").strip()
    if v:
        return v.split("\n", 1)[0].strip()

    tail = text[m.end():]
    for ln in tail.splitlines():
        ln = ln.strip()
        if ln:
            return ln
    return ""


def extract_email(text: str) -> str:
    m = re.search(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b", text)
    return m.group(0) if m else ""


def extract_school(text: str) -> str:
    # 优先匹配“兰州大学xx学院”，否则匹配任意“xx学院”
    m = re.search(r"兰州大学\s*([^\s，。,；;]{2,30}学院)", text)
    if m:
        return m.group(1).strip()
    m = re.search(r"([^\s，。,；;]{2,30}学院)", text)
    return m.group(1).strip() if m else ""


def extract_gender(text: str) -> str:
    v = extract_after_label(text, "性别")
    return v if v in ("男", "女") else ""  # 不猜


def extract_jiguan(text: str) -> str:
    v = extract_after_label(text, "籍贯")
    if v:
        return v
    m = re.search(r"出生于\s*([^\s，。,；;]{2,20})", text)
    return m.group(1).strip() if m else ""


def sectionize_by_headings(text: str) -> dict:
    """
    用“XX：”作为小标题切段，返回 {标题: 内容}。
    注意：这是启发式切分（网页不统一），但对“教育背景/工作经历/论文/获奖”通常够用。
    """
    lines = [ln.strip() for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]

    sections = {}
    current = "__PREFACE__"
    buf = []

    heading_re = re.compile(r"^([\u4e00-\u9fa5A-Za-z0-9（）()\-\s]{2,20})\s*[:：]$")

    def flush():
        nonlocal buf, current
        if buf:
            sections[current] = "\n".join(buf).strip()
        buf = []

    for ln in lines:
        m = heading_re.match(ln)
        if m:
            flush()
            current = m.group(1).strip()
            continue
        buf.append(ln)

    flush()
    return sections


def pick_section_text(sections: dict, keys: list[str]) -> str:
    # 先精确标题
    for k in keys:
        if k in sections and sections[k].strip():
            return sections[k].strip()
    # 再模糊标题包含
    for title, body in sections.items():
        for k in keys:
            if k in title and body.strip():
                return body.strip()
    return ""


def collect_by_keywords(text: str, keywords: list[str], max_chars: int = 5000) -> str:
    """
    兜底：把包含关键词的行拼起来。
    """
    hits = []
    for ln in text.splitlines():
        ln = ln.strip()
        if ln and any(k in ln for k in keywords):
            hits.append(ln)
    # 去重保序
    out = "；".join(dict.fromkeys(hits))
    return out[:max_chars].strip("；")


def extract_education(text: str, sections: dict) -> str:
    s = pick_section_text(sections, ["教育背景", "教育经历", "学习经历", "学历学位", "学历", "学位"])
    if s:
        return s
    return collect_by_keywords(text, ["本科", "学士", "硕士", "博士", "博士后", "毕业于", "获学位"])


def extract_degree_sections(education_text: str) -> dict:
    """
    从 education_text 中按段查找包含学位关键词的段落。
    返回字典：{"本科": ..., "硕士": ..., "博士": ..., "博士后": ...}，找不到时为 None。
    仅当段落显式包含关键词才归类（启发式）。
    """
    out: dict[str, str | None] = {"本科": None, "硕士": None, "博士": None, "博士后": None}
    if not education_text:
        return out

    parts = [p.strip() for p in re.split(r"[\n；;。.、]+", education_text) if p.strip()]
    buckets = {"本科": [], "硕士": [], "博士": [], "博士后": []}

    for p in parts:
        # 博士后先匹配以免被博士捕获
        if "博士后" in p:
            buckets["博士后"].append(p)
            continue
        if "博士" in p:
            buckets["博士"].append(p)
            continue
        if "硕士" in p:
            buckets["硕士"].append(p)
            continue
        if "本科" in p or "学士" in p:
            buckets["本科"].append(p)

    for k, lst in buckets.items():
        if lst:
            out[k] = "；".join(dict.fromkeys(lst))
        else:
            out[k] = None

    return out


def extract_work(text: str, sections: dict) -> str:
    s = pick_section_text(sections, ["工作履历", "工作经历", "工作简历", "任职经历", "工作"])
    if s:
        return s
    return collect_by_keywords(text, ["工作", "任职", "历任", "聘任", "就职", "入职", "博士后"])


def extract_papers(text: str, sections: dict) -> str:
    s = pick_section_text(sections, ["发表论文", "论文", "代表性论文", "科研成果", "论文发表"])
    if s:
        return s
    return collect_by_keywords(text, ["论文", "DOI", "SCI", "EI", "期刊", "J.", "Vol.", "No."])


def extract_prizes(text: str, sections: dict) -> str:
    s = pick_section_text(sections, ["获得奖项", "获奖情况", "奖励", "荣誉", "获奖"])
    if s:
        return s
    return collect_by_keywords(text, ["获奖", "奖励", "荣誉", "表彰"])


def split_work_units(work_text: str) -> list:
    """
    将工作履历文本拆分为一条条工作单位的描述（启发式）。
    返回一个字符串列表，顺序保留文本中出现的先后顺序。

    策略：按换行/分号/句号等分段；丢弃极短无意义片段；去重并保序。
    """
    if not work_text:
        return []

    # 先按常见分隔符分段
    parts = [p.strip() for p in re.split(r"[\n；;。.、]+", work_text) if p.strip()]
    # 过滤掉太短的噪声片段（例如单个年份或标点），保留长度>=4的片段
    parts = [p for p in parts if len(p) >= 4]

    # 有时单位名在逗号分隔的段中出现，尝试进一步拆分但只在段较长时进行
    expanded = []
    for p in parts:
        if len(p) > 80 and ("，" in p or "," in p):
            sub = [s.strip() for s in re.split(r"[，,]", p) if len(s.strip()) >= 4]
            if len(sub) > 1:
                expanded.extend(sub)
                continue
        expanded.append(p)

    # 去重保序
    seen = set()
    out = []
    for p in expanded:
        if p in seen:
            continue
        seen.add(p)
        out.append(p)

    return out


def main():
    df = pd.read_excel("data.xlsx", engine="openpyxl")

    for i in range(len(df)):
        # determine person name from input row (try multiple possible column names)
        input_row = df.iloc[i]
        person_name = None
        for col in ("name", "姓名", "Name"):
            if col in df.columns and pd.notna(input_row[col]):
                person_name = str(input_row[col])
                break
        if not person_name:
            person_name = f"row_{i}"

        URL = input_row.get("homepage")
        PROFILE_DIR = "pw_profile"  # 保存 cookie/localStorage 的目录（首次运行会自动创建）
        OUTPUT_XLSX = "profile.xlsx"

        # If homepage missing, record and continue
        if not URL or (isinstance(URL, float) and pd.isna(URL)):
            err_msg = "网页地址缺失 (homepage 缺失)"
            print(f"无法打开网页（{person_name}）：{err_msg}")
            failure_row = {"姓名": person_name, "homepage": URL, "错误": err_msg}
            result = pd.DataFrame([failure_row])
            try:
                if Path(OUTPUT_XLSX).exists():
                    existing = pd.read_excel(OUTPUT_XLSX, engine="openpyxl")
                    out_df = pd.concat([existing, result], ignore_index=True)
                else:
                    out_df = result
            except Exception as e2:
                print("读取现有输出文件失败，改为仅写入本次结果。错误:", e2)
                out_df = result
            # sanitize before writing to avoid openpyxl IllegalCharacterError
            try:
                sanitize_df = sanitize_df_for_excel(out_df)
                sanitize_df.to_excel(OUTPUT_XLSX, index=False)
            except Exception as e3:
                print("写入 Excel 时发生错误（已尝试清理内容）：", e3)
                # fallback: try writing only the failure message as bare text csv
                Path(OUTPUT_XLSX.replace('.xlsx', '_failures.csv')).write_text(
                    f"{person_name},{URL},{err_msg}\n", encoding='utf-8')
            print(f"已追加故障信息：{OUTPUT_XLSX}")
            continue

        # Try to open the page and extract content; if it fails, record the failure and continue
        html = ""
        try:
            with sync_playwright() as p:
                # 用系统 Chrome（更像真实用户）；没装 Chrome 可删掉 channel="chrome"
                context = p.chromium.launch_persistent_context(
                    user_data_dir=PROFILE_DIR,
                    channel="chrome",
                    headless=False,
                    args=["--disable-blink-features=AutomationControlled"],
                    locale="zh-CN",
                    # omit explicit viewport to satisfy type checker; page can still resize if needed
                )

                page = context.new_page()
                resp = page.goto(URL, wait_until="domcontentloaded", timeout=60_000)
                print("HTTP status:", resp.status if resp else None)

                # 给页面一点时间加载内容（尤其是有脚本/异步资源）
                page.wait_for_timeout(3000)

                # 看到页面正常后按回车继续（如果有安全验证就在此时手动完成）
                # 自动继续：若需要在某些页面手动完成验证，可将此处改回 input(...) 或运行时使用交互模式
                print("自动继续：导出 HTML（若需手动验证，请临时启用交互模式）")
                page.wait_for_timeout(2000)

                page.wait_for_timeout(1000)

                # 保存截图和 HTML
                page.screenshot(path="debug.png", full_page=True)
                html = page.content()
                print("HTML length:", len(html))

                with open("rendered.html", "w", encoding="utf-8") as f:
                    f.write(html)

                # 抽取正文文本
                text = extract_main_text(html)
                with open("content.txt", "w", encoding="utf-8") as f:
                    f.write(text)

                print("已生成 debug.png / rendered.html / content.txt")
                print("\n=== 内容预览（前 600 字）===\n")
                print(text[:600])

                context.close()

        except Exception as e:
            # Report and record the failure, then continue to next person
            err_msg = f"网页打开失败: {e}"
            print(f"无法打开网页（{person_name}）：{e}")

            # create a failure row and append to Excel
            failure_row = {
                "姓名": person_name,
                "homepage": URL,
                "错误": err_msg,
            }
            result = pd.DataFrame([failure_row])
            try:
                if Path(OUTPUT_XLSX).exists():
                    existing = pd.read_excel(OUTPUT_XLSX, engine="openpyxl")
                    out_df = pd.concat([existing, result], ignore_index=True)
                else:
                    out_df = result
            except Exception as e2:
                print("读取现有输出文件失败，改为仅写入本次结果。错误:", e2)
                out_df = result

            # sanitize before writing to avoid openpyxl IllegalCharacterError
            try:
                sanitize_df = sanitize_df_for_excel(out_df)
                sanitize_df.to_excel(OUTPUT_XLSX, index=False)
            except Exception as e3:
                print("写入 Excel 时发生错误（已尝试清理内容）：", e3)
                Path(OUTPUT_XLSX.replace('.xlsx', '_failures.csv')).write_text(
                    f"{person_name},{URL},{err_msg}\n", encoding='utf-8')
            print(f"已追加故障信息：{OUTPUT_XLSX}")
            continue

        INPUT_TXT = "content.txt"

        raw = Path(INPUT_TXT).read_text(encoding="utf-8", errors="ignore")
        text = norm_text(raw)
        sections = sectionize_by_headings(text)

        name = first_nonempty_line(text)
        email = extract_email(text)

        zhicheng = extract_after_label(text, "职称")
        # 如果“职称”没写成标签，可用常见职称兜底
        if not zhicheng:
            m = re.search(r"(教授|副教授|讲师|研究员|副研究员|助理研究员)", text)
            zhicheng = m.group(1) if m else ""

        zhiwu = extract_after_label(text, "职务")
        if not zhiwu:
            # 兜底：从简介前几百字里抓常见“职务/身份”关键词
            intro = text[:800]
            kws = ["博士生导师", "硕士生导师", "系主任", "副院长", "院长", "书记", "副书记", "主任", "副主任"]
            hit = [k for k in kws if k in intro]
            zhiwu = "；".join(dict.fromkeys(hit))

        # 提取教育背景并按学位关键词分类
        education_full = extract_education(text, sections)
        degree_sections = extract_degree_sections(education_full)

        # 提取工作履历原文并拆成工作单位字段（工作单位1、工作单位2...）
        work_text = extract_work(text, sections)
        work_units = split_work_units(work_text)

        row = {
            "姓名": name,
            "homepage": URL,
            "学院": extract_school(text),
            "性别": extract_gender(text),
            "职称": zhicheng,
            "职务": zhiwu,
            "电子邮箱": extract_after_label(text, "电子邮箱") or extract_after_label(text, "电子邮件") or email,
            "籍贯": extract_jiguan(text),
            "教育背景": education_full,
            "本科": degree_sections.get("本科"),
            "硕士": degree_sections.get("硕士"),
            "博士": degree_sections.get("博士"),
            "博士后": degree_sections.get("博士后"),
            "工作履历": work_text,
            "发表论文": extract_papers(text, sections),
            "获得奖项": extract_prizes(text, sections),
        }

        # 将拆分出的每个工作单位加入到 row 中，键名为 工作单位1/2/3...
        for idx, unit in enumerate(work_units, start=1):
            row[f"工作单位{idx}"] = unit

        result = pd.DataFrame([row])
        # Append the new row to OUTPUT_XLSX instead of overwriting
        try:
            if Path(OUTPUT_XLSX).exists():
                existing = pd.read_excel(OUTPUT_XLSX, engine="openpyxl")
                out_df = pd.concat([existing, result], ignore_index=True)
            else:
                out_df = result
        except Exception as e:
            # If reading existing file fails for any reason, fallback to writing only the new row
            print("读取现有输出文件失败，改为仅写入本次结果。错误:", e)
            out_df = result

        # Sanitize DataFrame before writing to Excel
        try:
            sanitize_df = sanitize_df_for_excel(out_df)
            sanitize_df.to_excel(OUTPUT_XLSX, index=False)
        except Exception as e3:
            print("写入 Excel 时发生错误（已尝试清理内容）：", e3)
            Path(OUTPUT_XLSX.replace('.xlsx', '_failures.csv')).write_text(
                sanitize_df_for_excel(result).to_csv(index=False, encoding='utf-8'),
                encoding='utf-8')
            # continue anyway
        print(f"已追加/生成：{OUTPUT_XLSX}")
        print(result)

if __name__ == "__main__":
    main()
