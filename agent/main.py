#!/usr/bin/env python3
import argparse
import re
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from difflib import SequenceMatcher
from io import BytesIO
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup
from pypdf import PdfReader
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, Side, PatternFill
from openpyxl.utils import get_column_letter

BASE = "https://www.xaprtc.com"
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )
}

CHANNEL_BID_NOTICE = "264"  # 招标/资审公告
CHANNEL_OPEN_RESULT = "424"  # 开标结果
CHANNEL_CANDIDATE = "269"  # 中标候选人公示
CHANNEL_LAND_MINING = "390"  # 土地及矿业权
CHANNEL_WIN_NOTICE = "271"  # 中标公示（核验中标人）


@dataclass
class ListItem:
    notice_date: date
    title: str
    detail_url: str


@dataclass
class WinnerNotice:
    notice_date: date
    project_key: str
    project_loose_key: str
    project_title: str
    winners: List[str]


def fetch_html(session: requests.Session, url: str, timeout: int = 12) -> str:
    resp = session.get(url, headers=HEADERS, timeout=timeout)
    resp.raise_for_status()
    resp.encoding = resp.apparent_encoding or resp.encoding
    return resp.text


def build_list_url(channel_id: str, page: int) -> str:
    if page <= 1:
        return f"{BASE}/queryContent-jyxx.jspx?channelId={channel_id}"
    return f"{BASE}/queryContent_{page}-jyxx.jspx?channelId={channel_id}"


def parse_date(text: str) -> Optional[date]:
    m = re.search(r"(20\d{2})-(\d{2})-(\d{2})", text)
    if not m:
        return None
    y, mth, d = map(int, m.groups())
    return date(y, mth, d)


def parse_list_items(html: str, page_url: str) -> List[ListItem]:
    soup = BeautifulSoup(html, "html.parser")
    items: List[ListItem] = []

    for li in soup.select("ul.sx-lieul > li"):
        a = li.select_one("a[href*='.jhtml']")
        if not a:
            continue

        title = " ".join(a.get_text(" ", strip=True).split())
        href = a.get("href", "").strip()
        if not href:
            continue

        text = " ".join(li.get_text(" ", strip=True).split())
        d = parse_date(text)
        if not d:
            continue

        items.append(ListItem(notice_date=d, title=title, detail_url=urljoin(page_url, href)))

    return items


def first_match(patterns: List[str], text: str) -> str:
    for p in patterns:
        m = re.search(p, text, flags=re.IGNORECASE)
        if m:
            g = m.group(1) if m.groups() else m.group(0)
            return " ".join(g.split())
    return ""


def normalize_datetime_str(raw: str) -> str:
    s = raw.strip().replace("：", ":")
    # 站点部分公告会把数字拆开为“202 6”“0 0”，先合并数字间空格。
    s = re.sub(r"(?<=\d)\s+(?=\d)", "", s)

    m_cn = re.search(
        r"(20\d{2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日(?:\s*(\d{1,2})\s*时\s*(\d{1,2})\s*分(?:\s*(\d{1,2})\s*秒)?)?",
        s,
    )
    if m_cn:
        y, mo, d, hh, mm, ss = m_cn.groups()
        if hh is not None and mm is not None:
            return f"{int(y):04d}-{int(mo):02d}-{int(d):02d} {int(hh):02d}:{int(mm):02d}"
        return f"{int(y):04d}-{int(mo):02d}-{int(d):02d}"

    s2 = s.replace("年", "-").replace("月", "-").replace("日", "")
    s2 = s2.replace("时", ":").replace("分", ":").replace("秒", "")
    s2 = re.sub(r"\s+", " ", s2).strip()
    s2 = re.sub(r":{2,}", ":", s2)
    s2 = re.sub(r"\s*:\s*", ":", s2)
    s2 = re.sub(r"(\d{4}-\d{1,2}-\d{1,2})(\d{1,2}:\d{2}(?::\d{2})?)", r"\1 \2", s2)

    for fmt in ["%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"]:
        try:
            return datetime.strptime(s2, fmt).strftime("%Y-%m-%d %H:%M" if "%H" in fmt else "%Y-%m-%d")
        except ValueError:
            pass
    return raw.strip()


def derive_project_name_from_title(title: str) -> str:
    t = re.sub(r"^【[^】]*】", "", title).strip()
    t = re.sub(r"(招标公告|资格预审公告|中标候选人公示|开标记录表|开标结果)$", "", t).strip()
    return t or title


def parse_amount_to_wanyuan(raw: str) -> Optional[float]:
    if not raw:
        return None

    m = re.search(r"([0-9][0-9,]*(?:\.[0-9]+)?)\s*(亿元|万元|元)", raw)
    if not m:
        return None

    val = float(m.group(1).replace(",", ""))
    unit = m.group(2)
    if unit == "亿元":
        val *= 10000
    elif unit == "元":
        val /= 10000

    return float(f"{val:.4f}")


def parse_bid_notice_detail(session: requests.Session, item: ListItem) -> Dict[str, Any]:
    html = fetch_html(session, item.detail_url)
    soup = BeautifulSoup(html, "html.parser")
    article = soup.select_one(".article")
    raw_text = article.get_text(" ", strip=True) if article else soup.get_text(" ", strip=True)
    text = " ".join(raw_text.split())

    project_name = first_match(
        [
            r"本招标项目\s*([^（()，。；\s]+(?:项目|工程|标段)[^（()，。；]*)\s*（项目名称",
            r"招标项目名称[:：]\s*([^。；\n]+)",
            r"项目名称[:：]\s*([^。；\n]+)",
        ],
        text,
    ) or derive_project_name_from_title(item.title)

    owner = first_match([r"项目业主为\s*([^，。；]+)", r"招标人为\s*([^，。；]+)", r"招标人[:：]\s*([^。；\n]+)"], text)
    agency = first_match([r"招标代理机\s*构为\s*([^，。；]+)", r"招标代理机构[:：]\s*([^。；\n]+)"], text)
    amount = first_match(
        [
            r"(项目总投资[^。；\n]{0,40}?[0-9][0-9.,]*\s*(?:亿元|万元|元))",
            r"(合同估算价[^。；\n]{0,40}?[0-9][0-9.,]*\s*(?:亿元|万元|元))",
            r"(合同额[^。；\n]{0,40}?[0-9][0-9.,]*\s*(?:亿元|万元|元))",
            r"(招标控制价[^。；\n]{0,40}?[0-9][0-9.,]*\s*(?:亿元|万元|元))",
        ],
        text,
    )
    amount_wanyuan = parse_amount_to_wanyuan(amount)
    deadline_text = re.sub(r"(?<=\d)\s+(?=\d)", "", text)
    deadline_raw = first_match(
        [
            r"投标文件(?:递交|提交)[^。；\n]{0,80}?截止时间[^0-9]{0,16}((?:20\d{2})\s*[年/-]\s*\d{1,2}\s*[月/-]\s*\d{1,2}(?:\s*日)?(?:\s*\d{1,2}\s*(?:[:：时])\s*\d{1,2}(?:\s*(?::|分)\s*\d{1,2}\s*秒?)?)?)",
            r"(?:投标截止时间|截止时间)[^0-9]{0,16}((?:20\d{2})\s*[年/-]\s*\d{1,2}\s*[月/-]\s*\d{1,2}(?:\s*日)?(?:\s*\d{1,2}\s*(?:[:：时])\s*\d{1,2}(?:\s*(?::|分)\s*\d{1,2}\s*秒?)?)?)",
        ],
        deadline_text,
    )

    return {
        "公告日期": item.notice_date.isoformat(),
        "项目名称": project_name,
        "项目业主": owner,
        "招标代理机构": agency,
        "投资或合同（万元）": amount_wanyuan,
        "投标文件递交的截止时间": normalize_datetime_str(deadline_raw) if deadline_raw else "",
        "公告标题": item.title,
        "公告链接": item.detail_url,
    }


def extract_attachment_url(soup: BeautifulSoup, page_url: str) -> str:
    for a in soup.select("a[href]"):
        href = a.get("href", "").strip()
        text = a.get_text(" ", strip=True)
        if not href:
            continue
        if "upload!download.do" in href or "开标" in text or "记录表" in text:
            return urljoin(page_url, href)
    return ""


def parse_credit_scores(lines: List[str]) -> List[Tuple[str, str]]:
    start = -1
    for i, line in enumerate(lines):
        if "信用分评价分数" in line:
            start = i
            break
    if start == -1:
        return []

    # 优先按“信用分查询记录表”行结构提取，避免逐词扫描误把代码碎片当信用分。
    block_lines = lines[start : min(len(lines), start + 600)]
    flat = re.sub(r"\s+", " ", " ".join(block_lines))
    flat = re.sub(r"(\d)\s*\.\s*(\d)", r"\1.\2", flat)
    patt = re.compile(
        r"(?:^| )\d{1,3}\s+"  # 序号
        r"(.+?)\s+"  # 企业名称
        r"[0-9A-Z]{18}(?:\s*[;；]\s*[0-9A-Z]{18})*\s+"  # 统一社会信用代码（可多家）
        r"([0-9]+(?:\.[0-9]+)?(?:\s*[;；]\s*[0-9]+(?:\.[0-9]+)?)*)\s+"  # 信用分评价分数（可多值）
        r"(?:AAA|AA\+|AA|A\+|A|B|C|D)"  # 信用评价等级
    )
    row_out: List[Tuple[str, str]] = []
    for mm in patt.finditer(flat):
        company = mm.group(1).strip()
        score_raw = mm.group(2).strip()
        nums = re.findall(r"\d+(?:\.\d+)?", score_raw)
        clean: List[str] = []
        for n in nums:
            try:
                fv = float(n)
            except ValueError:
                continue
            if 80 <= fv <= 200:
                clean.append(f"{fv:.1f}")
        if company and clean:
            row_out.append((company, ";".join(clean)))
    if row_out:
        uniq = []
        seen = set()
        for c, s in row_out:
            k = (c, s)
            if k not in seen:
                seen.add(k)
                uniq.append(k)
        return uniq

    out: List[Tuple[str, str]] = []
    i = start + 1
    while i < len(lines):
        if not re.fullmatch(r"\d+", lines[i]):
            i += 1
            continue

        i += 1
        company_parts: List[str] = []
        while i < len(lines):
            cur = lines[i]
            if re.fullmatch(r"\d+", cur):
                break
            if re.search(r"[0-9A-Z]{18}", cur):
                break
            company_parts.append(cur)
            i += 1

        if i >= len(lines):
            break

        # 统一社会信用代码可能为多家单位，可能出现在一行中（以分号分隔）
        code_scans = 0
        while i < len(lines) and code_scans < 4:
            cur = lines[i]
            if re.search(r"[0-9A-Z]{18}", cur):
                i += 1
                code_scans += 1
                continue
            break

        score_tokens: List[str] = []
        look = i
        while look < len(lines) and look < i + 10:
            cur = lines[look]
            cur = re.sub(r"(\d)\s*\.\s*(\d)", r"\1.\2", cur)
            if re.fullmatch(r"\d+", cur):
                break
            nums = re.findall(r"\d+(?:\.\d+)?", cur)
            if nums:
                for n in nums:
                    nv = n.replace(".", "")
                    # 过滤统一社会信用代码等长数字，仅保留信用分评价分数
                    if len(nv) >= 8:
                        continue
                    try:
                        fv = float(n)
                    except ValueError:
                        continue
                    if fv <= 0 or fv > 1000:
                        continue
                    score_tokens.append(n)
            # 同一行可能既有“信用分评价分数”又有“AAA”等级，需先提取分数再决定是否结束。
            if "信用评价等级" in cur or "行业" in cur:
                look += 1
                continue
            if re.search(r"AAA|AA\+|AA|A\+|A|B|C|D|施工单位|监理单位|设计单位", cur):
                if score_tokens:
                    look += 1
                break
            look += 1

        company = "".join(company_parts).strip()
        if company and score_tokens:
            out.append((company, ";".join(score_tokens)))
        i = max(i, look)

    uniq: List[Tuple[str, str]] = []
    seen = set()
    for c, s in out:
        k = (c, s)
        if k not in seen:
            seen.add(k)
            uniq.append(k)
    return uniq


def parse_open_record_prices(lines: List[str]) -> List[Tuple[str, str]]:
    start = -1
    for i, line in enumerate(lines):
        if "投标单位名称" in line and "投标报价" in " ".join(lines[i : i + 8]):
            start = i
            break
    if start == -1:
        return []

    out: List[Tuple[str, str]] = []
    i = start + 1
    while i < len(lines):
        if "信用分查询记录表" in lines[i] or "信用分评价分数" in lines[i]:
            break
        if not re.fullmatch(r"\d+", lines[i]):
            i += 1
            continue

        i += 1
        company_parts: List[str] = []
        while i < len(lines):
            if lines[i] in {"已递交", "未递交", "是", "否", "满足", "满足招标文件要求", "不满足"}:
                break
            if re.fullmatch(r"\d+", lines[i]):
                break
            if re.fullmatch(r"[0-9A-Z]{18}", lines[i]):
                break
            if re.fullmatch(r"[0-9]+(?:\.[0-9]+)?", lines[i]):
                break
            company_parts.append(lines[i])
            i += 1

        if not company_parts:
            continue

        price = ""
        scan = i
        for _ in range(8):
            if scan >= len(lines):
                break
            if re.fullmatch(r"[0-9]+(?:\.[0-9]+)?", lines[scan]):
                price = lines[scan]
                i = scan + 1
                break
            scan += 1

        company = "".join(company_parts).strip()
        if company and price:
            out.append((company, price))

    uniq: List[Tuple[str, str]] = []
    seen = set()
    for c, p in out:
        k = (c, p)
        if k not in seen:
            seen.add(k)
            uniq.append(k)
    return uniq


def parse_open_result_pdf(session: requests.Session, pdf_url: str) -> Tuple[str, str]:
    if not pdf_url:
        return "", ""

    resp = session.get(pdf_url, headers=HEADERS, timeout=45)
    resp.raise_for_status()

    text = "\n".join((p.extract_text() or "") for p in PdfReader(BytesIO(resp.content)).pages)
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

    open_records = parse_open_record_prices(lines)
    credit_scores = parse_credit_scores(lines)

    open_text = "；".join([f"{name}:{price}" for name, price in open_records])
    credit_text = "；".join([f"{name}:{score}" for name, score in credit_scores])
    return open_text, credit_text


def parse_open_result_detail(session: requests.Session, item: ListItem) -> Dict[str, Any]:
    html = fetch_html(session, item.detail_url)
    soup = BeautifulSoup(html, "html.parser")
    title_node = soup.select_one(".notice-p")
    title = title_node.get_text(" ", strip=True) if title_node else item.title

    pdf_url = extract_attachment_url(soup, item.detail_url)
    open_text, credit_text = ("", "")
    try:
        open_text, credit_text = parse_open_result_pdf(session, pdf_url)
    except Exception:
        open_text, credit_text = "", ""

    return {
        "公告日期": item.notice_date.isoformat(),
        "项目名称": derive_project_name_from_title(title),
        "开标记录表": open_text,
        "信用评价分值": credit_text,
        "公告标题": title,
        "公告链接": item.detail_url,
    }


def table_rows(table: BeautifulSoup) -> List[List[str]]:
    rows: List[List[str]] = []
    for tr in table.select("tr"):
        cells = [" ".join(c.get_text(" ", strip=True).split()) for c in tr.select("th,td")]
        if any(cells):
            rows.append(cells)
    return rows


def find_project_name_in_tables(tables: List[List[List[str]]], fallback_title: str) -> str:
    for rows in tables:
        for r in rows:
            if len(r) >= 2 and "招标项目名称" in r[0]:
                return r[1]
    return derive_project_name_from_title(fallback_title)



def is_construction_candidate_item(item: ListItem) -> bool:
    title = derive_project_name_from_title(item.title)
    exclude_keywords = [
        "监理",
        "设计",
        "采购",
        "勘察",
        "咨询",
        "造价",
        "检测",
        "测绘",
        "服务",
        "设备",
        "材料",
        "全过程",
        "代建",
        "运营",
        "维保",
        "高低压配电",
        "弱电智能化",
        "泛光照明",
        "精装修",
        "装修",
        "标识标牌制作",
        "标识标牌",
        "幕墙工程",
        "幕墙",
        "监测",
        "灯光舞台",
        "热水系统",
    ]
    if any(k in title for k in exclude_keywords):
        return False

    # 施工类与工程类一并保留，避免漏采“**小市政工程（三次）**”等无“施工”字样的项目
    include_keywords = [
        "施工",
        "工程",
        "总承包",
        "小市政",
        "市政",
        "机电",
        "变配电",
        "道路",
        "桥梁",
        "管网",
        "迁改",
        "改造",
        "修复",
        "建设",
    ]
    return any(k in title for k in include_keywords)


def parse_candidate_detail(session: requests.Session, item: ListItem) -> Dict[str, Any]:
    html = fetch_html(session, item.detail_url)
    soup = BeautifulSoup(html, "html.parser")
    tables = [table_rows(t) for t in soup.select("table") if table_rows(t)]

    project_name = find_project_name_in_tables(tables, item.title)

    def find_labeled_value(label: str) -> str:
        for rows in tables:
            for r in rows:
                for i, c in enumerate(r[:-1]):
                    if label in c:
                        return r[i + 1]
        return ""

    build_unit = find_labeled_value("招标人")
    agency = find_labeled_value("招标代理机构")
    open_time_raw = find_labeled_value("开标时间")
    open_time = normalize_datetime_str(open_time_raw) if open_time_raw else ""
    public_start_raw = find_labeled_value("公示开始日期")
    public_start = normalize_datetime_str(public_start_raw) if public_start_raw else ""

    candidates: List[Tuple[str, str, str]] = []
    expert_scores: List[str] = []
    rejected: List[str] = []

    for rows in tables:
        header = "|".join(rows[0]) if rows else ""

        if "中标候选人单位名称" in header and "投标价格" in header:
            for r in rows[1:]:
                if len(r) >= 3:
                    rank = r[0].strip()
                    name = r[1].strip()
                    price = r[2].strip()
                    if name:
                        candidates.append((rank, name, price))

        if "单位名称" in header and "专家1" in header:
            for r in rows[1:]:
                if len(r) >= 3:
                    nums = [float(x) for x in r[2:] if re.fullmatch(r"\d+(?:\.\d+)?", x)]
                    avg = f"{sum(nums)/len(nums):.2f}" if nums else ""
                    if avg:
                        expert_scores.append(f"{r[1]}:平均{avg}")

        if "投标文件被否决" in " ".join(sum(rows[:2], [])) and "否决原因" in header and "投标人名称" in header:
            for r in rows[1:]:
                if len(r) >= 3:
                    name = r[1].strip()
                    reason = r[2].strip()
                    if name and reason:
                        rejected.append(f"{name}:{reason}")
        elif "否决原因" in header and "投标人名称" in header:
            # 兼容部分页面未带“投标文件被否决”标题，但表头一致。
            for r in rows[1:]:
                if len(r) >= 3:
                    name = r[1].strip()
                    reason = r[2].strip()
                    if name and reason:
                        rejected.append(f"{name}:{reason}")

    candidate_detail = "；".join([f"{rk}|{nm}|{pc}" for rk, nm, pc in candidates])

    return {
        "公告日期": item.notice_date.isoformat(),
        "项目名称": project_name,
        "中标候选人明细": candidate_detail,
        "建设单位": build_unit,
        "招标代理": agency,
        "开标时间": open_time,
        "公示开始日期": public_start,
        "专家打分情况": "；".join(expert_scores),
        "被否决情况": "；".join(rejected),
        "公告标题": item.title,
        "公告链接": item.detail_url,
    }



def extract_label_value_from_tables(tables: List[List[List[str]]], labels: List[str]) -> str:
    for rows in tables:
        for r in rows:
            for i, c in enumerate(r[:-1]):
                if any(lb in c for lb in labels):
                    return r[i + 1].strip()
    return ""


def parse_amount_to_wanyuan_from_text(raw: str) -> Optional[float]:
    if not raw:
        return None
    m = re.search(r"([0-9][0-9,]*(?:\.[0-9]+)?)\s*(亿元|万元|元)", raw)
    if not m:
        return None
    val = float(m.group(1).replace(",", ""))
    unit = m.group(2)
    if unit == "亿元":
        val *= 10000
    elif unit == "元":
        val /= 10000
    return float(f"{val:.4f}")


def is_land_mining_result_item(item: ListItem) -> bool:
    u = item.detail_url.lower()
    t = item.title
    include = ["成交公告", "成交公示", "成交结果", "结果公告", "结果公示", "挂牌出让结果", "拍卖出让结果", "出让成交公告"]
    exclude = ["预申请", "终止", "预公示", "预公告", "征集", "通知"]
    if any(k in t for k in exclude):
        return False
    if "jyxxtdjg" in u and any(k in t for k in include):
        return True
    return any(k in t for k in include)


def crawl_land_mining_result_items(session: requests.Session, max_pages: int) -> List[ListItem]:
    items: List[ListItem] = []
    for page in range(1, max_pages + 1):
        url = build_list_url(CHANNEL_LAND_MINING, page)
        try:
            html = fetch_html(session, url)
        except requests.RequestException:
            break
        page_items = parse_list_items(html, url)
        if not page_items:
            break
        items.extend([it for it in page_items if is_land_mining_result_item(it)])

    uniq: List[ListItem] = []
    seen = set()
    for it in items:
        if it.detail_url in seen:
            continue
        seen.add(it.detail_url)
        uniq.append(it)
    return uniq


def parse_land_mining_result_detail(session: requests.Session, item: ListItem) -> Dict[str, Any]:
    html = fetch_html(session, item.detail_url)
    soup = BeautifulSoup(html, "html.parser")
    tables = [table_rows(t) for t in soup.select("table") if table_rows(t)]
    article = soup.select_one(".article")
    full_text = " ".join((article.get_text(" ", strip=True) if article else soup.get_text(" ", strip=True)).split())

    def clean_plot_name(raw_title: str) -> str:
        name = derive_project_name_from_title(raw_title)
        for token in [
            "河北雄安新区",
            "雄安新区",
            "国有建设用地使用权出让成交公告",
            "国有建设用地使用权成交公告",
            "国有建设用地使用权出让结果公告",
            "国有建设用地使用权出让成交公示",
            "出让成交公告",
            "成交公告",
            "成交公示",
            "结果公告",
            "结果公示",
            "中标结果公示",
            "中标公示",
        ]:
            name = name.replace(token, "")
        name = re.sub(r"河北?雄安新区", "", name)
        name = re.sub(r"国有建设用地使用权[^，。；; ]*(?:成交公告|成交公示|结果公告|结果公示)", "", name)
        name = re.sub(r"\s+", "", name)
        name = name.strip("-—_，,。；; ")
        if not name:
            m = re.search(r"([A-Z]{2,}[-—]?[0-9]{4}[-—]?[0-9]{2,3})", raw_title)
            if m:
                name = m.group(1) + "宗地"
        return name or derive_project_name_from_title(raw_title)

    def extract_by_header_data(label_keys: List[str]) -> str:
        # 适配“首行表头 + 次行数据”的横表结构
        for rows in tables:
            if len(rows) >= 2 and len(rows[0]) >= 2 and len(rows[1]) >= 2:
                headers = rows[0]
                data = rows[1]
                for i, h in enumerate(headers):
                    if any(k in h for k in label_keys):
                        if i < len(data):
                            v = data[i].strip()
                            if v:
                                return v
        return ""

    def extract_by_kv_rows(label_keys: List[str]) -> str:
        # 适配“键值对行”结构，如 ['成交单位','xxx']
        for rows in tables:
            for r0 in rows:
                if len(r0) >= 2:
                    for i, c in enumerate(r0[:-1]):
                        if any(k in c for k in label_keys):
                            v = r0[i + 1].strip()
                            if v:
                                return v
        return ""

    plot_name = clean_plot_name(item.title)
    parcel_code = extract_by_header_data(["宗地编号", "地块编号", "矿权编号", "标的编号"]) or extract_by_kv_rows(["宗地编号", "地块编号", "矿权编号", "标的编号"])
    if re.search(r"雄安新区|河北雄安新区|国有建设用地使用权", plot_name):
        plot_name = " ".join(str(parcel_code).split()) if parcel_code else ""
        if plot_name and not ("宗地" in plot_name or "地块" in plot_name or "矿权" in plot_name):
            plot_name += "宗地"

    location = extract_by_header_data(["宗地坐落", "宗地位置", "矿区位置", "地块位置"]) or extract_by_kv_rows(["宗地坐落", "宗地位置", "矿区位置", "地块位置"])
    if not location:
        loc_m = re.search(r"(?:宗地|地块|矿区)(?:位置|坐落)[:：]?\s*([^。；\n]+)", full_text)
        if loc_m:
            location = " ".join(loc_m.group(1).split())
    if not location:
        loc2 = re.search(r"(XC\d+开采区块|XACR[-—]?[0-9]{4}[-—]?[0-9]{2,3}宗地|[^，。；\s]+地热采矿权)", plot_name)
        if loc2:
            location = loc2.group(1).replace("地热采矿权", "")
    winner = extract_by_kv_rows(["竞得人", "受让人", "成交单位", "中标单位名称", "中标人"])

    amount_wy: Optional[float] = None
    # 1) 优先取表内“成交价格（万元）”等直给万元数
    raw_wy = extract_by_header_data(["成交价格 （万元）", "成交价（万元）", "成交金额（万元）"])
    if raw_wy:
        m = re.search(r"[0-9][0-9,]*(?:\.[0-9]+)?", raw_wy.replace(" ", ""))
        if m:
            amount_wy = float(m.group(0).replace(",", ""))

    # 2) 再取“成交价格/成交总价”里的小写金额（元）并换算
    if amount_wy is None:
        raw_amount = extract_by_kv_rows(["成交价格", "成交总价", "成交价", "成交金额", "成交价款"])
        src = raw_amount or full_text
        src2 = re.sub(r"(?<=\d)\s+(?=\d)", "", src)
        m_small = re.search(r"小\s*写[^0-9]{0,20}([0-9,]+(?:\.[0-9]+)?)\s*元", src2)
        if m_small:
            amount_wy = float(m_small.group(1).replace(",", "")) / 10000
        else:
            # 3) 兜底：识别单位并换算
            m_unit = re.search(r"([0-9][0-9,]*(?:\.[0-9]+)?)\s*(亿元|万元|元)", src2)
            if m_unit:
                val = float(m_unit.group(1).replace(",", ""))
                unit = m_unit.group(2)
                if unit == "亿元":
                    val *= 10000
                elif unit == "元":
                    val /= 10000
                amount_wy = val

    return {
        "公告日期": item.notice_date.isoformat(),
        "地块名称": plot_name,
        "宗地坐落": location,
        "竞得人/受让人": winner,
        "成交金额（万元）": float(f"{amount_wy:.4f}") if amount_wy is not None else None,
    }


def crawl_list_by_days(session: requests.Session, channel_id: str, days: int, max_pages: int) -> List[ListItem]:
    cutoff = date.today() - timedelta(days=days)
    result: List[ListItem] = []

    for page in range(1, max_pages + 1):
        url = build_list_url(channel_id, page)
        try:
            html = fetch_html(session, url)
        except requests.RequestException:
            # 某些栏目翻页到后段会返回 500，保留已抓结果并结束翻页。
            break
        items = parse_list_items(html, url)
        if not items:
            break

        page_has_new = False
        oldest: Optional[date] = None
        for item in items:
            oldest = item.notice_date if oldest is None else min(oldest, item.notice_date)
            if item.notice_date >= cutoff:
                page_has_new = True
                result.append(item)

        if oldest and oldest < cutoff and not page_has_new:
            break

    uniq: List[ListItem] = []
    seen = set()
    for it in result:
        if it.detail_url in seen:
            continue
        seen.add(it.detail_url)
        uniq.append(it)
    return uniq


def parse_price_to_wanyuan(raw: str) -> Optional[float]:
    if not raw:
        return None
    m = re.search(r"[0-9]+(?:\.[0-9]+)?", raw.replace(",", ""))
    if not m:
        return None
    return float(m.group(0))


def infer_group(company: str) -> str:
    c = company or ""
    if "中铁" in c:
        return "中国中铁"
    if "中建" in c:
        return "中国建筑"
    if "中交" in c:
        return "中国交建"
    if "中冶" in c:
        return "中国中冶"
    if "中电建" in c or "电建" in c:
        return "中国电建"
    if "中能建" in c or "能源建设" in c:
        return "中国能建"
    return ""


def extract_lot_tag(text: str) -> str:
    t = str(text or "")
    m = re.search(r"(标段[一二三四五六七八九十百千万0-9]+)", t)
    if m:
        return m.group(1)
    m2 = re.search(r"([一二三四五六七八九十百千万0-9]+标段)", t)
    if m2:
        x = m2.group(1)
        if x.endswith("标段"):
            return "标段" + x[:-2]
    return ""


def int_to_cn(n: int) -> str:
    mapping = {
        1: "一", 2: "二", 3: "三", 4: "四", 5: "五", 6: "六", 7: "七", 8: "八", 9: "九", 10: "十",
        11: "十一", 12: "十二", 13: "十三", 14: "十四", 15: "十五", 16: "十六", 17: "十七", 18: "十八", 19: "十九", 20: "二十",
    }
    if n in mapping:
        return mapping[n]
    return str(n)


def build_candidate_display_rows(df_candidate: pd.DataFrame) -> pd.DataFrame:
    columns = [
        "序号",
        "项目名称",
        "中标额（万元）",
        "候选排序",
        "中标候选人单位",
        "建设单位",
        "招标代理",
        "开标时间",
        "公示开始日期",
        "其他",
    ]
    out_rows: List[Dict[str, Any]] = []

    rows = list(df_candidate.fillna("").iterrows())

    # 同项目多条时优先从公告标题提取“标段X”；若无则按出现顺序补“标段一/二/...”。
    base_counts: Dict[str, int] = {}
    for _, row in rows:
        base = str(row.get("项目名称", "")).strip()
        if base:
            base_counts[base] = base_counts.get(base, 0) + 1

    seen_no_lot: Dict[str, int] = {}
    total_projects = len(rows)

    for pos, (_, row) in enumerate(rows):
        # 序号倒排：新增项目插入顶部时，既有项目序号保持不变。
        project_no = total_projects - pos
        project_name = str(row.get("项目名称", "")).strip()
        title = str(row.get("公告标题", "")).strip()

        lot = extract_lot_tag(title)
        if project_name and lot and lot not in project_name:
            project_name = f"{project_name}{lot}"
        elif project_name and base_counts.get(project_name, 0) > 1 and "标段" not in project_name:
            seen_no_lot[project_name] = seen_no_lot.get(project_name, 0) + 1
            lot_auto = f"标段{int_to_cn(seen_no_lot[project_name])}"
            project_name = f"{project_name}{lot_auto}"

        build_unit = str(row.get("建设单位", ""))
        agency = str(row.get("招标代理", ""))
        open_time = str(row.get("开标时间", ""))
        public_start = str(row.get("公示开始日期", ""))
        other = str(row.get("被否决情况", ""))

        details = str(row.get("中标候选人明细", "")).strip()
        candidates: List[Tuple[str, str, Optional[float]]] = []
        if details:
            for seg in details.split("；"):
                seg = seg.strip()
                if not seg:
                    continue
                parts = seg.split("|")
                if len(parts) >= 3:
                    rk, nm, pc = parts[0].strip(), parts[1].strip(), parts[2].strip()
                    candidates.append((rk, nm, parse_price_to_wanyuan(pc)))

        if not candidates:
            candidates = [("", "", None)]

        top_amount = candidates[0][2] if candidates and candidates[0][2] is not None else ""

        for i, (rk, nm, _) in enumerate(candidates):
            out_rows.append(
                {
                    "序号": project_no if i == 0 else "",
                    "项目名称": project_name if i == 0 else "",
                    "中标额（万元）": top_amount if i == 0 else "",
                    "候选排序": rk or str(i + 1),
                    "中标候选人单位": nm,
                    "建设单位": build_unit if i == 0 else "",
                    "招标代理": agency if i == 0 else "",
                    "开标时间": open_time if i == 0 else "",
                    "公示开始日期": public_start if i == 0 else "",
                    "其他": other if i == 0 else "",
                }
            )

    if not out_rows:
        return pd.DataFrame(columns=columns)
    return pd.DataFrame(out_rows, columns=columns)


def style_candidate_sheet(ws) -> None:
    title = "雄安新区项目中标统计表"
    max_col = 10

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    t = ws.cell(row=1, column=1, value=title)
    t.font = Font(name="宋体", size=20, bold=True)
    t.alignment = Alignment(horizontal="center", vertical="center")

    header_font = Font(name="宋体", size=14, bold=True)
    cell_font = Font(name="宋体", size=12)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.row_dimensions[1].height = 42
    ws.row_dimensions[2].height = 30

    widths = {
        1: 8,
        2: 34,
        3: 16,
        4: 6,
        5: 28,
        6: 24,
        7: 18,
        8: 14,
        9: 14,
        10: 20,
    }
    for c, w in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w
    # “其他”列保留数据但默认隐藏，避免长文本影响展示。
    ws.column_dimensions[get_column_letter(10)].hidden = True

    max_row = ws.max_row

    for c in range(1, max_col + 1):
        cell = ws.cell(row=2, column=c)
        cell.font = header_font
        cell.alignment = center
        cell.border = border

    for r in range(3, max_row + 1):
        ws.row_dimensions[r].height = 30
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = cell_font
            cell.alignment = center
            cell.border = border

    merge_cols = [1, 2, 3, 6, 7, 8, 9, 10]
    r = 3
    while r <= max_row:
        first_val = ws.cell(row=r, column=1).value
        if first_val in (None, ""):
            r += 1
            continue

        end = r
        while end + 1 <= max_row and ws.cell(row=end + 1, column=1).value in (None, ""):
            end += 1

        if end > r:
            for c in merge_cols:
                ws.merge_cells(start_row=r, start_column=c, end_row=end, end_column=c)

        r = end + 1




def normalize_project_key(name: str) -> str:
    n = (name or "").strip()
    n = re.sub(r"^【[^】]*】", "", n)
    n = n.replace("（", "(").replace("）", ")")
    n = re.sub(r"(中标候选人公示|中标结果公示|中标公示)$", "", n)
    n = re.sub(r"\s+", "", n)
    return n


def normalize_lot_no(raw: str) -> str:
    s = str(raw or "").strip()
    if not s:
        return ""
    if s.isdigit():
        return int_to_cn(int(s))
    mapping = {
        "一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10,
        "十一": 11, "十二": 12, "十三": 13, "十四": 14, "十五": 15, "十六": 16, "十七": 17, "十八": 18, "十九": 19, "二十": 20,
    }
    if s in mapping:
        return int_to_cn(mapping[s])
    return s


def normalize_lot_in_name(name: str) -> str:
    n = str(name or "")
    # 统一“一标段/1标段/标段1”为“标段一/标段一/标段一”
    n = re.sub(
        r"([一二三四五六七八九十百千万0-9]+)标段",
        lambda m: f"标段{normalize_lot_no(m.group(1))}",
        n,
    )
    n = re.sub(
        r"标段([一二三四五六七八九十百千万0-9]+)",
        lambda m: f"标段{normalize_lot_no(m.group(1))}",
        n,
    )
    return n


def extract_normalized_lot_tag(text: str) -> str:
    t = normalize_lot_in_name(str(text or ""))
    m = re.search(r"(标段[一二三四五六七八九十百千万0-9]+)", t)
    return m.group(1) if m else ""


def normalize_project_key_loose(name: str) -> str:
    n = normalize_project_key(name)
    n = normalize_lot_in_name(n)
    # 标题细微差异处理：去掉“(二次)/(三次)”等轮次、常见后缀差异与符号差异
    n = re.sub(r"\((?:第)?[一二三四五六七八九十0-9]+次\)", "", n)
    n = re.sub(r"(项目)?(中标通知书)?$", "", n)
    n = re.sub(r"[·•\-—_]", "", n)
    return n


def parse_excel_date(v: Any) -> Optional[date]:
    if v is None:
        return None
    if isinstance(v, date):
        return v
    s = str(v).strip()
    if not s:
        return None
    m = re.search(r"(20\d{2})-(\d{1,2})-(\d{1,2})", s)
    if not m:
        return None
    y, mo, d = map(int, m.groups())
    try:
        return date(y, mo, d)
    except ValueError:
        return None


def parse_winner_notice_detail(session: requests.Session, detail_url: str, fallback_title: str) -> Tuple[str, List[str]]:
    try:
        html = fetch_html(session, detail_url)
    except Exception:
        return normalize_project_key(fallback_title), []

    soup = BeautifulSoup(html, "html.parser")
    tables = [table_rows(t) for t in soup.select("table") if table_rows(t)]

    project = ""
    winners: List[str] = []

    for rows in tables:
        # project name
        for r0 in rows:
            for i, c in enumerate(r0[:-1]):
                if "项目名称" in c and not project:
                    project = r0[i + 1]

        # winner table
        header = rows[0]
        h_join = "|".join(header)
        if "中标单位名称" in h_join:
            idx = next((i for i, h in enumerate(header) if "中标单位名称" in h), -1)
            if idx != -1:
                for rr in rows[1:]:
                    if idx < len(rr):
                        raw = rr[idx].strip()
                        if raw:
                            parts = [x.strip() for x in re.split(r"[，,、;；]+", raw) if x.strip()]
                            winners.extend(parts if parts else [raw])

    # de-dup
    uniq = []
    seen = set()
    for w in winners:
        if w not in seen:
            seen.add(w)
            uniq.append(w)

    base_name = project or fallback_title
    base_name = normalize_lot_in_name(base_name)
    lot_from_title = extract_normalized_lot_tag(fallback_title)
    lot_from_name = extract_normalized_lot_tag(base_name)
    if lot_from_title and not lot_from_name:
        base_name = f"{base_name}{lot_from_title}"
    return normalize_project_key(base_name), uniq


def build_winner_notices(session: requests.Session, max_pages: int) -> List[WinnerNotice]:
    out: List[WinnerNotice] = []
    for page in range(1, max_pages + 1):
        url = build_list_url(CHANNEL_WIN_NOTICE, page)
        try:
            html = fetch_html(session, url)
        except requests.RequestException:
            break

        items = parse_list_items(html, url)
        if not items:
            break

        for it in items:
            key, winners = parse_winner_notice_detail(session, it.detail_url, it.title)
            if key and winners:
                out.append(
                    WinnerNotice(
                        notice_date=it.notice_date,
                        project_key=key,
                        project_loose_key=normalize_project_key_loose(key),
                        project_title=it.title,
                        winners=winners,
                    )
                )
    return out


def unit_match_winner(unit: str, winners: List[str]) -> bool:
    u = (unit or "").replace("（", "(").replace("）", ")").strip()
    if not u:
        return False
    for w in winners:
        ww = w.replace("（", "(").replace("）", ")").strip()
        if not ww:
            continue
        if ww in u or u in ww:
            return True
    return False


def project_similarity_score(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    if a in b or b in a:
        return 0.95
    return SequenceMatcher(None, a, b).ratio()


def find_winners_for_project(
    project_name: str,
    project_public_start: Optional[date],
    winner_notices: List[WinnerNotice],
) -> List[str]:
    strict_key = normalize_project_key(project_name)
    loose_key = normalize_project_key_loose(project_name)
    lot_key = extract_normalized_lot_tag(project_name)
    if not strict_key:
        return []

    # 1) 严格匹配优先
    strict_hits = [x for x in winner_notices if x.project_key == strict_key]
    if lot_key:
        strict_hits = [x for x in strict_hits if extract_normalized_lot_tag(x.project_key) in {"", lot_key}]
    if strict_hits:
        strict_hits.sort(key=lambda x: x.notice_date, reverse=True)
        return strict_hits[0].winners

    # 2) 宽松包含匹配
    contain_hits = [
        x
        for x in winner_notices
        if loose_key and x.project_loose_key and (loose_key in x.project_loose_key or x.project_loose_key in loose_key)
    ]
    if lot_key:
        lot_hits = [x for x in contain_hits if extract_normalized_lot_tag(x.project_loose_key) == lot_key]
        if lot_hits:
            contain_hits = lot_hits
    if contain_hits:
        if project_public_start:
            contain_hits.sort(
                key=lambda x: (
                    0 if x.notice_date >= project_public_start else 1,
                    abs((x.notice_date - project_public_start).days),
                )
            )
        else:
            contain_hits.sort(key=lambda x: x.notice_date, reverse=True)
        return contain_hits[0].winners

    # 3) 相似度匹配 + 日期窗口
    candidates: List[Tuple[float, int, WinnerNotice]] = []
    for x in winner_notices:
        x_lot = extract_normalized_lot_tag(x.project_loose_key)
        if lot_key and x_lot and x_lot != lot_key:
            continue
        sc = project_similarity_score(loose_key, x.project_loose_key)
        if sc < 0.70:
            continue
        if project_public_start:
            # 中标公示通常晚于候选人公示，允许少量站点日期差异（提前2天到滞后180天）
            day_delta = (x.notice_date - project_public_start).days
            if day_delta < -2 or day_delta > 180:
                continue
            penalty = 0 if day_delta >= 0 else 2
            distance = abs(day_delta) + penalty
        else:
            distance = 999
        candidates.append((sc, distance, x))

    if not candidates:
        return []

    candidates.sort(key=lambda t: (-t[0], t[1], -t[2].notice_date.toordinal()))
    return candidates[0][2].winners


def highlight_verified_winners(candidate_file: Path, winner_notices: List[WinnerNotice]) -> Dict[str, int]:
    wb = load_workbook(candidate_file)
    ws = wb["中标候选人"]

    yellow = PatternFill(fill_type="solid", fgColor="FFFF00")
    clear = PatternFill(fill_type=None)

    # clear old fills in candidate-unit column E
    for r in range(3, ws.max_row + 1):
        ws.cell(r, 5).fill = clear

    project_blocks = 0
    matched_projects = 0
    colored_rows = 0

    r = 3
    while r <= ws.max_row:
        seq = ws.cell(r, 1).value
        if seq in (None, ""):
            r += 1
            continue

        project_blocks += 1
        pname = str(ws.cell(r, 2).value or "").strip()

        end = r
        while end + 1 <= ws.max_row and ws.cell(end + 1, 1).value in (None, ""):
            end += 1

        public_start = parse_excel_date(ws.cell(r, 9).value)
        winners = find_winners_for_project(pname, public_start, winner_notices)
        if winners:
            matched_projects += 1
            for rr in range(r, end + 1):
                unit = str(ws.cell(rr, 5).value or "").strip()
                if unit_match_winner(unit, winners):
                    ws.cell(rr, 5).fill = yellow
                    colored_rows += 1

        r = end + 1

    wb.save(candidate_file)
    return {
        "project_blocks": project_blocks,
        "matched_projects": matched_projects,
        "colored_rows": colored_rows,
    }




def parse_number_text(raw: str) -> str:
    txt = str(raw or "").replace(",", "")
    m = re.search(r"-?\d+(?:\.\d+)?", txt)
    return m.group(0) if m else ""


def is_green_color(color) -> bool:
    if not color:
        return False

    if color.type == "rgb" and color.rgb:
        rgb = color.rgb.upper()
        if len(rgb) == 8:
            rgb = rgb[2:]
        if rgb in {"00FF00", "92D050", "00B050", "70AD47", "C6EFCE", "A9D08E"}:
            return True
        if re.fullmatch(r"[0-9A-F]{6}", rgb):
            r0 = int(rgb[0:2], 16)
            g0 = int(rgb[2:4], 16)
            b0 = int(rgb[4:6], 16)
            return g0 >= 120 and g0 > r0 + 20 and g0 > b0 + 20

    if color.type == "indexed" and color.indexed is not None:
        return int(color.indexed) in {3, 10, 17, 50}

    if color.type == "theme" and color.theme is not None:
        return int(color.theme) in {4, 5}

    return False


def is_green_fill(fill: PatternFill) -> bool:
    if not fill or fill.patternType != "solid":
        return False
    return is_green_color(fill.fgColor)


def is_green_marked_cell(cell) -> bool:
    if is_green_fill(cell.fill):
        return True
    try:
        if is_green_color(cell.font.color):
            return True
    except Exception:
        pass
    return False


def extract_green_projects(candidate_file: Path) -> List[str]:
    wb = load_workbook(candidate_file)
    ws = wb["中标候选人"]

    picked: List[str] = []
    seen = set()

    r = 3
    while r <= ws.max_row:
        seq = ws.cell(r, 1).value
        if seq in (None, ""):
            r += 1
            continue

        pname = str(ws.cell(r, 2).value or "").strip()
        if not pname:
            r += 1
            continue

        end = r
        while end + 1 <= ws.max_row and ws.cell(end + 1, 1).value in (None, ""):
            end += 1

        marked = False
        for rr in range(r, end + 1):
            if any(is_green_marked_cell(ws.cell(rr, c)) for c in range(1, 11)):
                marked = True
                break

        if marked:
            k = normalize_project_key(pname)
            if k and k not in seen:
                seen.add(k)
                picked.append(pname)

        r = end + 1

    return picked


def sanitize_sheet_name(name: str, fallback: str) -> str:
    n = re.sub(r"[\\/*?:\[\]]", "_", (name or "").strip())
    n = re.sub(r"\s+", " ", n)
    n = n[:31].strip()
    return n or fallback


def find_col_idx(headers: List[str], keys: List[str]) -> int:
    for i, h in enumerate(headers):
        hh = str(h or "").replace(" ", "")
        if any(k in hh for k in keys):
            return i
    return -1


def parse_eval_rows_from_candidate_detail(session: requests.Session, item: ListItem) -> Tuple[str, List[Dict[str, str]]]:
    html = fetch_html(session, item.detail_url)
    soup = BeautifulSoup(html, "html.parser")
    tables = [table_rows(t) for t in soup.select("table") if table_rows(t)]

    project_name = find_project_name_in_tables(tables, item.title)
    rows_by_unit: Dict[str, Dict[str, str]] = {}
    order_units: List[str] = []

    def ensure_unit(unit: str) -> Dict[str, str]:
        u = " ".join((unit or "").split())
        if u not in rows_by_unit:
            rows_by_unit[u] = {
                "单位": u,
                "专家一": "",
                "专家二": "",
                "专家三": "",
                "专家四": "",
                "专家五": "",
                "技术标得分": "",
                "报价金额": "",
            }
        return rows_by_unit[u]

    def set_if_empty(d: Dict[str, str], key: str, val: str) -> None:
        if val and not d.get(key):
            d[key] = val

    def set_price(d: Dict[str, str], val: str) -> None:
        if val:
            d["报价金额"] = val

    for rows in tables:
        if not rows:
            continue

        headers = rows[0]
        unit_idx = find_col_idx(headers, ["单位名称", "投标人名称", "中标候选人单位名称", "中标候选人名称", "单位"])
        if unit_idx == -1:
            continue

        rank_idx = find_col_idx(headers, ["排序", "排名", "名次", "候选人顺序"])
        price_idx = find_col_idx(headers, ["投标价格", "投标报价", "报价金额", "报价", "投标总价"])
        tech_idx = find_col_idx(headers, ["技术标得分", "技术得分", "技术评分", "技术部分得分", "技术分"])

        expert_idx: Dict[str, int] = {}
        for i, h in enumerate(headers):
            hh = str(h or "").replace(" ", "")
            m = re.search(r"专家([一二三四五12345])", hh)
            if not m:
                continue
            k = m.group(1)
            mapped = {
                "1": "专家一",
                "2": "专家二",
                "3": "专家三",
                "4": "专家四",
                "5": "专家五",
                "一": "专家一",
                "二": "专家二",
                "三": "专家三",
                "四": "专家四",
                "五": "专家五",
            }.get(k)
            if mapped:
                expert_idx[mapped] = i

        if not expert_idx and tech_idx == -1 and price_idx == -1:
            continue

        table_ranked_units: List[Tuple[int, str]] = []

        for rr in rows[1:]:
            if unit_idx >= len(rr):
                continue
            unit = str(rr[unit_idx]).strip()
            if not unit or unit in {"单位名称", "投标人名称", "中标候选人单位名称"}:
                continue

            d = ensure_unit(unit)

            if price_idx != -1 and price_idx < len(rr):
                set_price(d, parse_number_text(rr[price_idx]))

            if tech_idx != -1 and tech_idx < len(rr):
                set_if_empty(d, "技术标得分", parse_number_text(rr[tech_idx]))

            for ek, ei in expert_idx.items():
                if ei < len(rr):
                    set_if_empty(d, ek, parse_number_text(rr[ei]))

            if rank_idx != -1 and rank_idx < len(rr):
                rank_txt = str(rr[rank_idx]).strip()
                m_rank = re.search(r"\d+", rank_txt)
                if m_rank:
                    table_ranked_units.append((int(m_rank.group(0)), d["单位"]))

        for _, unit in sorted(table_ranked_units, key=lambda x: x[0]):
            if unit not in order_units:
                order_units.append(unit)

    if not rows_by_unit:
        return project_name, []

    for unit, d in rows_by_unit.items():
        if not d["技术标得分"]:
            vals: List[float] = []
            for key in ["专家一", "专家二", "专家三", "专家四", "专家五"]:
                v = d.get(key, "")
                if re.fullmatch(r"-?\d+(?:\.\d+)?", v):
                    vals.append(float(v))
            if vals:
                d["技术标得分"] = f"{sum(vals) / len(vals):.2f}"
        if unit not in order_units:
            order_units.append(unit)

    out_rows: List[Dict[str, str]] = []
    for i, unit in enumerate(order_units, start=1):
        d = rows_by_unit[unit]
        out_rows.append(
            {
                "序号": str(i),
                "单位": d["单位"],
                "专家一": d["专家一"],
                "专家二": d["专家二"],
                "专家三": d["专家三"],
                "专家四": d["专家四"],
                "专家五": d["专家五"],
                "技术标得分": d["技术标得分"],
                "报价金额": d["报价金额"],
            }
        )

    return project_name, out_rows


def style_eval_sheet(ws, project_name: str, eval_rows: List[Dict[str, str]]) -> None:
    title = f"{project_name}标评标记录"

    ws.merge_cells("A1:I1")
    ws["A1"] = title
    ws["A1"].font = Font(name="宋体", size=20, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A2:A3")
    ws.merge_cells("B2:B3")
    ws.merge_cells("C2:G2")
    ws.merge_cells("H2:H3")
    ws.merge_cells("I2:I3")

    ws["A2"] = "序号"
    ws["B2"] = "单位"
    ws["C2"] = "技术标评分"
    ws["H2"] = "技术标得分"
    ws["I2"] = "报价金额"

    ws["C3"] = "专家一"
    ws["D3"] = "专家二"
    ws["E3"] = "专家三"
    ws["F3"] = "专家四"
    ws["G3"] = "专家五"

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["C"].width = 11
    ws.column_dimensions["D"].width = 11
    ws.column_dimensions["E"].width = 11
    ws.column_dimensions["F"].width = 11
    ws.column_dimensions["G"].width = 11
    ws.column_dimensions["H"].width = 12
    ws.column_dimensions["I"].width = 12

    ws.row_dimensions[1].height = 42
    ws.row_dimensions[2].height = 30
    ws.row_dimensions[3].height = 30

    row_start = 4
    row_count = max(len(eval_rows), 6)

    for i in range(row_count):
        row_no = row_start + i
        src = eval_rows[i] if i < len(eval_rows) else {}
        ws.cell(row_no, 1, src.get("序号", str(i + 1) if i < len(eval_rows) else ""))
        ws.cell(row_no, 2, src.get("单位", ""))
        ws.cell(row_no, 3, src.get("专家一", ""))
        ws.cell(row_no, 4, src.get("专家二", ""))
        ws.cell(row_no, 5, src.get("专家三", ""))
        ws.cell(row_no, 6, src.get("专家四", ""))
        ws.cell(row_no, 7, src.get("专家五", ""))
        ws.cell(row_no, 8, src.get("技术标得分", ""))
        ws.cell(row_no, 9, src.get("报价金额", ""))

    head_font = Font(name="宋体", size=14, bold=True)
    body_font = Font(name="宋体", size=12)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for r in range(2, row_start + row_count):
        for c in range(1, 10):
            cell = ws.cell(r, c)
            cell.border = border
            cell.alignment = center
            cell.font = head_font if r <= 3 else body_font


def find_candidate_item_by_project(target_project: str, items: List[ListItem]) -> Optional[ListItem]:
    target_key = normalize_project_key(target_project)
    if not target_key:
        return None

    exact: ListItem = None
    fuzzy: ListItem = None

    for it in items:
        k = normalize_project_key(derive_project_name_from_title(it.title))
        if not k:
            continue
        if k == target_key:
            exact = it
            break
        if target_key in k or k in target_key:
            fuzzy = fuzzy or it

    return exact or fuzzy


def build_eval_sheets_from_green_marks(session: requests.Session, candidate_file: Path, max_pages: int) -> Dict[str, Any]:
    if not candidate_file.exists():
        raise FileNotFoundError(f"未找到中标候选人文件: {candidate_file}")

    green_projects = extract_green_projects(candidate_file)
    if not green_projects:
        raise RuntimeError("未识别到绿色标注项目。请在‘中标候选人’sheet对应项目首行标绿色后再执行。")

    candidate_start_date = date(2025, 1, 1)
    candidate_days = max((date.today() - candidate_start_date).days, 0)
    items = crawl_list_by_days(session, CHANNEL_CANDIDATE, days=candidate_days, max_pages=max_pages)
    items = [it for it in items if is_construction_candidate_item(it)]

    wb = load_workbook(candidate_file)

    generated = 0
    no_match: List[str] = []
    empty_rows: List[str] = []

    for project in green_projects:
        it = find_candidate_item_by_project(project, items)
        if not it:
            no_match.append(project)
            continue

        parsed_project_name, eval_rows = parse_eval_rows_from_candidate_detail(session, it)
        sheet_name = sanitize_sheet_name(parsed_project_name or project, f"标评标记录{generated + 1}")

        if sheet_name in wb.sheetnames:
            del wb[sheet_name]
        ws = wb.create_sheet(sheet_name)
        style_eval_sheet(ws, parsed_project_name or project, eval_rows)

        generated += 1
        if not eval_rows:
            empty_rows.append(project)

    wb.save(candidate_file)

    return {
        "green_projects": len(green_projects),
        "generated_sheets": generated,
        "no_match_projects": no_match,
        "empty_projects": empty_rows,
    }


def write_excel(df_candidate: pd.DataFrame, output_path: Path) -> List[Path]:
    output_dir = output_path if output_path.suffix == "" else output_path.parent
    output_dir.mkdir(parents=True, exist_ok=True)

    candidate_out = build_candidate_display_rows(df_candidate)
    candidate_out = candidate_out[
        ["序号", "项目名称", "中标额（万元）", "候选排序", "中标候选人单位", "建设单位", "招标代理", "开标时间", "公示开始日期", "其他"]
    ].rename(columns={"候选排序": ""})

    candidate_file = output_dir / "中标候选人.xlsx"
    with pd.ExcelWriter(candidate_file, engine="openpyxl") as writer:
        candidate_out.to_excel(writer, index=False, sheet_name="中标候选人", startrow=1)
        ws = writer.book["中标候选人"]
        style_candidate_sheet(ws)

    return [candidate_file]


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="雄安新区中标候选人采集并导出Excel")
    parser.add_argument("--output", default="outputs", help="Excel 输出目录")
    parser.add_argument("--max-pages-1y", type=int, default=200, help="中标候选人最大翻页数")
    parser.add_argument("--max-pages-win", type=int, default=200, help="中标公示核验最大翻页数")
    parser.add_argument("--build-eval-from-green", action="store_true", help="读取中标候选人文件中的绿色项目并生成标评标记录sheet")
    parser.add_argument("--candidate-file", default="outputs/中标候选人.xlsx", help="中标候选人文件路径（用于读取绿色项目并写入新sheet）")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    output_path = Path(args.output)
    fetched_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    session = requests.Session()

    if args.build_eval_from_green:
        candidate_file = Path(args.candidate_file)
        stats = build_eval_sheets_from_green_marks(session, candidate_file, max_pages=args.max_pages_1y)
        print(f"标绿项目: {stats['green_projects']}，生成sheet: {stats['generated_sheets']}")
        if stats["no_match_projects"]:
            print("未匹配到中标候选人公示的项目:")
            for name in stats["no_match_projects"]:
                print(f" - {name}")
        if stats["empty_projects"]:
            print("以下项目未提取到标评标明细（保留空模板）:")
            for name in stats["empty_projects"]:
                print(f" - {name}")
        print(f"输出文件: {candidate_file.resolve()}")
        return

    candidate_start_date = date(2025, 1, 1)
    candidate_days = max((date.today() - candidate_start_date).days, 0)
    candidate_items = crawl_list_by_days(session, CHANNEL_CANDIDATE, days=candidate_days, max_pages=args.max_pages_1y)

    candidate_rows = []
    construction_count = 0
    for item in candidate_items:
        if not is_construction_candidate_item(item):
            continue
        construction_count += 1
        try:
            row = parse_candidate_detail(session, item)
            row["抓取时间"] = fetched_at
            candidate_rows.append(row)
        except Exception as exc:
            candidate_rows.append(
                {
                    "公告日期": item.notice_date.isoformat(),
                    "项目名称": "",
                    "中标候选人明细": "",
                    "建设单位": "",
                    "招标代理": "",
                    "开标时间": "",
                    "公示开始日期": "",
                    "专家打分情况": "",
                    "被否决情况": "",
                    "公告标题": item.title,
                    "公告链接": item.detail_url,
                    "抓取时间": fetched_at,
                    "错误": str(exc),
                }
            )

    if not candidate_rows:
        raise RuntimeError(
            "未抓取到可导出的中标候选人数据（可能网络/DNS异常或筛选条件导致为空），本次未更新输出文件。"
            f" 列表抓取: {len(candidate_items)} 条，工程类过滤后: {construction_count} 条。"
        )

    df_candidate = pd.DataFrame(candidate_rows)
    files = write_excel(df_candidate, output_path)

    candidate_file = files[0]
    winner_notices = build_winner_notices(session, max_pages=args.max_pages_win)
    verify_stats = highlight_verified_winners(candidate_file, winner_notices)

    print("完成，已输出:")
    for fp in files:
        print(f" - {fp.resolve()}")
    print(f"中标候选人 自2025-01-01: {len(df_candidate)} 条")
    print(f"中标公示核验项目: {len(winner_notices)}")
    print(f"候选人项目块: {verify_stats['project_blocks']}，匹配核验: {verify_stats['matched_projects']}，标黄行: {verify_stats['colored_rows']}")


if __name__ == "__main__":
    main()
