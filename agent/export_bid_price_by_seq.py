#!/usr/bin/env python3
import argparse
import re
from dataclasses import dataclass
from datetime import date, datetime
from difflib import SequenceMatcher
from io import BytesIO
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from pypdf import PdfReader

BASE = "https://www.xaprtc.com"
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )
}
CHANNEL_OPEN_RESULT = "424"

CREDIT_CATEGORY_NAMES = ("房建市政交通类", "水利和生态治理类", "园林绿化类")
CATEGORY_ALIAS = {
    "市政房建": "房建市政交通类",
    "房建市政交通": "房建市政交通类",
    "水利": "水利和生态治理类",
    "水利和生态治理": "水利和生态治理类",
    "绿化": "园林绿化类",
    "园林绿化": "园林绿化类",
}


@dataclass
class ListItem:
    notice_date: date
    title: str
    detail_url: str


@dataclass
class SeqProject:
    project_name: str
    public_start: Optional[date]


def fetch_html(session: requests.Session, url: str, timeout: int = 15) -> str:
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
    y, mo, d = map(int, m.groups())
    return date(y, mo, d)


def parse_list_items(html: str, page_url: str) -> List[ListItem]:
    soup = BeautifulSoup(html, "html.parser")
    out: List[ListItem] = []
    for li in soup.select("ul.sx-lieul > li"):
        a = li.select_one("a[href*='.jhtml']")
        if not a:
            continue
        href = a.get("href", "").strip()
        if not href:
            continue
        d = parse_date(" ".join(li.get_text(" ", strip=True).split()))
        if not d:
            continue
        title = " ".join(a.get_text(" ", strip=True).split())
        out.append(ListItem(notice_date=d, title=title, detail_url=urljoin(page_url, href)))
    return out


def crawl_open_items(session: requests.Session, max_pages: int) -> List[ListItem]:
    items: List[ListItem] = []
    for page in range(1, max_pages + 1):
        url = build_list_url(CHANNEL_OPEN_RESULT, page)
        try:
            html = fetch_html(session, url)
            cur = parse_list_items(html, url)
        except requests.RequestException:
            # 站点偶发 500 或网络抖动时，保留已抓取结果并停止翻页。
            break
        if not cur:
            break
        items.extend(cur)
    return items


def normalize_project_name(name: str) -> str:
    n = str(name or "").strip()
    n = n.replace("（", "(").replace("）", ")")
    n = re.sub(r"^【[^】]*】", "", n)
    n = re.sub(r"(中标候选人公示|中标结果公示|中标公示|开标记录表|开标结果)$", "", n)
    n = re.sub(r"\((?:第)?[一二三四五六七八九十0-9]+次\)", "", n)
    n = re.sub(r"\s+", "", n)
    return n


def clean_project_title(name: str) -> str:
    n = str(name or "").strip()
    n = re.sub(r"(开标记录表|开标结果)$", "", n).strip()
    return n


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


def is_open_item_allowed(target_project: str, item_title: str) -> bool:
    t = str(item_title or "")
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
        "全过程",
        "代建",
        "运营",
        "维保",
    ]
    if any(k in t for k in exclude_keywords):
        return False

    # 目标为施工/总承包时，只接受同类型开标项目，避免串到监理类。
    tp = str(target_project or "")
    if any(k in tp for k in ["施工", "总承包"]):
        if not any(k in t for k in ["施工", "总承包", "工程"]):
            return False
    return True


def find_best_open_item(project_name: str, open_items: List[ListItem], public_start: Optional[date]) -> Optional[ListItem]:
    target = normalize_project_name(project_name)
    lot = extract_lot_tag(project_name)

    best: Optional[ListItem] = None
    best_score = -1.0
    for it in open_items:
        if not is_open_item_allowed(project_name, it.title):
            continue
        name = normalize_project_name(it.title)
        if not name:
            continue
        if name == target:
            return it

        score = -1
        if target in name or name in target:
            score = 90
        else:
            # 粗粒度相似：公共子串长度
            common = 0
            for k in range(min(len(target), len(name)), 3, -1):
                found = False
                for i in range(0, len(target) - k + 1):
                    if target[i : i + k] in name:
                        common = k
                        found = True
                        break
                if found:
                    break
            if common >= 8:
                score = 70 + min(common, 20)

        if score >= 0 and lot:
            lot2 = extract_lot_tag(it.title)
            if lot2 and lot2 != lot:
                score -= 20

        if score < 0:
            continue

        if public_start:
            # 候选人公示与开标结果一般在相近时间，超出窗口则视为误匹配。
            day_delta = (it.notice_date - public_start).days
            if day_delta < -180 or day_delta > 30:
                continue
            score -= abs(day_delta) * 0.3

        if score > best_score:
            best_score = score
            best = it
    return best if best_score >= 70 else None


def extract_number_text(raw: str) -> str:
    s = str(raw or "").replace(",", "").strip()
    s = re.sub(r"(\d)\s*\.\s*(\d)", r"\1.\2", s)
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return m.group(0) if m else ""


def project_similarity(a: str, b: str) -> float:
    aa = normalize_project_name(a)
    bb = normalize_project_name(b)
    if not aa or not bb:
        return 0.0
    if aa == bb:
        return 1.0
    if aa in bb or bb in aa:
        return 0.95
    return SequenceMatcher(None, aa, bb).ratio()


def parse_seq_list(parts: List[str]) -> List[int]:
    out: List[int] = []
    for part in parts:
        out.extend(int(x) for x in re.split(r"[,\s]+", str(part).strip()) if x)
    return out


def is_valid_unit(name: str) -> bool:
    u = str(name or "").strip()
    if not u:
        return False
    if u in {"合格", "不合格", "是", "否", "满足", "不满足"}:
        return False
    if re.fullmatch(r"\d+", u):
        return False
    return any(k in u for k in ["公司", "集团", "局", "联合体", "建设", "工程"])


def parse_table_rows(table: BeautifulSoup) -> List[List[str]]:
    rows: List[List[str]] = []
    for tr in table.select("tr"):
        row = [" ".join(c.get_text(" ", strip=True).split()) for c in tr.select("th,td")]
        if any(row):
            rows.append(row)
    return rows


def extract_attachment_url(soup: BeautifulSoup, page_url: str) -> str:
    for a in soup.select("a[href]"):
        href = a.get("href", "").strip()
        text = a.get_text(" ", strip=True)
        if not href:
            continue
        if "upload!download.do" in href or "开标" in text or "记录表" in text:
            return urljoin(page_url, href)
    return ""


def parse_from_detail_tables(session: requests.Session, item: ListItem) -> Tuple[str, List[Tuple[str, str]]]:
    html = fetch_html(session, item.detail_url)
    soup = BeautifulSoup(html, "html.parser")

    title_node = soup.select_one(".notice-p")
    project_name = " ".join(title_node.get_text(" ", strip=True).split()) if title_node else item.title
    project_name = clean_project_title(project_name)

    out: List[Tuple[str, str]] = []
    for tb in soup.select("table"):
        rows = parse_table_rows(tb)
        if not rows:
            continue
        headers = [str(x or "").replace(" ", "") for x in rows[0]]
        h = "|".join(headers)
        if not any(k in h for k in ["投标报价", "投标价格", "报价金额", "报价"]):
            continue

        unit_idx = next((i for i, c in enumerate(headers) if any(k in c for k in ["单位名称", "投标人名称", "企业名称", "投标单位名称", "单位"])), -1)
        price_idx = next((i for i, c in enumerate(headers) if any(k in c for k in ["投标报价", "投标价格", "报价金额", "报价"])), -1)
        if unit_idx == -1 or price_idx == -1:
            continue

        for rr in rows[1:]:
            if unit_idx >= len(rr) or price_idx >= len(rr):
                continue
            unit = str(rr[unit_idx] or "").strip()
            price = extract_number_text(rr[price_idx])
            if not is_valid_unit(unit) or not price:
                continue
            try:
                if float(price) < 10000:
                    continue
            except ValueError:
                continue
            out.append((unit, price))

        if out:
            break

    return project_name, dedup_rows(out)


def parse_from_pdf(session: requests.Session, item: ListItem) -> List[Tuple[str, str]]:
    html = fetch_html(session, item.detail_url)
    soup = BeautifulSoup(html, "html.parser")
    pdf_url = extract_attachment_url(soup, item.detail_url)
    if not pdf_url:
        return []

    resp = session.get(pdf_url, headers=HEADERS, timeout=45)
    resp.raise_for_status()
    text = "\n".join((p.extract_text() or "") for p in PdfReader(BytesIO(resp.content)).pages)
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

    start = -1
    for i, ln in enumerate(lines):
        if "投标单位名称" in ln and "投标报价" in " ".join(lines[i : i + 8]):
            start = i
            break
    if start == -1:
        return []

    out: List[Tuple[str, str]] = []
    i = start + 1
    while i < len(lines):
        if "信用分" in lines[i] or "信用评价" in lines[i]:
            break
        if not re.fullmatch(r"\d+", lines[i]):
            i += 1
            continue

        i += 1
        parts: List[str] = []
        while i < len(lines):
            cur = lines[i]
            if cur in {"已递交", "未递交", "是", "否", "满足", "不满足", "合格", "不合格"}:
                break
            if re.fullmatch(r"\d+", cur):
                break
            if re.fullmatch(r"[0-9A-Z]{18}", cur):
                break
            if re.fullmatch(r"[0-9]+(?:\.[0-9]+)?", cur):
                break
            parts.append(cur)
            i += 1

        unit = "".join(parts).strip()
        if not is_valid_unit(unit):
            continue

        price = ""
        scan = i
        for _ in range(10):
            if scan >= len(lines):
                break
            cand = extract_number_text(lines[scan])
            if cand:
                try:
                    if float(cand) >= 10000:
                        price = cand
                        i = scan + 1
                        break
                except ValueError:
                    pass
            scan += 1

        if unit and price:
            out.append((unit, price))

    return dedup_rows(out)


def dedup_rows(rows: List[Tuple[str, str]]) -> List[Tuple[str, str]]:
    uniq: List[Tuple[str, str]] = []
    seen = set()
    for u, p in rows:
        k = (u, p)
        if k in seen:
            continue
        seen.add(k)
        uniq.append((u, p))
    return uniq


def parse_bid_rows(session: requests.Session, item: ListItem) -> Tuple[str, List[Tuple[str, str]]]:
    project, rows = parse_from_detail_tables(session, item)
    if rows:
        return clean_project_title(project), rows
    return clean_project_title(project), parse_from_pdf(session, item)


def parse_sheet_date(v) -> Optional[date]:
    if v in (None, ""):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v).strip()
    m = re.search(r"(20\d{2})-(\d{1,2})-(\d{1,2})", s)
    if not m:
        return None
    y, mo, d = map(int, m.groups())
    try:
        return date(y, mo, d)
    except ValueError:
        return None


def parse_seq_project_map(candidate_file: Path) -> Dict[int, SeqProject]:
    if not candidate_file.exists():
        raise FileNotFoundError(f"未找到中标候选人文件: {candidate_file}")
    wb = load_workbook(candidate_file, data_only=True)
    if "中标候选人" not in wb.sheetnames:
        raise RuntimeError(f"文件缺少sheet: 中标候选人 ({candidate_file})")

    ws = wb["中标候选人"]
    out: Dict[int, SeqProject] = {}
    for r in range(3, ws.max_row + 1):
        seq_v = ws.cell(r, 1).value
        project_v = ws.cell(r, 2).value
        if seq_v in (None, "") or not str(project_v or "").strip():
            continue
        mm = re.search(r"\d+", str(seq_v))
        if not mm:
            continue
        seq = int(mm.group(0))
        if seq not in out:
            out[seq] = SeqProject(
                project_name=str(project_v).strip(),
                public_start=parse_sheet_date(ws.cell(r, 9).value),
            )
    return out


def style_sheet(ws, project_name: str, rows: List[Dict[str, str]]) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
    ws["A1"] = f"{project_name}报价采集表"
    ws["A1"].font = Font(name="宋体", size=20, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws["A2"] = "序号"
    ws["B2"] = "单位名称"
    ws["C2"] = "投标报价"
    ws["D2"] = "信用分"

    ws.column_dimensions["A"].width = 9
    ws.column_dimensions["B"].width = 52
    ws.column_dimensions["C"].width = 28
    ws.column_dimensions["D"].width = 20

    ws.row_dimensions[1].height = 68
    ws.row_dimensions[2].height = 34

    row_count = max(len(rows), 1)
    for i in range(row_count):
        rr = 3 + i
        src = rows[i] if i < len(rows) else {}
        ws.cell(rr, 1, src.get("序号", ""))
        ws.cell(rr, 2, src.get("单位名称", ""))
        ws.cell(rr, 3, src.get("投标报价", ""))
        ws.cell(rr, 4, src.get("信用分", ""))
        ws.row_dimensions[rr].height = 30

    head_font = Font(name="宋体", size=14, bold=True)
    body_font = Font(name="宋体", size=12)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_wrap = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for rr in range(2, 3 + row_count):
        for c in range(1, 5):
            cell = ws.cell(rr, c)
            cell.border = border
            if rr >= 3 and c == 2:
                cell.alignment = left_wrap
            else:
                cell.alignment = center
            cell.font = head_font if rr == 2 else body_font

    # 物理删除 E 及后续列，保证文件中仅保留 A:D 四列。
    if ws.max_column > 4:
        ws.delete_cols(5, ws.max_column - 4)

    # 删除数据区末尾全空行（保留至少一行数据区）
    min_data_row = 3
    min_keep_row = 3
    r = ws.max_row
    while r > min_keep_row:
        if all((ws.cell(r, c).value in (None, "")) for c in range(1, 5)):
            ws.delete_rows(r, 1)
        r -= 1

    # 打印区域仅限 A:D。
    ws.print_area = "A1:D{}".format(max(3, ws.max_row))


def sanitize_filename(name: str) -> str:
    n = re.sub(r'[\\/*?:"<>|]', "_", str(name or "").strip())
    return re.sub(r"\s+", " ", n)


def normalize_unit_name(name: str) -> str:
    n = str(name or "").strip()
    n = n.replace("（", "(").replace("）", ")")
    n = re.sub(r"[，,、；;]", "", n)
    n = re.sub(r"\s+", "", n)
    return n


def split_union_units(unit_name: str) -> List[str]:
    raw = str(unit_name or "").strip()
    if not raw:
        return []
    parts = [x.strip() for x in re.split(r"[；;,，、]", raw) if x.strip()]
    return parts if parts else [raw]


def infer_credit_category(project_name: str) -> str:
    t = str(project_name or "")
    water_keys = ("水利", "河道", "泵站", "防洪", "引调水", "生态治理", "水生态", "水环境")
    garden_keys = ("园林", "绿化", "景观", "公园", "绿地", "苗圃")
    if any(k in t for k in water_keys):
        return "水利和生态治理类"
    if any(k in t for k in garden_keys):
        return "园林绿化类"
    return "房建市政交通类"


def pick_latest_credit_file(credit_dir: Path, category: str) -> Optional[Path]:
    cands = sorted(credit_dir.glob(f"{category}_*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
    return cands[0] if cands else None


def load_credit_map(file_path: Path) -> Dict[str, str]:
    wb = load_workbook(file_path, data_only=True)
    ws = wb.active
    out: Dict[str, str] = {}
    for r in range(3, ws.max_row + 1):
        name = str(ws.cell(r, 2).value or "").strip()
        score = str(ws.cell(r, 4).value or "").strip()
        if not name or not score:
            continue
        out[normalize_unit_name(name)] = score
    return out


def map_credit_scores(unit_name: str, credit_map: Dict[str, str]) -> str:
    values: List[str] = []
    for part in split_union_units(unit_name):
        key = normalize_unit_name(part)
        v = credit_map.get(key, "")
        if not v:
            # 容错：包含匹配（避免名称中括号/后缀差异导致漏匹配）
            for k2, score in credit_map.items():
                if key and (key in k2 or k2 in key):
                    v = score
                    break
        values.append(v)
    # 保留联合体位置，缺失项为空字符串，最后按分号拼接。
    return ";".join(values).strip(";")


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="按序号导出报价采集表（采集投标报价+信用分）")
    p.add_argument("--seq", required=True, nargs="+", help="中标候选人表内序号，支持空格或逗号分隔")
    p.add_argument("--max-pages-open", type=int, default=260, help="开标结果列表最大翻页数")
    p.add_argument("--out-dir", default="outputs/报价采集表", help="输出目录")
    p.add_argument("--candidate-file", default="outputs/中标候选人.xlsx", help="中标候选人文件")
    p.add_argument("--credit-dir", default="outputs/信用评价", help="信用评价目录")
    p.add_argument(
        "--category",
        default="auto",
        choices=["auto", "市政房建", "水利", "绿化"],
        help="专业分类。auto=按项目名自动判断；其余为人工指定。",
    )
    return p


def main() -> None:
    args = build_parser().parse_args()
    seqs = parse_seq_list(args.seq)
    if not seqs:
        raise ValueError("--seq 不能为空")

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    seq_project_map = parse_seq_project_map(Path(args.candidate_file))
    credit_dir = Path(args.credit_dir)

    credit_maps: Dict[str, Dict[str, str]] = {}
    for cat in CREDIT_CATEGORY_NAMES:
        fp = pick_latest_credit_file(credit_dir, cat)
        if not fp:
            print(f"WARN 未找到信用评价文件: {cat}")
            credit_maps[cat] = {}
            continue
        try:
            credit_maps[cat] = load_credit_map(fp)
            print(f"INFO 信用评价: {cat} -> {fp.name} ({len(credit_maps[cat])}条)")
        except Exception as exc:
            print(f"WARN 信用评价加载失败 {cat}: {exc}")
            credit_maps[cat] = {}

    session = requests.Session()
    open_items = crawl_open_items(session, args.max_pages_open)
    if not open_items:
        raise RuntimeError("未抓到开标结果列表，请检查网络后重试。")

    updated = 0
    for seq in seqs:
        seq_info = seq_project_map.get(seq)
        if not seq_info or not seq_info.project_name:
            print(f"SKIP 未在中标候选人表中找到序号: {seq}")
            continue
        project = seq_info.project_name

        item = find_best_open_item(project, open_items, seq_info.public_start)
        if not item:
            print(f"SKIP 序号{seq} 未匹配到开标结果项目: {project}")
            continue

        try:
            parsed_project, pairs = parse_bid_rows(session, item)
            sim = project_similarity(project, parsed_project or item.title)
            if sim < 0.72:
                raise RuntimeError(
                    f"疑似项目错配：候选人项目[{project}] vs 开标项目[{parsed_project or item.title}] 相似度={sim:.2f}"
                )

            # 文件名与项目标题统一使用中标候选人表的项目名，避免被网页标题带偏。
            project_name = project
            if args.category == "auto":
                category = infer_credit_category(project_name)
            else:
                category = CATEGORY_ALIAS[args.category]
            c_map = credit_maps.get(category, {})
            rows = []
            for i, (u, p) in enumerate(pairs):
                rows.append(
                    {
                        "序号": str(i + 1),
                        "单位名称": u,
                        "投标报价": p,
                        "信用分": map_credit_scores(u, c_map),
                    }
                )

            prefix = f"{seq:03d}_"
            for old_fp in out_dir.glob(f"{prefix}*.xlsx"):
                try:
                    old_fp.unlink()
                except Exception:
                    pass

            base = sanitize_filename(project_name)
            for old_fp in out_dir.glob(f"*_{base}.xlsx"):
                try:
                    old_fp.unlink()
                except Exception:
                    pass

            fp = out_dir / f"{prefix}{base}.xlsx"
            wb = Workbook()
            wb.remove(wb.active)
            ws = wb.create_sheet("报价采集表")
            style_sheet(ws, project_name, rows)
            wb.save(fp)
            updated += 1
            print(
                f"OK 序号{seq} -> {fp.resolve()} 行数={len(rows)} 专业={category} "
                f"报价=网页 信用分=本地 匹配开标标题={item.title}"
            )
        except Exception as exc:
            print(f"ERROR 序号{seq} 处理失败: {exc}")

    if updated == 0:
        print("本次未更新任何文件。")
        return
    print(f"完成，更新文件数: {updated}")


if __name__ == "__main__":
    main()
