#!/usr/bin/env python3
import argparse
import re
import time
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side

import main as m


def parse_number(raw: str) -> Optional[float]:
    s = str(raw or "").replace(",", "")
    mt = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(mt.group(0)) if mt else None


def sanitize_filename(name: str) -> str:
    n = re.sub(r'[\\/*?:"<>|]', "_", name).strip()
    return re.sub(r"\s+", " ", n)


def project_name_from_title(title: str) -> str:
    n = m.derive_project_name_from_title(title)
    n = re.sub(r"中标候选人公示$", "", n).strip()
    return n or title


def find_col_idx(headers: List[str], keys: List[str]) -> int:
    for i, h in enumerate(headers):
        hh = str(h or "").replace(" ", "")
        if any(k in hh for k in keys):
            return i
    return -1


CN_NUM = {1: "一", 2: "二", 3: "三", 4: "四", 5: "五", 6: "六", 7: "七", 8: "八", 9: "九"}


def expert_header_name(i: int) -> str:
    return f"专家{CN_NUM.get(i, str(i))}"


def unit_variants(name: str) -> List[str]:
    src = str(name or "").strip()
    if not src:
        return []
    parts = [x.strip() for x in re.split(r"[，,、;；]", src) if x.strip()]
    vars0 = [src] + parts

    def norm(x: str) -> str:
        return re.sub(r"[，,、;；()（）\s]", "", x)

    out: List[str] = []
    seen = set()
    for v in vars0:
        nv = norm(v)
        if nv and nv not in seen:
            seen.add(nv)
            out.append(nv)
    return out


def match_existing_unit(name: str, existing: List[str]) -> Optional[str]:
    for u in existing:
        if m.unit_match_winner(name, [u]) or m.unit_match_winner(u, [name]):
            return u
    return None


def resolve_unit_value(unit: str, mp: Dict[str, object]) -> Optional[object]:
    if unit in mp:
        return mp[unit]

    uv = unit_variants(unit)
    if not uv:
        return None

    u_full = uv[0]
    u_parts = set(uv[1:]) if len(uv) > 1 else set()

    for k, v in mp.items():
        kv = unit_variants(k)
        if not kv:
            continue

        k_full = kv[0]
        k_parts = set(kv[1:]) if len(kv) > 1 else set()

        # 精确匹配：全称一致 / 联合体分项集合一致 / 有共同分项
        if u_full == k_full:
            return v
        if u_parts and k_parts and u_parts == k_parts:
            return v
        if u_parts and k_parts and (u_parts & k_parts):
            return v

    return None


def build_rank_price_from_candidate_tables(tables: List[List[List[str]]]) -> Tuple[List[str], Dict[str, str]]:
    rank_rows: List[List[str]] = []
    for rows in tables:
        if not rows:
            continue
        h = "|".join(rows[0])
        if "中标候选人单位名称" in h and ("投标价格" in h or "投标报价" in h):
            rank_rows = rows
            break
    if not rank_rows:
        return [], {}

    headers = rank_rows[0]
    unit_idx = find_col_idx(headers, ["中标候选人单位名称"])
    rank_idx = find_col_idx(headers, ["排序", "排名", "名次", "候选人顺序"])
    price_idx = find_col_idx(headers, ["投标价格", "投标报价", "报价金额", "报价"])

    ranked: List[Tuple[int, str]] = []
    price_map: Dict[str, str] = {}

    for rr in rank_rows[1:]:
        if unit_idx == -1 or unit_idx >= len(rr):
            continue
        unit = str(rr[unit_idx]).strip()
        if not unit:
            continue

        rank_val = 999
        if rank_idx != -1 and rank_idx < len(rr):
            mm = re.search(r"\d+", str(rr[rank_idx]))
            if mm:
                rank_val = int(mm.group(0))

        if price_idx != -1 and price_idx < len(rr):
            pv = parse_number(rr[price_idx])
            if pv is not None:
                price_map[unit] = f"{pv:.4f}"

        ranked.append((rank_val, unit))

    ranked_units = [u for _, u in sorted(ranked, key=lambda x: x[0])]
    return ranked_units, price_map


def parse_expert_tables(tables: List[List[List[str]]]) -> List[Dict[str, object]]:
    out: List[Dict[str, object]] = []
    for rows in tables:
        if not rows:
            continue
        headers = rows[0]
        unit_idx = find_col_idx(headers, ["单位名称", "投标人名称", "中标候选人单位名称", "中标候选人名称"])
        if unit_idx == -1:
            continue

        expert_idx: List[int] = []
        for i, h in enumerate(headers):
            hh = str(h or "").replace(" ", "")
            if re.search(r"专家[1-9一二三四五六七八九]", hh):
                expert_idx.append(i)

        if len(expert_idx) < 3:
            continue

        vals: List[float] = []
        for rr in rows[1:]:
            for ei in expert_idx:
                if ei < len(rr):
                    v = parse_number(rr[ei])
                    if v is not None:
                        vals.append(v)

        if not vals:
            continue

        avg = sum(vals) / len(vals)
        out.append({"rows": rows, "unit_idx": unit_idx, "expert_idx": expert_idx, "avg": avg})
    return out


def pick_tech_table(tables: List[List[List[str]]]) -> Optional[Dict[str, object]]:
    cands = parse_expert_tables(tables)
    if not cands:
        return None
    return sorted(cands, key=lambda x: x["avg"], reverse=True)[0]


def pick_business_table(tables: List[List[List[str]]]) -> Optional[Dict[str, object]]:
    cands = parse_expert_tables(tables)
    if not cands:
        return None

    # 商务/信用评分通常显著低于技术评分，优先选低分专家表。
    low = [x for x in cands if float(x["avg"]) <= 20]
    if low:
        return sorted(low, key=lambda x: abs(float(x["avg"]) - 5.0))[0]

    mid = [x for x in cands if float(x["avg"]) < 50]
    if mid:
        return sorted(mid, key=lambda x: float(x["avg"]))[0]

    return None


def score_map_from_expert_table(tbl: Optional[Dict[str, object]]) -> Dict[str, List[float]]:
    out: Dict[str, List[float]] = {}
    if not tbl:
        return out

    rows = tbl["rows"]
    unit_idx = int(tbl["unit_idx"])
    expert_idx: List[int] = [int(x) for x in tbl["expert_idx"]]

    for rr in rows[1:]:
        if unit_idx >= len(rr):
            continue
        unit = str(rr[unit_idx]).strip()
        if not unit:
            continue
        vals: List[float] = []
        for ei in expert_idx:
            if ei < len(rr):
                v = parse_number(rr[ei])
                if v is not None:
                    vals.append(v)
        if vals:
            out[unit] = vals
    return out


def parse_other_public_expert_text(soup: BeautifulSoup, kind: str) -> List[Tuple[str, List[float]]]:
    article = soup.select_one(".article")
    text = article.get_text("\n", strip=True) if article else soup.get_text("\n", strip=True)
    text = text.replace("\u3000", " ")

    if kind == "技术":
        sec = re.search(r"未入围[^\n]{0,25}技术标评分情况", text)
    elif kind == "商务":
        sec = re.search(r"未入围[^\n]{0,25}商务标评分情况", text)
    else:
        sec = re.search(r"未入围[^\n]{0,25}信用评分情况", text)

    if not sec:
        return []

    start_pos = sec.start()
    end_pos = min(len(text), start_pos + 12000)

    # 截断到下一个评分章节（兼容“2、/（2）”两种编号风格）。
    next_pats = [
        r"未入围[^\n]{0,25}技术标评分情况",
        r"未入围[^\n]{0,25}商务标评分情况",
        r"未入围[^\n]{0,25}信用评分情况",
        r"附件[:：]",
    ]
    for pat in next_pats:
        mm = re.search(pat, text[sec.end():])
        if mm:
            cand = sec.end() + mm.start()
            if cand > start_pos and cand < end_pos:
                # 不把自己章节作为结束位
                if not re.search(pat, sec.group(0)):
                    end_pos = cand

    block = text[start_pos:end_pos]
    lines = [ln.strip() for ln in block.splitlines() if ln.strip()]

    def is_unit_line(ln: str) -> bool:
        if ln.startswith("专家"):
            return False
        if "评分情况" in ln or "推荐理由" in ln:
            return False
        if ln.startswith("（") or ln.startswith("("):
            return False
        body = ln.rstrip("：:")
        if len(body) < 4:
            return False
        keys = ["公司", "集团", "联合体", "局", "建设", "工程", "有限"]
        return any(k in body for k in keys)

    expert_item = re.compile(r"专家\s*([1-9])\s*[:：]\s*([0-9]+(?:\.[0-9]+)?)")

    out: List[Tuple[str, List[float]]] = []
    cur_unit = ""
    cur_scores: Dict[int, float] = {}

    def flush_current() -> None:
        nonlocal cur_unit, cur_scores
        if cur_unit and cur_scores:
            vals = [cur_scores[k] for k in sorted(cur_scores.keys())]
            out.append((cur_unit, vals))
        cur_unit = ""
        cur_scores = {}

    for ln in lines:
        ln = re.sub(r"^[0-9]+[、.．]\s*", "", ln)

        if is_unit_line(ln):
            flush_current()
            cur_unit = re.sub(r"\s+", "", ln.rstrip("：:").strip())
            continue

        if not cur_unit:
            continue

        for mm in expert_item.finditer(ln):
            k = int(mm.group(1))
            v = parse_number(mm.group(2))
            if v is not None:
                cur_scores[k] = v

    flush_current()
    return out


def parse_quote_score_map(tables: List[List[List[str]]]) -> Dict[str, str]:
    mp: Dict[str, str] = {}
    for rows in tables:
        if not rows:
            continue
        h = rows[0]
        hjoin = "|".join(h)
        if "报价得分" not in hjoin:
            continue

        unit_idx = find_col_idx(h, ["单位名称", "中标候选人单位名称", "投标人名称", "单位"])
        score_idx = find_col_idx(h, ["报价得分", "投标报价得分", "价格得分"])
        if unit_idx == -1 or score_idx == -1:
            continue

        for rr in rows[1:]:
            if unit_idx >= len(rr) or score_idx >= len(rr):
                continue
            u = str(rr[unit_idx]).strip()
            s = parse_number(rr[score_idx])
            if u and s is not None:
                mp[u] = f"{s:.2f}"
        if mp:
            break

    return mp


def parse_open_result_price_map(session: requests.Session, project_name: str, open_items: List[m.ListItem]) -> Dict[str, str]:
    target = m.normalize_project_key(project_name)
    picked = None
    for it in open_items:
        k = m.normalize_project_key(m.derive_project_name_from_title(it.title))
        if not k:
            continue
        if k == target:
            picked = it
            break
        if target in k or k in target:
            picked = picked or it

    if not picked:
        return {}

    try:
        detail = m.parse_open_result_detail(session, picked)
    except Exception:
        return {}

    open_text = str(detail.get("开标记录表", ""))
    mp: Dict[str, str] = {}
    for seg in open_text.split("；"):
        seg = seg.strip()
        if not seg or ":" not in seg:
            continue
        name, price = seg.split(":", 1)
        p = parse_number(price)
        if name.strip() and p is not None:
            mp[name.strip()] = f"{p:.4f}"
    return mp


def normalize_price_wanyuan(open_price: str, fallback_price: str) -> str:
    pv = parse_number(open_price)
    if pv is None:
        return ""

    fb = parse_number(fallback_price)

    if pv >= 1e7:
        pv = pv / 10000.0
    elif fb is not None and pv > 0 and fb > 0:
        if abs(pv - fb) / fb > 100 and abs(pv / 10000.0 - fb) / fb < 0.2:
            pv = pv / 10000.0

    return f"{pv:.4f}"


def best_price_for_unit(unit: str, open_map: Dict[str, str], fallback_map: Dict[str, str]) -> str:
    fb = fallback_map.get(unit, "")
    ov = resolve_unit_value(unit, open_map)
    if isinstance(ov, str):
        norm = normalize_price_wanyuan(ov, fb)
        if norm:
            return norm
    return fb


def crawl_with_retry(session: requests.Session, channel_id: str, days: int, max_pages: int, retries: int = 5, sleep_sec: int = 5) -> List[m.ListItem]:
    last_err = None
    for i in range(retries):
        try:
            items = m.crawl_list_by_days(session, channel_id, days=days, max_pages=max_pages)
            if items:
                return items
        except Exception as exc:
            last_err = exc
        if i < retries - 1:
            time.sleep(sleep_sec)
    if last_err:
        raise last_err
    return []


def style_sheet(ws, project_name: str, rows: List[Dict[str, object]]) -> None:
    max_experts = 5
    for r in rows:
        max_experts = max(max_experts, len(r.get("experts", [])))

    tech_col = 3 + max_experts
    biz_col = tech_col + 1
    quote_col = biz_col + 1
    price_col = quote_col + 1
    last_col = price_col

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws["A1"] = f"{project_name}标评标记录"
    ws["A1"].font = Font(name="宋体", size=20, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A2:A3")
    ws.merge_cells("B2:B3")
    ws.merge_cells(start_row=2, start_column=3, end_row=2, end_column=2 + max_experts)
    ws.merge_cells(start_row=2, start_column=tech_col, end_row=3, end_column=tech_col)
    ws.merge_cells(start_row=2, start_column=biz_col, end_row=3, end_column=biz_col)
    ws.merge_cells(start_row=2, start_column=quote_col, end_row=3, end_column=quote_col)
    ws.merge_cells(start_row=2, start_column=price_col, end_row=3, end_column=price_col)

    ws["A2"] = "序号"
    ws["B2"] = "单位"
    ws["C2"] = "技术标评分"
    ws.cell(2, tech_col, "技术标得分")
    ws.cell(2, biz_col, "商务标评分")
    ws.cell(2, quote_col, "报价得分")
    ws.cell(2, price_col, "报价金额")

    for i in range(1, max_experts + 1):
        ws.cell(3, 2 + i, expert_header_name(i))

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 36
    for c in range(3, 3 + max_experts):
        ws.column_dimensions[m.get_column_letter(c)].width = 11
    ws.column_dimensions[m.get_column_letter(tech_col)].width = 12
    ws.column_dimensions[m.get_column_letter(biz_col)].width = 12
    ws.column_dimensions[m.get_column_letter(quote_col)].width = 12
    ws.column_dimensions[m.get_column_letter(price_col)].width = 14

    ws.row_dimensions[1].height = 42
    ws.row_dimensions[2].height = 30
    ws.row_dimensions[3].height = 30

    row_count = max(len(rows), 6)
    for i in range(row_count):
        rr = 4 + i
        src = rows[i] if i < len(rows) else {}
        ws.cell(rr, 1, src.get("序号", ""))
        ws.cell(rr, 2, src.get("单位", ""))

        experts: List[float] = src.get("experts", [])
        for i_exp in range(max_experts):
            c = 3 + i_exp
            if i_exp < len(experts):
                ws.cell(rr, c, f"{experts[i_exp]:.2f}")
            else:
                ws.cell(rr, c, "")

        ws.cell(rr, tech_col, src.get("技术标得分", ""))
        ws.cell(rr, biz_col, src.get("商务标评分", ""))
        ws.cell(rr, quote_col, src.get("报价得分", ""))
        ws.cell(rr, price_col, src.get("报价金额", ""))

    head_font = Font(name="宋体", size=14, bold=True)
    body_font = Font(name="宋体", size=12)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for rr in range(2, 4 + row_count):
        for c in range(1, last_col + 1):
            cell = ws.cell(rr, c)
            cell.border = border
            cell.alignment = center
            cell.font = head_font if rr <= 3 else body_font


def build_rows_for_candidate_item(session: requests.Session, item: m.ListItem, open_items: List[m.ListItem]) -> Tuple[str, List[Dict[str, object]]]:
    html = m.fetch_html(session, item.detail_url)
    soup = BeautifulSoup(html, "html.parser")
    tables = [m.table_rows(t) for t in soup.select("table") if m.table_rows(t)]

    project_name = project_name_from_title(item.title)

    ranked_units, cand_price_map = build_rank_price_from_candidate_tables(tables)
    tech_table = pick_tech_table(tables)
    biz_table = pick_business_table(tables)

    if not ranked_units or not tech_table:
        return project_name, []

    open_price_map = parse_open_result_price_map(session, project_name, open_items)

    unit_tech = score_map_from_expert_table(tech_table)
    unit_biz = score_map_from_expert_table(biz_table)

    extra_tech = dict(parse_other_public_expert_text(soup, "技术"))
    extra_biz = dict(parse_other_public_expert_text(soup, "商务"))
    extra_credit = dict(parse_other_public_expert_text(soup, "信用"))
    for k, v in extra_credit.items():
        if k not in extra_biz:
            extra_biz[k] = v

    quote_map = parse_quote_score_map(tables)

    unit_tech_order = list(unit_tech.keys())

    out_rows: List[Dict[str, object]] = []
    seq = 1
    used_units: List[str] = []

    def get_tech_vals(u: str) -> List[float]:
        v = resolve_unit_value(u, unit_tech)
        if isinstance(v, list):
            return v
        v2 = resolve_unit_value(u, extra_tech)
        if isinstance(v2, list):
            return v2
        return []

    def get_biz_avg(u: str) -> str:
        v = resolve_unit_value(u, unit_biz)
        if not isinstance(v, list):
            v = resolve_unit_value(u, extra_biz)
        if isinstance(v, list) and v:
            return f"{sum(v)/len(v):.2f}"
        return ""

    def get_quote_score(u: str) -> str:
        v = resolve_unit_value(u, quote_map)
        if isinstance(v, str):
            return v
        return ""

    # 1) 入围（候选）投标人
    for unit in ranked_units:
        vals = get_tech_vals(unit)
        if not vals:
            continue
        avg = sum(vals) / len(vals)
        out_rows.append(
            {
                "序号": str(seq),
                "单位": unit,
                "experts": vals,
                "技术标得分": f"{avg:.2f}",
                "商务标评分": get_biz_avg(unit),
                "报价得分": get_quote_score(unit),
                "报价金额": best_price_for_unit(unit, open_price_map, cand_price_map),
            }
        )
        used_units.append(unit)
        seq += 1

    # 2) 技术评分表其余投标人
    for unit in unit_tech_order:
        if match_existing_unit(unit, used_units):
            continue
        vals = unit_tech[unit]
        avg = sum(vals) / len(vals)
        out_rows.append(
            {
                "序号": str(seq),
                "单位": unit,
                "experts": vals,
                "技术标得分": f"{avg:.2f}",
                "商务标评分": get_biz_avg(unit),
                "报价得分": get_quote_score(unit),
                "报价金额": best_price_for_unit(unit, open_price_map, cand_price_map),
            }
        )
        used_units.append(unit)
        seq += 1

    # 3) 其他公示内容中的未入围技术评分
    for unit, vals in extra_tech.items():
        if match_existing_unit(unit, used_units):
            continue
        avg = sum(vals) / len(vals)
        out_rows.append(
            {
                "序号": str(seq),
                "单位": unit,
                "experts": vals,
                "技术标得分": f"{avg:.2f}",
                "商务标评分": get_biz_avg(unit),
                "报价得分": get_quote_score(unit),
                "报价金额": best_price_for_unit(unit, open_price_map, cand_price_map),
            }
        )
        used_units.append(unit)
        seq += 1

    return project_name, out_rows


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="按序号导出标评标记录（含商务标评分、报价得分、报价金额）")
    p.add_argument("--seq", required=True, help="序号列表，如 11,12,13,14")
    p.add_argument("--max-pages-cand", type=int, default=260, help="中标候选人列表最大翻页数")
    p.add_argument("--max-pages-open", type=int, default=260, help="开标结果列表最大翻页数")
    p.add_argument("--out-dir", default="outputs/标评标记录", help="输出目录")
    return p


def main() -> None:
    args = build_parser().parse_args()
    seqs = [int(x.strip()) for x in args.seq.split(",") if x.strip()]
    if not seqs:
        raise ValueError("--seq 不能为空")

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    session = requests.Session()
    start = m.date(2025, 1, 1)
    days = max((m.date.today() - start).days, 0)
    cand_items = crawl_with_retry(session, m.CHANNEL_CANDIDATE, days=days, max_pages=args.max_pages_cand)
    cand_items = [it for it in cand_items if m.is_construction_candidate_item(it)]
    open_items = crawl_with_retry(session, m.CHANNEL_OPEN_RESULT, days=days, max_pages=args.max_pages_open)

    if not cand_items:
        raise RuntimeError("未抓到中标候选人列表，请检查网络")

    for seq in seqs:
        if seq < 1 or seq > len(cand_items):
            print(f"SKIP 序号超范围: {seq} (最大 {len(cand_items)})")
            continue

        it = cand_items[seq - 1]
        try:
            project_name, rows = build_rows_for_candidate_item(session, it, open_items)
            if not rows:
                print(f"WARN 序号{seq} 未提取到评分数据: {project_name}")
                continue

            filename = sanitize_filename(project_name) + ".xlsx"
            fp = out_dir / filename

            wb = Workbook()
            wb.remove(wb.active)
            ws = wb.create_sheet("标评标记录")
            style_sheet(ws, project_name, rows)
            wb.save(fp)

            print(f"OK 序号{seq} -> {fp.resolve()} 行数={len(rows)}")
        except Exception as exc:
            print(f"ERROR 序号{seq} 处理失败: {exc}")
            continue


if __name__ == "__main__":
    main()
