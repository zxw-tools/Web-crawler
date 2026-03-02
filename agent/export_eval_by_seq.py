#!/usr/bin/env python3
import argparse
import re
import time
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, Side

import main as m


def parse_number(raw: str) -> Optional[float]:
    s = str(raw or "").replace(",", "")
    mt = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(mt.group(0)) if mt else None


def extract_number_text(raw: str) -> str:
    s = str(raw or "").replace(",", "").strip()
    s = re.sub(r"(\d)\s*\.\s*(\d)", r"\1.\2", s)
    mt = re.search(r"-?\d+(?:\.\d+)?", s)
    return mt.group(0) if mt else ""


def normalize_credit_numbers(raw: str) -> List[str]:
    s = str(raw or "")
    s = re.sub(r"(\d)\s*\.\s*(\d)", r"\1.\2", s)
    nums = re.findall(r"-?\d+(?:\.\d+)?", s)
    if not nums:
        return []

    vals: List[float] = []
    for n in nums:
        nv = n.replace(".", "").replace("-", "")
        if len(nv) >= 8:
            continue
        try:
            fv = float(n)
        except ValueError:
            continue
        if fv <= 0:
            continue
        vals.append(fv)

    if not vals:
        return []

    # 信用分评价分数在该站点通常是约 100~200，优先保留该区间，过滤代码碎片数字。
    main_vals = [v for v in vals if 100 <= v <= 200]
    picked = main_vals if main_vals else [v for v in vals if 80 <= v <= 200]
    if not picked:
        return []

    return [f"{v:.1f}" for v in picked]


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


def normalize_unit_token(name: str) -> str:
    s = str(name or "").strip()
    s = s.replace("（", "(").replace("）", ")")
    s = re.sub(r"(联合体牵头人|联合体成员|联合体)", "", s)
    s = re.sub(r"[()（）\s]", "", s)
    return s


def split_unit_parts(name: str) -> List[str]:
    parts = [x.strip() for x in re.split(r"[；;，,、]", str(name or "")) if x.strip()]
    if not parts:
        return []
    out: List[str] = []
    seen = set()
    for p in parts:
        np = normalize_unit_token(p)
        if np and np not in seen:
            seen.add(np)
            out.append(np)
    return out


def resolve_open_map_value(unit: str, mp: Dict[str, str]) -> str:
    if not unit or not mp:
        return ""

    target_parts = split_unit_parts(unit)
    target_full = normalize_unit_token(unit)
    if not target_parts and not target_full:
        return ""

    best_score = -1
    best_val = ""
    for k, v in mp.items():
        k_parts = split_unit_parts(k)
        k_full = normalize_unit_token(k)
        if not k_parts and not k_full:
            continue

        score = -1
        # 1) 完全一致（优先）
        if target_full and k_full and target_full == k_full:
            score = 100
        elif target_parts and k_parts and set(target_parts) == set(k_parts):
            score = 98
        # 2) 联合体模糊匹配：仅允许联合体对联合体，避免错匹配到单体数据
        elif len(target_parts) >= 2 and len(k_parts) >= 2:
            matched = 0
            for tp in target_parts:
                if any(tp in kp or kp in tp for kp in k_parts):
                    matched += 1
            if matched == len(target_parts) == len(k_parts):
                score = 96
            elif matched >= 2 and matched >= min(len(target_parts), len(k_parts)):
                score = 90
        # 3) 单体的包含匹配（中建X局/中建X局集团有限公司）
        elif len(target_parts) <= 1 and len(k_parts) <= 1 and target_full and k_full and (
            target_full in k_full or k_full in target_full
        ):
            score = 92

        if score > best_score:
            best_score = score
            best_val = v

    return best_val if best_score >= 0 else ""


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
            pv = extract_number_text(rr[price_idx])
            if pv:
                price_map[unit] = pv

        ranked.append((rank_val, unit))

    ranked_units = [u for _, u in sorted(ranked, key=lambda x: x[0])]
    return ranked_units, price_map


def parse_expert_tables(tables: List[List[List[str]]]) -> List[Dict[str, object]]:
    out: List[Dict[str, object]] = []
    for rows in tables:
        if not rows:
            continue
        headers = rows[0]
        hjoin = "|".join(headers).replace(" ", "")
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
        out.append({"rows": rows, "unit_idx": unit_idx, "expert_idx": expert_idx, "avg": avg, "header": hjoin})
    return out


def pick_tech_table(tables: List[List[List[str]]]) -> Optional[Dict[str, object]]:
    cands = parse_expert_tables(tables)
    if not cands:
        return None
    return sorted(cands, key=lambda x: x["avg"], reverse=True)[0]


def pick_credit_table(tables: List[List[List[str]]]) -> Optional[Dict[str, object]]:
    cands = parse_expert_tables(tables)
    if not cands:
        return None

    credit_like = [x for x in cands if "信用" in str(x.get("header", ""))]
    if credit_like:
        return sorted(credit_like, key=lambda x: float(x["avg"]))[0]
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


def parse_open_result_maps(
    session: requests.Session, project_name: str, open_items: List[m.ListItem]
) -> Tuple[Dict[str, str], Dict[str, str], List[str]]:
    target = m.normalize_project_key(project_name)
    target_loose = m.normalize_project_key_loose(project_name)
    target_lot = m.extract_lot_tag(project_name)
    picked = None
    best_score = -1
    for it in open_items:
        k = m.normalize_project_key(m.derive_project_name_from_title(it.title))
        k_loose = m.normalize_project_key_loose(m.derive_project_name_from_title(it.title))
        if not k:
            continue
        if k == target:
            picked = it
            best_score = 100
            break
        score = -1
        if target_loose and k_loose:
            if target_loose == k_loose:
                score = 98
            elif target_loose in k_loose or k_loose in target_loose:
                score = 92
        if score >= 0 and target_lot:
            k_lot = m.extract_lot_tag(m.derive_project_name_from_title(it.title))
            if k_lot and k_lot != target_lot:
                score -= 20
        if score > best_score:
            best_score = score
            picked = it

    if not picked:
        return {}, {}, []

    try:
        detail = m.parse_open_result_detail(session, picked)
    except Exception:
        return {}, {}, []

    open_text = str(detail.get("开标记录表", ""))
    credit_text = str(detail.get("信用评价分值", ""))
    price_map: Dict[str, str] = {}
    credit_map: Dict[str, str] = {}
    credit_ordered: List[str] = []

    for seg in open_text.split("；"):
        seg = seg.strip()
        if not seg or ":" not in seg:
            continue
        name, price = seg.split(":", 1)
        p = extract_number_text(price)
        if name.strip() and p:
            price_map[name.strip()] = p

    for seg in credit_text.split("；"):
        seg = seg.strip()
        if not seg or ":" not in seg:
            continue
        name, score = seg.split(":", 1)
        clean_nums = normalize_credit_numbers(score)
        if name.strip() and clean_nums:
            joined = ";".join(clean_nums)
            credit_map[name.strip()] = joined
            credit_ordered.append(joined)

    return price_map, credit_map, credit_ordered


def best_price_for_unit(unit: str, open_map: Dict[str, str], fallback_map: Dict[str, str]) -> str:
    fb = fallback_map.get(unit, "")
    ov = resolve_open_map_value(unit, open_map)
    if ov:
        return ov
    return fb


def parse_rejected_units(soup: BeautifulSoup) -> List[str]:
    article = soup.select_one(".article")
    text = article.get_text("\n", strip=True) if article else soup.get_text("\n", strip=True)
    text = text.replace("\u3000", " ")
    text = re.sub(r"\s+", " ", text)

    m_rej = re.search(r"投标文件被否决的投标人名称[及和]*原因[:：]\s*(.+)", text)
    if not m_rej:
        m_rej = re.search(r"被否决投标人[名称]*[:：]\s*(.+)", text)
    if not m_rej:
        return []

    block = m_rej.group(1)
    block = re.split(r"(?:公示期|异议受理|联系方式|监督部门|以上内容|特此公示)", block)[0]
    segs = [x.strip() for x in re.split(r"[；;。]\s*", block) if x.strip()]

    out: List[str] = []
    seen = set()
    for seg in segs:
        left = seg.split(":", 1)[0].split("：", 1)[0].strip()
        if not left:
            continue
        # 一个分句可能包含多家单位
        units = [u.strip() for u in re.split(r"[、，,]", left) if u.strip()]
        for u in units:
            if len(u) < 3:
                continue
            if not any(k in u for k in ["公司", "集团", "局", "建设", "工程", "联合体"]):
                continue
            if u not in seen:
                seen.add(u)
                out.append(u)
    return out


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

    last_col = 2 + max_experts

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws["A1"] = f"{project_name}技术评分表"
    ws["A1"].font = Font(name="宋体", size=20, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A2:A3")
    ws.merge_cells("B2:B3")
    ws.merge_cells(start_row=2, start_column=3, end_row=2, end_column=2 + max_experts)

    ws["A2"] = "序号"
    ws["B2"] = "单位"
    ws["C2"] = "技术标评分"

    for i in range(1, max_experts + 1):
        ws.cell(3, 2 + i, expert_header_name(i))

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 36
    for c in range(3, 3 + max_experts):
        ws.column_dimensions[m.get_column_letter(c)].width = 11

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

    ranked_units, _ = build_rank_price_from_candidate_tables(tables)
    tech_table = pick_tech_table(tables)

    unit_tech = score_map_from_expert_table(tech_table)

    extra_tech = dict(parse_other_public_expert_text(soup, "技术"))

    unit_tech_order = list(unit_tech.keys())
    if not ranked_units:
        ranked_units = unit_tech_order.copy()
    if not ranked_units:
        ranked_units = list(extra_tech.keys())
    if not ranked_units:
        return project_name, []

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

    # 1) 入围（候选）投标人
    for unit in ranked_units:
        vals = get_tech_vals(unit)
        out_rows.append(
            {
                "序号": str(seq),
                "单位": unit,
                "experts": vals,
            }
        )
        used_units.append(unit)
        seq += 1

    # 2) 技术评分表其余投标人
    for unit in unit_tech_order:
        if match_existing_unit(unit, used_units):
            continue
        vals = unit_tech[unit]
        out_rows.append(
            {
                "序号": str(seq),
                "单位": unit,
                "experts": vals,
            }
        )
        used_units.append(unit)
        seq += 1

    # 3) 其他公示内容中的未入围技术评分
    for unit, vals in extra_tech.items():
        if match_existing_unit(unit, used_units):
            continue
        out_rows.append(
            {
                "序号": str(seq),
                "单位": unit,
                "experts": vals,
            }
        )
        used_units.append(unit)
        seq += 1

    return project_name, out_rows


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="按序号导出技术评分表")
    p.add_argument("--seq", required=True, nargs="+", help="中标候选人表内“序号”列，支持空格或逗号分隔，如 210 209 或 210,209")
    p.add_argument("--max-pages-cand", type=int, default=260, help="中标候选人列表最大翻页数")
    p.add_argument("--max-pages-open", type=int, default=260, help="开标结果列表最大翻页数")
    p.add_argument("--out-dir", default="outputs/技术评分表", help="输出目录")
    p.add_argument("--candidate-file", default="outputs/中标候选人.xlsx", help="中标候选人文件（用于读取表内序号与项目名映射）")
    return p


def parse_seq_project_map(candidate_file: Path) -> Dict[int, str]:
    if not candidate_file.exists():
        raise FileNotFoundError(f"未找到中标候选人文件: {candidate_file}")

    wb = load_workbook(candidate_file, data_only=True)
    if "中标候选人" not in wb.sheetnames:
        raise RuntimeError(f"文件缺少sheet: 中标候选人 ({candidate_file})")
    ws = wb["中标候选人"]

    out: Dict[int, str] = {}
    for r in range(3, ws.max_row + 1):
        seq_v = ws.cell(r, 1).value
        name_v = ws.cell(r, 2).value
        if seq_v in (None, "") or not str(name_v or "").strip():
            continue
        m_seq = re.search(r"\d+", str(seq_v))
        if not m_seq:
            continue
        seq = int(m_seq.group(0))
        if seq not in out:
            out[seq] = str(name_v).strip()
    return out


def find_candidate_item_for_project(project_name: str, items: List[m.ListItem]) -> Optional[m.ListItem]:
    it = m.find_candidate_item_by_project(project_name, items)
    if it:
        return it

    target = m.normalize_project_key_loose(project_name)
    if not target:
        return None
    for x in items:
        k = m.normalize_project_key_loose(m.derive_project_name_from_title(x.title))
        if not k:
            continue
        if k == target or target in k or k in target:
            return x
    return None


def main() -> None:
    args = build_parser().parse_args()
    seq_tokens: List[str] = []
    for part in args.seq:
        seq_tokens.extend([x for x in re.split(r"[,\s]+", str(part).strip()) if x])
    seqs = [int(x) for x in seq_tokens]
    if not seqs:
        raise ValueError("--seq 不能为空")

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    candidate_file = Path(args.candidate_file)
    seq_project_map = parse_seq_project_map(candidate_file)

    session = requests.Session()
    start = m.date(2025, 1, 1)
    days = max((m.date.today() - start).days, 0)
    cand_items = crawl_with_retry(session, m.CHANNEL_CANDIDATE, days=days, max_pages=args.max_pages_cand)
    cand_items = [it for it in cand_items if m.is_construction_candidate_item(it)]
    open_items = crawl_with_retry(session, m.CHANNEL_OPEN_RESULT, days=days, max_pages=args.max_pages_open)

    if not cand_items:
        raise RuntimeError("未抓到中标候选人列表，请检查网络")

    updated_count = 0
    for seq in seqs:
        project_from_sheet = seq_project_map.get(seq, "")
        if not project_from_sheet:
            print(f"SKIP 未在中标候选人表中找到序号: {seq}")
            continue

        it = find_candidate_item_for_project(project_from_sheet, cand_items)
        if not it:
            print(f"SKIP 序号{seq} 未匹配到中标候选人公示项目: {project_from_sheet}")
            continue

        try:
            project_name, rows = build_rows_for_candidate_item(session, it, open_items)
            if not rows:
                print(f"WARN 序号{seq} 未提取到评分数据，输出空模板: {project_name}（表内项目名: {project_from_sheet}）")

            prefix = f"{seq:03d}_"
            for old_fp in out_dir.glob(f"{prefix}*.xlsx"):
                try:
                    old_fp.unlink()
                except Exception:
                    pass

            # 兼容旧版本无序号前缀文件：同项目旧文件一并删除，避免残留。
            legacy_name = sanitize_filename(project_name) + ".xlsx"
            legacy_fp = out_dir / legacy_name
            if legacy_fp.exists():
                try:
                    legacy_fp.unlink()
                except Exception:
                    pass
            # 删除同项目的旧序号前缀文件（如 179_项目名.xlsx），保证只保留最新一份。
            for old_fp in out_dir.glob(f"*_{sanitize_filename(project_name)}.xlsx"):
                try:
                    old_fp.unlink()
                except Exception:
                    pass

            filename = prefix + sanitize_filename(project_name) + ".xlsx"
            fp = out_dir / filename

            wb = Workbook()
            wb.remove(wb.active)
            ws = wb.create_sheet("技术评分表")
            style_sheet(ws, project_name, rows)
            wb.save(fp)
            updated_count += 1

            print(f"OK 序号{seq} -> {fp.resolve()} 行数={len(rows)}")
        except Exception as exc:
            print(f"ERROR 序号{seq} 处理失败: {exc}")
            continue

    if updated_count == 0:
        print("本次未更新任何文件。")
        return
    print(f"完成，更新文件数: {updated_count}")


if __name__ == "__main__":
    main()
