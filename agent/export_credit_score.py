#!/usr/bin/env python3
import argparse
import math
from datetime import date
from pathlib import Path
from typing import Dict, List, Tuple

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side


BASE_URL = "http://144.7.98.7:8090/SzjsCustomQY"
API_GET_PUBLISH = "/rest/publicpagesrest/getPublish"
FIRST_ID = "13"  # 施工单位

# 专业名称 -> third id
CATEGORIES: Dict[str, str] = {
    "房建市政交通类": "1",
    "水利和生态治理类": "4",
    "园林绿化类": "5",
}


def quarter_label(d: date) -> str:
    q = (d.month - 1) // 3 + 1
    return f"{d.year}年{q}季度"


def build_output_path(output_dir: Path, category_name: str, q_label: str) -> Path:
    base = output_dir / f"{category_name}_{q_label}.xlsx"
    if not base.exists():
        return base

    idx = 2
    while True:
        candidate = output_dir / f"{category_name}_{q_label}_重跑{idx}.xlsx"
        if not candidate.exists():
            return candidate
        idx += 1


def fetch_one_page(session: requests.Session, third_id: str, page_index: int, page_size: int) -> Tuple[int, List[dict]]:
    url = f"{BASE_URL}{API_GET_PUBLISH}"
    payload = {
        "params": (
            '{"first":"%s","third":"%s","pageIndex":%d,"pageSize":%d,'
            '"keyword":"","verifyCode":"","isJump":true}'
        )
        % (FIRST_ID, third_id, page_index, page_size)
    }
    resp = session.post(url, data=payload, timeout=25)
    resp.raise_for_status()
    obj = resp.json()

    if obj.get("msg"):
        raise RuntimeError(f"接口返回错误: {obj['msg']}")

    total = int(obj.get("total") or 0)
    rows = obj.get("data") or []
    if not isinstance(rows, list):
        rows = []
    return total, rows


def fetch_category_rows(session: requests.Session, third_id: str, page_size: int = 100) -> List[Tuple[str, str, str]]:
    total, first_rows = fetch_one_page(session, third_id, 1, page_size)
    all_rows = list(first_rows)

    pages = max(1, math.ceil(total / page_size))
    for p in range(2, pages + 1):
        _, rows = fetch_one_page(session, third_id, p, page_size)
        all_rows.extend(rows)

    out: List[Tuple[str, str, str]] = []
    seen = set()
    for item in all_rows:
        name = str(item.get("name") or "").strip()
        code = str(item.get("creditCode") or "").strip()
        score = str(item.get("creditLevelScore") or "").strip()
        if not name or not code or not score:
            continue
        key = (name, code)
        if key in seen:
            continue
        seen.add(key)
        out.append((name, code, score))

    return out


def write_excel(path: Path, category_name: str, rows: List[Tuple[str, str, str]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "信用评价"

    ws.merge_cells("A1:D1")
    ws["A1"] = f"专业名称：{category_name}"
    ws["A1"].font = Font(name="宋体", size=18, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws["A2"] = "序号"
    ws["B2"] = "主体名称"
    ws["C2"] = "主体代码"
    ws["D2"] = "信用得分"

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 54
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 14

    ws.row_dimensions[1].height = 38
    ws.row_dimensions[2].height = 30

    for i, (name, code, score) in enumerate(rows, start=1):
        rr = i + 2
        ws.cell(rr, 1, i)
        ws.cell(rr, 2, name)
        ws.cell(rr, 3, code)
        ws.cell(rr, 4, score)
        ws.row_dimensions[rr].height = 24

    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_font = Font(name="宋体", size=13, bold=True)
    body_font = Font(name="宋体", size=12)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    max_row = 2 + len(rows)
    for r in range(2, max_row + 1):
        for c in range(1, 5):
            cell = ws.cell(r, c)
            cell.border = border
            if r == 2:
                cell.font = header_font
                cell.alignment = center
            else:
                cell.font = body_font
                cell.alignment = left if c in (2, 3) else center

    wb.save(path)


def run(output_dir: Path) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    q_label = quarter_label(date.today())

    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
            "Referer": f"{BASE_URL}/frame/pages/publicpages/index/",
        }
    )

    stats: Dict[str, int] = {}
    for category_name, third_id in CATEGORIES.items():
        rows = fetch_category_rows(session, third_id=third_id, page_size=100)
        if not rows:
            raise RuntimeError(f"{category_name} 采集为空，已中止，避免输出空白表")

        out_path = build_output_path(output_dir, category_name, q_label)
        write_excel(out_path, category_name, rows)
        stats[category_name] = len(rows)
        print(f"OK {category_name}: {len(rows)} 条 -> {out_path.name}")

    print("完成")
    print(f"季度标签: {q_label}")
    for k, v in stats.items():
        print(f" - {k}: {v}")


def main() -> None:
    parser = argparse.ArgumentParser(description="信用评价采集（三分类）")
    parser.add_argument("--output-dir", default="outputs/信用评价", help="输出目录")
    args = parser.parse_args()
    run(Path(args.output_dir))


if __name__ == "__main__":
    main()
