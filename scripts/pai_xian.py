# -*- coding: utf-8 -*-
"""排线阶段：读统一 poi_cache.csv → 邻近分组 → 距离优先分 5 圈（周一~周五）→
组内最近邻 + 2-opt → 按拜访频次分配第几周 → 产出三件套（跑店排线.xlsx /
导入模板_已填.xlsx / 路线.kml）。

核心原则：**距离优先**。
1. 先把 radius 内（默认 300 米）的门店连成"不可拆组"，一个组永远在同一天，
   避免为了凑工作量把隔壁店拆到不同天；
2. 再以组为单位分天，目标是最小化"门店到当天质心"的总距离，
   只保留"每天至少 min_per_day 家"这一条硬约束；
3. 拜访频次不影响分天，只影响「第几周」。

坐标体系全程 GCJ-02，不转 WGS-84。
"""

import csv
import html
import math
import os
import random

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font

import poi_geocode as pg

BASE = os.path.dirname(os.path.abspath(__file__))
K = 5
DAYS = ["周一", "周二", "周三", "周四", "周五"]
COLORS = ["#7E97FF", "#12E3AA", "#FFBF00", "#FF983F", "#FF6968"]
OK = ("exact", "base", "geocode")

GROUP_RADIUS = 300.0      # 邻近分组半径（米）
MIN_PER_DAY_RATIO = 0.8   # 默认每天下限 = 平均家数 × 该比例
WORKLOAD_WEIGHT = 200.0   # 工作量均衡权重（越小越"只看距离"，0 = 完全不看频次）


# ---------------- 几何工具（本地计算，无高德调用） ----------------
def project(pts):
    lat0 = sum(p["lat"] for p in pts) / len(pts)
    cos = math.cos(math.radians(lat0))
    for p in pts:
        p["x"] = p["lng"] * 111320.0 * cos
        p["y"] = p["lat"] * 110540.0
    return pts


def d2(a, b):
    return (a["x"] - b["x"]) ** 2 + (a["y"] - b["y"]) ** 2


def build_groups(pts, radius):
    """把 radius 内的门店并成一组（单链并查集），返回 [[index, ...], ...]。"""
    n = len(pts)
    parent = list(range(n))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    r2 = radius * radius
    for i in range(n):
        for j in range(i + 1, n):
            if d2(pts[i], pts[j]) < r2:
                a, b = find(i), find(j)
                if a != b:
                    parent[a] = b

    buckets = {}
    for i in range(n):
        buckets.setdefault(find(i), []).append(i)
    return list(buckets.values())


def _group_meta(pts, groups):
    meta = []
    for g in groups:
        n = len(g)
        meta.append({
            "idx": g,
            "n": n,
            "w": sum(freq_weight(pts[i].get("freq")) / 4.0 for i in g),
            "x": sum(pts[i]["x"] for i in g) / n,
            "y": sum(pts[i]["y"] for i in g) / n,
        })
    return meta


def _day_metrics(assign, meta, k):
    sx = [0.0] * k
    sy = [0.0] * k
    sizes = [0] * k
    for gi, g in enumerate(meta):
        j = assign[gi]
        sizes[j] += g["n"]
        sx[j] += g["x"] * g["n"]
        sy[j] += g["y"] * g["n"]
    cents = [(sx[j] / sizes[j], sy[j] / sizes[j]) if sizes[j] else (0.0, 0.0) for j in range(k)]
    return cents, sizes


def _assign_cost(assign, meta, k, lower, upper, workload_weight):
    cents, sizes = _day_metrics(assign, meta, k)
    dist = 0.0
    for gi, g in enumerate(meta):
        cx, cy = cents[assign[gi]]
        dist += g["n"] * math.hypot(g["x"] - cx, g["y"] - cy)
    pen = 0.0
    p = 5e5
    for s in sizes:
        if s < lower:
            pen += p * (lower - s) ** 2
        elif s > upper:
            pen += p * (s - upper) ** 2
    # 轻微的工作量均衡：只做微调，不为了凑工作量牺牲地理
    if workload_weight:
        wk = [0.0] * k
        for gi, g in enumerate(meta):
            wk[assign[gi]] += g["w"]
        mean_w = sum(wk) / k
        pen += workload_weight * sum((w - mean_w) ** 2 for w in wk)
    return dist + pen


def assign_groups(pts, groups, k, min_per_day, workload_weight=WORKLOAD_WEIGHT, iters=15000, restarts=5):
    """以组为单位分天：距离优先，硬约束是每天家数 ∈ [lower, upper]。"""
    meta = _group_meta(pts, groups)
    n = len(pts)
    lower = max(1, int(min_per_day))
    if lower * k > n:
        lower = max(1, n // k)
    upper = max(int(math.ceil(n / k * 1.3)), lower + 2, int(math.ceil(n / k)) + 2)
    upper = min(upper, n)

    best = None
    for rs in range(restarts):
        rnd = random.Random(1000 + rs)
        # 初始：最远点选 k 个组中心，各组就近归属
        if len(meta) <= k:
            assign = [i % k for i in range(len(meta))]
        else:
            idx = [rnd.randrange(len(meta))]
            while len(idx) < k:
                idx.append(max(range(len(meta)),
                               key=lambda i: min(math.hypot(meta[i]["x"] - meta[j]["x"],
                                                            meta[i]["y"] - meta[j]["y"]) for j in idx)))
            assign = [min(range(k), key=lambda j: math.hypot(g["x"] - meta[idx[j]]["x"],
                                                             g["y"] - meta[idx[j]]["y"]))
                      for g in meta]
        cur = _assign_cost(assign, meta, k, lower, upper, workload_weight)
        temp = 3000.0
        for _ in range(iters):
            temp = max(0.5, temp * 0.9999)
            if rnd.random() < 0.75:
                gi = rnd.randrange(len(meta))
                j = rnd.randrange(k)
                if assign[gi] == j:
                    continue
                old = assign[gi]
                assign[gi] = j
                c = _assign_cost(assign, meta, k, lower, upper, workload_weight)
                if c < cur or rnd.random() < math.exp((cur - c) / temp):
                    cur = c
                else:
                    assign[gi] = old
            else:
                a, b = rnd.randrange(len(meta)), rnd.randrange(len(meta))
                if a == b or assign[a] == assign[b]:
                    continue
                assign[a], assign[b] = assign[b], assign[a]
                c = _assign_cost(assign, meta, k, lower, upper, workload_weight)
                if c < cur or rnd.random() < math.exp((cur - c) / temp):
                    cur = c
                else:
                    assign[a], assign[b] = assign[b], assign[a]
        val = _assign_cost(assign, meta, k, lower, upper, workload_weight)
        if best is None or val < best[0]:
            best = (val, assign[:])
    return best[1], meta, lower, upper


def order_route(pts, indices):
    """多起点最近邻 + 2-opt，返回该天门店顺序。"""
    indices = list(indices)
    if not indices:
        return []

    def nn(start):
        rem = set(indices)
        rem.remove(start)
        route = [start]
        cur = start
        while rem:
            nxt = min(rem, key=lambda i: d2(pts[i], pts[cur]))
            route.append(nxt)
            rem.remove(nxt)
            cur = nxt
        return route

    def two_opt(r):
        improved = True
        while improved:
            improved = False
            for i in range(len(r) - 2):
                for j in range(i + 2, len(r)):
                    if j == len(r) - 1 and i == 0:
                        continue
                    a, b = r[i], r[i + 1]
                    c, e = r[j], (r[j + 1] if j + 1 < len(r) else None)
                    if e is None:
                        continue
                    cur_len = math.sqrt(d2(pts[a], pts[b])) + math.sqrt(d2(pts[c], pts[e]))
                    new_len = math.sqrt(d2(pts[a], pts[c])) + math.sqrt(d2(pts[b], pts[e]))
                    if new_len + 1e-9 < cur_len:
                        r[i + 1:j + 1] = reversed(r[i + 1:j + 1])
                        improved = True
        return r

    def length(r):
        return sum(math.sqrt(d2(pts[r[i]], pts[r[i + 1]])) for i in range(len(r) - 1))

    by_lng = sorted(indices, key=lambda i: pts[i]["lng"])
    starts = by_lng[:3] + by_lng[-2:]
    candidates = [two_opt(nn(s)) for s in starts]
    return min(candidates, key=length)


def freq_weight(freq):
    """周访=4 两周=2 四周=1（一个月四周的工作量权重）。"""
    return {"一周一次": 4, "两周一次": 2, "四周一次": 1}.get(freq, 4)


# ---------------- 排线主流程 ----------------
def load_poi_cache(out_dir):
    rows = []
    with open(os.path.join(out_dir, "poi_cache.csv"), encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            rows.append(r)
    return rows


def route_stage(out_dir, min_per_day=None, group_radius=GROUP_RADIUS,
                workload_weight=WORKLOAD_WEIGHT):
    rows = load_poi_cache(out_dir)

    # 去重：同一店名只保留首行
    seen = set()
    uniq = []
    for r in rows:
        nm = (r.get("店名") or "").strip()
        if nm in seen:
            continue
        seen.add(nm)
        uniq.append(r)
    rows = uniq

    def _has_coord(r):
        return r.get("状态") in OK and (r.get("经度") or "").strip() and (r.get("纬度") or "").strip()

    placed = [r for r in rows if _has_coord(r)]
    blank = [r for r in rows if not _has_coord(r)]
    print(f"去重后 {len(rows)} 家：确定坐标 {len(placed)} 家，待人工 {len(blank)} 家")

    if len(placed) < K:
        print(f"错误：有坐标门店不足 {K} 家（当前 {len(placed)}），无法分 5 圈。请先人工补坐标后重跑。")
        return None, None, blank

    pts = []
    for r in placed:
        pts.append({
            "name": r["店名"],
            "freq": r.get("拜访频次") or "一周一次",
            "lng": float(r["经度"]),
            "lat": float(r["纬度"]),
            "addr": (r.get("POI地址") or "").strip() or (r.get("地址") or "").strip(),
        })
    project(pts)
    n = len(pts)

    if min_per_day is None:
        min_per_day = max(1, int(round(n / K * MIN_PER_DAY_RATIO)))

    groups = build_groups(pts, group_radius)
    if len(groups) < K:
        groups = [[i] for i in range(n)]
    assign, meta, lower, upper = assign_groups(
        pts, groups, K, min_per_day, workload_weight=workload_weight)

    clusters = [[] for _ in range(K)]
    for gi, g in enumerate(meta):
        clusters[assign[gi]].extend(g["idx"])

    print(f"邻近分组：{len(groups)} 组（半径 {group_radius:.0f} 米），"
          f"最大组 {max(len(g) for g in groups)} 家；每天家数约束 {lower}-{upper}")

    # 按质心经度从西到东 → 周一~周五
    order = sorted(range(K), key=lambda j: sum(pts[i]["lng"] for i in clusters[j]) / len(clusters[j]))
    day_routes = [order_route(pts, clusters[j]) for j in order]
    for d, route in enumerate(day_routes):
        for k, i in enumerate(route, 1):
            pts[i]["day"] = DAYS[d]
            pts[i]["seq"] = k

    # 周次均衡分配（频次只影响第几周，不影响分天）
    cnt = {d: {w: 0 for w in range(1, 5)} for d in DAYS}
    for p in pts:
        if p["freq"] == "一周一次":
            for w in range(1, 5):
                cnt[p["day"]][w] += 1
            p["week"] = "每周"
    for p in pts:
        if p["freq"] == "两周一次":
            w1 = cnt[p["day"]][1] + cnt[p["day"]][3]
            w2 = cnt[p["day"]][2] + cnt[p["day"]][4]
            p["week"] = "第1周" if w1 <= w2 else "第2周"
            for w in (1, 3) if p["week"] == "第1周" else (2, 4):
                cnt[p["day"]][w] += 1
    for p in pts:
        if p["freq"] == "四周一次":
            best_w = min(range(1, 5), key=lambda w: cnt[p["day"]][w])
            p["week"] = f"第{best_w}周"
            cnt[p["day"]][best_w] += 1

    print("\n每天家数（总店数 / 按周拜访）：")
    for d, route in zip(DAYS, day_routes):
        line = [f"第{w}周={cnt[d][w]}" for w in range(1, 5)]
        print(f"  {d}：总店 {len(route)} 家，{line}")

    write_template(out_dir, day_routes, pts, blank)
    write_kml(out_dir, day_routes, pts, blank)
    write_schedule(out_dir, day_routes, pts, blank, cnt)
    write_manual_list(out_dir, blank)
    return day_routes, pts, blank


# ---------------- 产出三件套 ----------------
def write_template(out_dir, day_routes, pts, blank):
    src = openpyxl.load_workbook(pg.ASSET_TEMPLATE)
    ws = src["标记位置"]
    ws.delete_rows(2, ws.max_row - 1)
    for d, route in enumerate(day_routes):
        color, folder = COLORS[d], DAYS[d]
        for i in route:
            p = pts[i]
            ws.append([p["name"], p["lng"], p["lat"], p["addr"], color, None, None, None, folder])
    for b in blank:
        ws.append([b["店名"], "", "", b.get("POI地址") or b.get("地址") or "", None, None, None, None, None])
    src.save(os.path.join(out_dir, "导入模板_已填.xlsx"))
    print(f"  已写 导入模板_已填.xlsx（5 色分圈，{len(pts)} 家带坐标）")


def write_kml(out_dir, day_routes, pts, blank):
    lines = ['<?xml version="1.0" encoding="UTF-8"?>',
             '<kml xmlns="http://www.opengis.net/kml/2.2">',
             '<Document><name>跑店门店（5天分组·含频次）</name>']
    for d, route in enumerate(day_routes):
        lines.append(f'<Folder><name>{DAYS[d]}（{len(route)}家）</name>')
        for k, i in enumerate(route, 1):
            p = pts[i]
            lines.append(f'<Placemark><name>{k}. {html.escape(p["name"])}</name>')
            lines.append(f'<Point><coordinates>{p["lng"]},{p["lat"]},0</coordinates></Point></Placemark>')
        lines.append('</Folder>')
    if blank:
        lines.append('<Folder><name>待补坐标</name>')
        for b in blank:
            lines.append(f'<Placemark><name>{html.escape(b["店名"])}</name></Placemark>')
        lines.append('</Folder>')
    lines += ['</Document>', '</kml>']
    with open(os.path.join(out_dir, "路线.kml"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print("  已写 路线.kml")


def write_schedule(out_dir, day_routes, pts, blank, cnt):
    wb = Workbook()
    ws = wb.active
    ws.title = "排线表"
    headers = ["星期几", "序号", "店名", "拜访频次", "第几周", "地址"]
    for c, h in enumerate(headers, 1):
        ws.cell(1, c, h).font = Font(bold=True)

    link_font = Font(color="0071E3", underline="single")
    r = 2
    for d, route in enumerate(day_routes):
        for i in route:
            p = pts[i]
            ws.cell(r, 1, p["day"])
            ws.cell(r, 2, p["seq"])
            nc = ws.cell(r, 3, p["name"])
            nc.hyperlink = pg.nav_url(p["name"], p["lng"], p["lat"])
            nc.font = link_font
            ws.cell(r, 4, p["freq"])
            ws.cell(r, 5, p["week"] if p["week"] else "每周")
            ws.cell(r, 6, p["addr"])
            r += 1
    for b in blank:
        ws.cell(r, 1, "待补坐标")
        ws.cell(r, 3, b["店名"])
        ws.cell(r, 4, b.get("拜访频次") or "")
        ws.cell(r, 6, b.get("POI地址") or b.get("地址") or "")
        r += 1

    for col, w in zip("ABCDEF", (8, 6, 34, 12, 10, 46)):
        ws.column_dimensions[col].width = w

    ws2 = wb.create_sheet("每日家数")
    ws2.cell(1, 1, "星期几").font = Font(bold=True)
    for w in range(1, 5):
        ws2.cell(1, 1 + w, f"第{w}周").font = Font(bold=True)
    ws2.cell(1, 6, "总店数").font = Font(bold=True)
    for ri, d in enumerate(DAYS, 2):
        ws2.cell(ri, 1, d)
        for w in range(1, 5):
            ws2.cell(ri, 1 + w, cnt[d][w])
        ws2.cell(ri, 6, len(day_routes[ri - 2]))
    ws2.cell(2 + K, 1, "合计")
    for w in range(1, 5):
        ws2.cell(2 + K, 1 + w, sum(cnt[d][w] for d in DAYS))
    ws2.cell(2 + K, 6, sum(len(r) for r in day_routes))

    wb.save(os.path.join(out_dir, "跑店排线.xlsx"))
    print("  已写 跑店排线.xlsx（周一到周五 + 频次 + 第几周 + 每日家数）")


def write_manual_list(out_dir, blank):
    wb = Workbook()
    ws = wb.active
    ws.title = "待补坐标"
    headers = ["店名", "拜访频次", "状态", "候选POI", "候选经度", "候选纬度", "说明"]
    for c, h in enumerate(headers, 1):
        ws.cell(1, c, h).font = Font(bold=True)
    for b in blank:
        ws.append([b["店名"], b.get("拜访频次") or "", b.get("状态") or "",
                   b.get("POI名称") or None, b.get("经度") or None, b.get("纬度") or None,
                   "高德搜不到，请补地址/坐标"])
    for col, w in zip("ABCDEFG", (34, 12, 10, 22, 12, 12, 26)):
        ws.column_dimensions[col].width = w
    wb.save(os.path.join(out_dir, "待补坐标清单.xlsx"))
    print(f"  已写 待补坐标清单.xlsx（{len(blank)} 家待补）")


if __name__ == "__main__":
    import sys
    out = sys.argv[1] if len(sys.argv) > 1 else "output"
    route_stage(out)
