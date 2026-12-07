#!/usr/bin/env python3
"""奥特维锂电专利全量统计。

输入：从 Google Patents 网页"Download (CSV)"导出的一个或多个 CSV 文件
（第一行是 "search URL:"，第二行是表头：id,title,assignee,inventor/author,
priority date,filing/creation date,publication date,grant date,result link,...）。
也兼容 CNIPA/智慧芽导出的 CSV：只要包含 公开号/标题/申请人/申请日 等列即可（自动识别列名）。

用法：
    python3 tools/patent_stats.py data/*.csv --out output/

做了什么：
1. 合并、按公开号去重；再把同一申请的 A（公开）与 B（授权）文本合并为一"件"。
2. 按类型分：发明申请/发明授权/实用新型/外观。
3. 用标题关键词把每件分到 锂电（及工序子类）/ 光伏 / 半导体 / 通用 / 待人工判断。
4. 输出：逐件明细 CSV、按年×类别、按申请人×类别的统计表，以及 Markdown 摘要。

分类是关键词规则，不是人工逐篇判读；"待人工判断"一栏需要人工复核。
"""
import argparse, csv, collections, io, os, re, sys

LI_SUB = [  # (子类, 关键词)，按顺序匹配，先中先得
    ("固态/材料", ["固态", "电解质", "硫化物", "硅碳", "流化床", "干法电极", "粉体"]),
    ("电芯-叠片/切叠", ["叠片", "切叠", "覆膜", "隔膜", "热压", "热复合"]),
    ("电芯-极片制片", ["极片", "模切", "分切", "料带", "接带", "极卷"]),
    ("电芯-卷绕", ["卷绕"]),
    ("电芯-装配", ["入壳", "顶盖", "封口", "氦检", "注液", "壳体"]),
    ("模组-堆叠/成组", ["堆叠", "成组", "挤压", "拼装", "捆扎", "钢带", "打包带"]),
    ("模组-极耳/汇流排/焊接", ["极耳", "汇流排", "母排", "CCS", "载流片", "连接条", "busbar", "极柱", "Busbar"]),
    ("PACK/入箱/集装箱", ["PACK", "pack", "电池包", "入箱", "箱体", "集装箱", "储能"]),
    ("电芯检测/处理", ["OCV", "测厚", "电芯检测", "分选", "分档", "贴胶", "电芯"]),
    ("模组-其他", ["模组", "电池模块", "锂电", "锂离子", "电池单元"]),
]
PV = ["光伏", "太阳能", "硅片", "电池片", "串焊", "焊带", "组件", "层压", "单晶", "晶棒", "丝网", "印刷",
      "汇流条", "汇流带", "排版", "敷设", "坩埚", "籽晶", "插片", "制绒", "扩散", "镀膜", "烧结", "栅线",
      "返修", "复检", "TOPCon", "HJT", "异质结", "0BB", "叠瓦", "边框", "接线盒", "EL"]
PV_STRONG = ["光伏", "太阳能", "硅片", "电池片", "电池串", "串焊", "焊带", "套袋", "单晶", "晶棒", "层压"]
SEMI = ["半导体", "晶圆", "芯片", "键合", "划片", "封装", "引线框架", "AOI", "光学检测", "wafer"]

COLS = {
    "id": ["id", "公开号", "公开（公告）号", "公开(公告)号", "publication number", "publication_number"],
    "title": ["title", "标题", "名称", "发明名称"],
    "assignee": ["assignee", "申请人", "专利权人", "当前权利人", "申请(专利权)人"],
    "priority": ["priority date", "优先权日"],
    "filing": ["filing/creation date", "申请日"],
    "pub": ["publication date", "公开日", "公开（公告）日", "公开(公告)日"],
    "grant": ["grant date", "授权日", "授权公告日"],
}


def read_csv(path):
    raw = open(path, encoding="utf-8-sig", errors="replace").read()
    lines = raw.splitlines()
    if lines and lines[0].lower().startswith("search url"):
        lines = lines[1:]
    rd = csv.DictReader(io.StringIO("\n".join(lines)))
    hdr = {h.strip().lower(): h for h in (rd.fieldnames or [])}
    m = {}
    for k, cands in COLS.items():
        for c in cands:
            if c.lower() in hdr:
                m[k] = hdr[c.lower()]
                break
    if "id" not in m or "title" not in m:
        sys.exit(f"{path}: 找不到公开号/标题列，表头为 {rd.fieldnames}")
    for row in rd:
        yield {k: (row.get(v) or "").strip() for k, v in m.items()}


def norm_id(pid):
    pid = pid.replace("-", "").replace(" ", "").upper()
    m = re.match(r"^([A-Z]{2})(\d+)([A-Z]\d?)?$", pid)
    if not m:
        return pid, pid, ""
    return pid, m.group(1) + m.group(2), (m.group(3) or "")


def kind_of(cc, kind):
    if cc != "CN":
        return "海外/PCT"
    k = kind[:1]
    return {"A": "发明申请", "B": "发明授权", "U": "实用新型", "S": "外观设计"}.get(k, "其他")


def classify(title):
    t = title
    if any(w in t for w in SEMI):
        return "半导体", ""
    if any(w in t for w in PV_STRONG):
        return "光伏", ""
    li_hit = None
    for sub, kws in LI_SUB:
        if any(w in t for w in kws):
            li_hit = sub
            break
    pv_hit = any(w in t for w in PV)
    if li_hit and not pv_hit:
        return "锂电", li_hit
    if pv_hit and not li_hit:
        return "光伏", ""
    if li_hit and pv_hit:
        return "待人工判断", li_hit
    return "通用/未识别", ""


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("csv", nargs="+")
    ap.add_argument("--out", default="output")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)

    docs = {}
    for p in a.csv:
        for r in read_csv(p):
            pid, base, kind = norm_id(r["id"])
            docs[pid] = dict(r, pid=pid, base=base, kind=kind)
    # 合并为"件"：同一申请号基（CNxxxxxxxxx）的 A/B 合并，B 优先
    fam = {}
    for d in docs.values():
        f = fam.setdefault(d["base"], {"docs": []})
        f["docs"].append(d)
    rows = []
    for base, f in fam.items():
        ds = sorted(f["docs"], key=lambda d: d["kind"])  # A < B < U
        best = next((d for d in ds if d["kind"].startswith("B")), ds[-1])
        cc = base[:2]
        kinds = {d["kind"][:1] for d in ds}
        if cc == "CN" and "B" in kinds:
            typ = "发明授权"
        elif cc == "CN" and "A" in kinds:
            typ = "发明申请(未授权/审中/驳回)"
        else:
            typ = kind_of(cc, best["kind"])
        cat, sub = classify(best["title"])
        date = best.get("priority") or best.get("filing") or ""
        rows.append({
            "件号": base, "公开号": "/".join(d["pid"] for d in ds), "类型": typ,
            "标题": best["title"], "申请人": best.get("assignee", ""), "优先权/申请日": date,
            "年份": date[:4], "领域": cat, "锂电子类": sub,
        })
    rows.sort(key=lambda r: (r["优先权/申请日"], r["件号"]))

    with open(os.path.join(a.out, "patents_classified.csv"), "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=list(rows[0].keys()))
        w.writeheader(); w.writerows(rows)

    by_cat = collections.Counter(r["领域"] for r in rows)
    li = [r for r in rows if r["领域"] == "锂电"]
    by_sub = collections.Counter(r["锂电子类"] for r in li)
    by_type_li = collections.Counter(r["类型"] for r in li)
    years = sorted({r["年份"] for r in rows if r["年份"]})
    cats = ["锂电", "光伏", "半导体", "通用/未识别", "待人工判断"]
    yc = collections.defaultdict(collections.Counter)
    for r in rows:
        yc[r["年份"]][r["领域"]] += 1
    ysub = collections.defaultdict(collections.Counter)
    for r in li:
        ysub[r["年份"]][r["锂电子类"]] += 1
    ac = collections.defaultdict(collections.Counter)
    for r in rows:
        ac[r["申请人"][:40]][r["领域"]] += 1

    md = [f"# 奥特维专利全量统计（关键词分类）\n",
          f"- 输入文献数（去重公开号）：{len(docs)}；合并 A/B 后件数：{len(rows)}\n",
          "## 领域分布\n", "| 领域 | 件数 | 占比 |", "|---|---|---|"]
    for c in cats:
        md.append(f"| {c} | {by_cat[c]} | {by_cat[c]/len(rows):.1%} |")
    md += ["\n## 锂电：按类型\n", "| 类型 | 件数 |", "|---|---|"]
    md += [f"| {k} | {v} |" for k, v in by_type_li.most_common()]
    md += ["\n## 锂电：按工序子类\n", "| 子类 | 件数 |", "|---|---|"]
    md += [f"| {k} | {v} |" for k, v in by_sub.most_common()]
    md += ["\n## 按年份 × 领域\n", "| 年份 | " + " | ".join(cats) + " |", "|---" * (len(cats) + 1) + "|"]
    for y in years:
        md.append(f"| {y} | " + " | ".join(str(yc[y][c]) for c in cats) + " |")
    subs = [s for s, _ in LI_SUB]
    md += ["\n## 锂电：年份 × 子类\n", "| 年份 | " + " | ".join(subs) + " |", "|---" * (len(subs) + 1) + "|"]
    for y in years:
        if sum(ysub[y].values()):
            md.append(f"| {y} | " + " | ".join(str(ysub[y][s]) for s in subs) + " |")
    md += ["\n## 按申请人 × 领域\n", "| 申请人 | " + " | ".join(cats) + " |", "|---" * (len(cats) + 1) + "|"]
    for an, c in sorted(ac.items(), key=lambda x: -sum(x[1].values())):
        md.append(f"| {an} | " + " | ".join(str(c[k]) for k in cats) + " |")
    md.append("\n> 分类为标题关键词规则；“待人工判断”“通用/未识别”需人工复核。明细见 patents_classified.csv。")
    open(os.path.join(a.out, "summary.md"), "w", encoding="utf-8").write("\n".join(md))
    print("\n".join(md))


if __name__ == "__main__":
    main()
