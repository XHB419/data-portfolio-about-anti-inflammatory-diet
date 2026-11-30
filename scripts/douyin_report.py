# -*- coding: utf-8 -*-
"""
douyin_report.py —— 把抓到的抖音 Excel 做成一份单页交互 HTML 报告。

输入：data\\douyin_anti_inflammatory.xlsx
输出：output\\douyin_anti_inflammatory_report.html（单文件，离线可开）

包含四块图：
  1. 分布：点赞数分层 + 时长分布
  2. 词频：文案分词后的高频词
  3. 互动结构：四类互动的散点关系 + Spearman 相关矩阵
  4. 作者集中度：Top 作者 + 每作者视频数分布

图表全部用原生 SVG 手绘（没有图表库、没有 CDN），所以在没有网络的手机上也能打开。
"""

import argparse
import io
import json
import os
import re
import sys
from collections import Counter

import jieba
import pandas as pd

SRC = os.path.join("data", "douyin_anti_inflammatory.xlsx")
OUT = os.path.join("output", "douyin_anti_inflammatory_report.html")
PAGES = 19

# ---------------------------------------------------------------------------
# 一、读取与口径
# ---------------------------------------------------------------------------

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

_ap = argparse.ArgumentParser(description="把抖音 Excel 做成单页交互 HTML 报告")
_ap.add_argument("--xl", default=SRC, help="输入 Excel（默认 data/douyin_anti_inflammatory.xlsx）")
_ap.add_argument("--out", default=OUT, help="输出 HTML（默认 output/douyin_anti_inflammatory_report.html）")
_ap.add_argument("--pages", type=int, default=PAGES, help="抓取时翻了多少页（写进报告脚注，默认 19）")
_args = _ap.parse_args()
SRC, OUT, PAGES = _args.xl, _args.out, _args.pages

if not os.path.exists(SRC):
    print("找不到数据文件：%s" % SRC)
    sys.exit(1)

df = pd.read_excel(SRC)
df["发布时间"] = pd.to_datetime(df["发布时间"], errors="coerce")
for col in ("点赞数", "评论数", "转发数", "收藏数", "时长(秒)"):
    df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

print("读入 %d 条记录，%d 列" % (len(df), df.shape[1]))

# 点赞数分层：长尾很重，用不断放大的区间，不用等距分箱
LIKE_EDGES = [0, 100, 500, 1000, 5000, 10000, 50000, 100000, float("inf")]
LIKE_LABELS = ["0–100", "100–500", "500–1k", "1k–5k", "5k–1万", "1–5万", "5–10万", "10万+"]

DUR_EDGES = [0, 30, 60, 120, 180, 300, float("inf")]
DUR_LABELS = ["<30 秒", "30–60 秒", "1–2 分", "2–3 分", "3–5 分", "5 分以上"]


def binned(series, edges, labels):
    """按给定区间统计条数，顺带算一下每组里的点赞中位数。"""
    out = []
    for i in range(len(labels)):
        lo, hi = edges[i], edges[i + 1]
        if i == len(labels) - 1:
            mask = series >= lo
        else:
            mask = (series >= lo) & (series < hi)
        sub = df.loc[mask, "点赞数"]
        out.append(
            {
                "label": labels[i],
                "count": int(mask.sum()),
                # 四舍五入而不是截断，避免中位数 219.5 被写成 219
                "medianLikes": int(round(sub.median())) if len(sub) else 0,
            }
        )
    return out


likes_bins = binned(df["点赞数"], LIKE_EDGES, LIKE_LABELS)
dur_bins = binned(df["时长(秒)"], DUR_EDGES, DUR_LABELS)

# ---------------------------------------------------------------------------
# 二、词频
# ---------------------------------------------------------------------------

STOPWORDS = set(
    """
的 了 是 我 你 他 她 它 们 这 那 就 都 也 和 与 在 有 不 一个 我们 你们 他们
这个 那个 什么 怎么 为什么 可以 就是 还是 但是 而且 因为 所以 如果 没有 自己
现在 时候 这样 那样 一下 一点 真的 非常 已经 需要 知道 觉得 应该 大家 今天
很多 这种 那种 上面 下面 里面 出来 起来 过来 东西 事情 方法 问题 时间 一次
两个 三个 第一 第二 分享 计划 视频 抖音 关注 点赞 评论 转发 收藏 还有 然后
其实 可能 一定 只有 其他 以及 或者 虽然 不过 于是 因此 关于 对于 通过 进行
使用 一些 各种 主要 重要 看看 一起 感觉 特别 比较 还有 就是 不是 没有 什么
怎么 这样 那样 多少 多久 哪里 哪些 如何 为何 是否 一下 一直 一定 一般 一样
"""
    .split()
)

# 领域词：让 jieba 不要把它们切碎（否则「抗炎饮食」会被拆成「抗炎 + 饮食」）
for w in [
    "抗炎饮食", "抗炎", "慢性炎症", "炎症因子", "超级食物", "地中海饮食", "肠道菌群",
    "胰岛素抵抗", "血糖", "精制糖", "反式脂肪", "膳食纤维", "抗氧化", "自由基",
    "多酚", "欧米伽3", "优质蛋白", "低GI", "全谷物", "深色蔬菜", "发酵食品",
]:
    jieba.add_word(w)


def tokenize(text):
    t = str(text)
    t = re.sub(r"https?://\S+", " ", t)   # 去掉链接
    t = re.sub(r"[#@]", " ", t)           # 去掉话题/艾特符号，保留词本身
    out = []
    for w in jieba.lcut(t):
        w = w.strip()
        if len(w) < 2:
            continue
        if not re.match(r"^[\u4e00-\u9fa5A-Za-z][\u4e00-\u9fa5A-Za-z0-9]*$", w):
            continue
        if w in STOPWORDS:
            continue
        out.append(w)
    return out


total_freq = Counter()
doc_freq = Counter()

for text in df["文案"]:
    toks = tokenize(text)
    total_freq.update(toks)
    doc_freq.update(set(toks))   # 一条视频里出现多次只算一次

TOP_WORDS = 25
words = []
for w, docs in doc_freq.most_common(TOP_WORDS):
    words.append({"word": w, "docs": int(docs), "freq": int(total_freq[w])})

print("分词完成，高频词前 5：%s" % "、".join(x["word"] for x in words[:5]))

# ---------------------------------------------------------------------------
# 三、互动结构
# ---------------------------------------------------------------------------

METRIC_COLS = ["点赞数", "评论数", "转发数", "收藏数"]
spearman = df[METRIC_COLS].rank(method="average").corr().round(3)

# 相关性分不出「赞派 / 存派」，改用比值：每 1 个赞能换来多少个别的互动
_rated = df[df["点赞数"] > 0]
ratios = [
    {"label": "收藏 / 点赞", "v": round(float((_rated["收藏数"] / _rated["点赞数"]).median()), 3)},
    {"label": "转发 / 点赞", "v": round(float((_rated["转发数"] / _rated["点赞数"]).median()), 3)},
    {"label": "评论 / 点赞", "v": round(float((_rated["评论数"] / _rated["点赞数"]).median()), 3)},
]
fav_over_half = round(float((_rated["收藏数"] / _rated["点赞数"] > 0.5).mean() * 100), 1)

points = []
for _, r in df.iterrows():
    points.append(
        {
            "like": int(r["点赞数"]),
            "cmt": int(r["评论数"]),
            "share": int(r["转发数"]),
            "fav": int(r["收藏数"]),
            "author": str(r["作者昵称"]),
            "desc": str(r["文案"])[:90],
        }
    )

# ---------------------------------------------------------------------------
# 四、作者集中度
# ---------------------------------------------------------------------------

vc = df["作者昵称"].value_counts()
top_authors = [{"name": str(k), "n": int(v)} for k, v in vc.head(12).items()]
per_author = vc.value_counts().sort_index()
author_dist = [{"videos": int(k), "authors": int(v)} for k, v in per_author.items()]
n_authors = int(vc.size)
top1_share = float(vc.iloc[0]) / len(df) * 100 if len(vc) else 0

# ---------------------------------------------------------------------------
# 五、汇总成一份可直接嵌进 HTML 的数据
# ---------------------------------------------------------------------------

crawled_at = "2026-11-29"
if "发布时间" in df and df["发布时间"].notna().any():
    newest = df["发布时间"].max()

data = {
    "meta": {
        "keyword": "抗炎饮食",
        "total": int(len(df)),
        "nAuthors": n_authors,
        "papers": PAGES,
        "crawledAt": crawled_at,
        "dateMin": str(df["发布时间"].min())[:10],
        "dateMax": str(df["发布时间"].max())[:10],
    },
    "kpi": {
        "medianLikes": int(df["点赞数"].median()),
        "p75Likes": int(df["点赞数"].quantile(0.75)),
        "maxLikes": int(df["点赞数"].max()),
        "medianDur": float(round(df["时长(秒)"].median(), 1)),
        "top1Share": round(top1_share, 1),
        "year2026": int((df["发布时间"].dt.year == 2026).sum()),
    },
    "likesBins": likes_bins,
    "durBins": dur_bins,
    "words": words,
    "scatter": points,
    "spearman": {"labels": ["点赞", "评论", "转发", "收藏"], "matrix": spearman.values.tolist()},
    "ratios": ratios,
    "favOverHalf": fav_over_half,
    "authors": {"top": top_authors, "dist": author_dist, "nAuthors": n_authors},
}

# ---------------------------------------------------------------------------
# 六、HTML 模板
# ---------------------------------------------------------------------------

TEMPLATE = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>抖音「抗炎饮食」内容观察 · __TOTAL__ 条视频</title>
<style>
  :root{
    --bg:#f6f7f9; --card:#fff; --line:#e3e7ec; --ink:#191c21; --ink2:#5a6472;
    --muted:#8b939e; --accent:#2f6feb; --accent-2:#0f9b8e; --warm:#d97706;
    --radius:14px;
  }
  *{box-sizing:border-box}
  html,body{margin:0;padding:0}
  body{
    background:var(--bg); color:var(--ink);
    font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","Hiragino Sans GB","Microsoft YaHei","Noto Sans SC",Arial,sans-serif;
    line-height:1.6; -webkit-font-smoothing:antialiased;
  }
  .wrap{max-width:960px;margin:0 auto;padding:40px 20px 80px}
  header{padding:8px 0 24px;border-bottom:1px solid var(--line);margin-bottom:24px}
  .kicker{font-size:13px;letter-spacing:.08em;color:var(--accent);font-weight:600;margin:0 0 6px}
  h1{font-size:32px;line-height:1.25;margin:0 0 10px;letter-spacing:-.01em}
  .sub{color:var(--ink2);font-size:14px;margin:0}
  .kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:24px 0 8px}
  .kpi{background:var(--card);border:1px solid var(--line);border-radius:var(--radius);padding:14px 16px}
  .kpi b{display:block;font-size:26px;font-weight:650;letter-spacing:-.02em;line-height:1.2}
  .kpi span{font-size:12px;color:var(--muted)}
  section.card{background:var(--card);border:1px solid var(--line);border-radius:var(--radius);padding:22px 22px 18px;margin:16px 0}
  h2{font-size:19px;margin:0 0 4px;font-weight:650;letter-spacing:-.01em}
  .lead{color:var(--ink2);font-size:14px;margin:0 0 16px}
  .cap{color:var(--muted);font-size:13px;margin:12px 0 0;line-height:1.7}
  .cap b{color:var(--ink2)}
  .grid2{display:grid;grid-template-columns:1fr 1fr;gap:22px}
  svg{display:block;width:100%;height:auto;overflow:visible}
  .axis text{fill:#98a1ac;font-size:11px}
  .axis line{stroke:#eceff3}
  .axis .base{stroke:#d7dce3}
  .bar{fill:var(--accent);transition:opacity .12s}
  .bar.dim{fill:#b8c9ea}
  .bar:hover{opacity:.82}
  .bar2{fill:var(--accent-2)}
  .bar2:hover{opacity:.82}
  .dot{fill:var(--accent);fill-opacity:.55;stroke:#fff;stroke-width:.6}
  .dot:hover{fill-opacity:.95;r:5}
  .val{fill:var(--ink2);font-size:11px}
  #tip{
    position:fixed;z-index:99;pointer-events:none;max-width:280px;
    background:rgba(25,28,33,.95);color:#fff;font-size:12.5px;line-height:1.55;
    padding:9px 11px;border-radius:9px;opacity:0;transform:translateY(4px);
    transition:opacity .1s,transform .1s;
  }
  #tip.on{opacity:1;transform:translateY(0)}
  #tip b{color:#fff}
  #tip .m{color:#a9b4c4}
  .toggles{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 14px}
  button.tg{
    font-family:inherit;font-size:13.5px;padding:6px 13px;min-height:34px;cursor:pointer;
    background:#fff;color:var(--ink2);border:1px solid #cfd6df;border-radius:999px;
  }
  button.tg.on{background:var(--accent);border-color:var(--accent);color:#fff;font-weight:600}
  select{
    font-family:inherit;font-size:14px;padding:6px 10px;min-height:34px;
    border:1px solid #cfd6df;border-radius:9px;background:#fff;color:var(--ink);
  }
  .axis-pick{display:flex;gap:14px;flex-wrap:wrap;align-items:center;margin-bottom:14px;font-size:13.5px;color:var(--ink2)}
  .axis-pick label{display:flex;gap:6px;align-items:center}
  table.corr{border-collapse:collapse;width:100%;font-size:13.5px;margin-top:6px}
  table.corr th,table.corr td{padding:8px 6px;text-align:center;border:1px solid var(--line)}
  table.corr th{color:var(--ink2);font-weight:600;background:#fafbfc}
  table.corr td:first-child,table.corr th:first-child{text-align:left;padding-left:12px}
  .foot{color:var(--muted);font-size:13px;line-height:1.9;margin-top:28px;border-top:1px solid var(--line);padding-top:20px}
  .foot b{color:var(--ink2)}
  ul.tight{margin:8px 0 0;padding-left:20px;color:var(--ink2);font-size:13.5px}
  ul.tight li{margin:4px 0}
  @media (max-width:760px){
    .wrap{padding:24px 14px 60px}
    h1{font-size:25px}
    .kpis{grid-template-columns:1fr 1fr}
    .grid2{grid-template-columns:1fr;gap:18px}
    section.card{padding:18px 14px}
  }
</style>
</head>
<body>
<div class="wrap">
  <header>
    <p class="kicker">内容观察 / 抖音</p>
    <h1>「抗炎饮食」在抖音上被讲成了什么</h1>
    <p class="sub">__SUB__</p>
  </header>

  <div class="kpis" id="kpis"></div>

  <section class="card">
    <h2>一、热度是极端的长尾</h2>
    <p class="lead">点赞数不是均匀分布：一头是几百个赞的日常记录，一头是几十万赞的爆款。左图看点赞分层，右图看视频时长（悬停能看每组的点赞中位数）。</p>
    <div class="grid2">
      <div><div id="c-likes"></div></div>
      <div><div id="c-dur"></div></div>
    </div>
    <p class="cap" id="cap-dist"></p>
  </section>

  <section class="card">
    <h2>二、文案里的高频词</h2>
    <p class="lead">对 115 条文案分词后统计（去掉停用词、只保留两字以上的词）。可以切换「出现在多少条视频里」和「总共出现多少次」。</p>
    <div class="toggles">
      <button class="tg on" data-mode="docs">按出现视频数</button>
      <button class="tg" data-mode="freq">按总出现次数</button>
    </div>
    <div id="c-words"></div>
    <p class="cap" id="cap-words"></p>
  </section>

  <section class="card">
    <h2>三、四类互动不是一回事</h2>
    <p class="lead">点赞高不等于转发高。把四个指标两两对照，可以看出这条内容是被「随手赞了」还是被「存下来准备照着做」。</p>
    <div class="axis-pick">
      <label>横轴 <select id="ax-x"></select></label>
      <label>纵轴 <select id="ax-y"></select></label>
      <span class="muted">悬停看具体视频</span>
    </div>
    <div id="c-scatter"></div>
    <div class="grid2" style="margin-top:18px">
      <div>
        <h3 style="font-size:15px;margin:0 0 8px;font-weight:600">Spearman 等级相关</h3>
        <div id="c-corr"></div>
      </div>
      <div>
        <h3 style="font-size:15px;margin:0 0 8px;font-weight:600">每 1 个赞换来多少别的互动</h3>
        <div id="c-ratios"></div>
        <p class="cap" id="cap-corr" style="margin-top:8px"></p>
      </div>
    </div>
  </section>

  <section class="card">
    <h2>四、作者基本不重复</h2>
    <p class="lead">115 条视频来自 ___N___ 个账号，绝大多数账号只出现一次。这个话题还没有被少数账号垄断。</p>
    <div class="grid2">
      <div><div id="c-authors"></div></div>
      <div><div id="c-authorDist"></div></div>
    </div>
    <p class="cap" id="cap-authors"></p>
  </section>

  <div class="foot">
    <p><b>数据与方法</b></p>
    <ul class="tight">
      <li>来源：TikHub 抖音搜索 API（<code>fetch_video_search_v2</code>），关键词「抗炎饮食」，综合排序，不限发布时间。</li>
      <li>抓取：__PAGES__ 页，第 19 页 <code>has_more</code> 归零，说明该排序下的结果已经翻完；跨页重复按 <code>aweme_id</code> 去重，最终 __TOTAL__ 条。</li>
      <li>字段：文案、作者昵称、点赞 / 评论 / 转发 / 收藏、时长（毫秒转秒）、发布时间。</li>
      <li>相关分析用 Spearman 等级相关（不假设线性、不被极端值带偏），在 Excel 里用 <code>RANK</code> + <code>CORREL</code> 可复现。</li>
    </ul>
    <p><b>三个必须说清楚的局限</b></p>
    <ul class="tight">
      <li><b>这不是抖音全量。</b>它是这个关键词在「综合排序」下能搜到的那部分，算法给谁流量就会进样本。</li>
      <li><b>样本严重偏近期。</b>__Y2026__ 条（占 __PCT__）发布于 2026 年。所以本报告<b>没有做时间趋势图</b>——画出来反映的是排序偏好，不是话题的真实热度曲线。</li>
      <li><b>相关性不是因果。</b>「收藏多」和「时长长」可能同涨，但不能说时长导致了收藏。</li>
    </ul>
  </div>
</div>

<div id="tip"></div>

<script>
const D = __DATA__;

/* ---------- 基础工具 ---------- */
const NS = "http://www.w3.org/2000/svg";
function E(tag, attrs, parent){
  const n = document.createElementNS(NS, tag);
  for (const k in attrs) n.setAttribute(k, attrs[k]);
  if (parent) parent.appendChild(n);
  return n;
}
function fmt(n){
  n = Number(n) || 0;
  if (n >= 10000) return (n/10000).toFixed(n >= 100000 ? 0 : 1).replace(/\.0$/,"") + " 万";
  return n.toLocaleString("zh-CN");
}
/* 用容器的实际像素宽度做 viewBox 宽度：SVG 不再被整体缩放，
   手机上的字号就和桌面一样是真尺寸，不会缩成 5px。 */
function chartW(host, max){
  const w = (host && host.clientWidth) ? host.clientWidth : 340;
  return Math.max(280, Math.min(max, Math.round(w)));
}
const tip = document.getElementById("tip");
function showTip(html, ev){
  tip.innerHTML = html;
  tip.classList.add("on");
  moveTip(ev);
}
function moveTip(ev){
  const pad = 14, w = tip.offsetWidth, h = tip.offsetHeight;
  let x = ev.clientX + pad, y = ev.clientY + pad;
  if (x + w > window.innerWidth - 8) x = ev.clientX - w - pad;
  if (y + h > window.innerHeight - 8) y = ev.clientY - h - pad;
  tip.style.left = Math.max(8, x) + "px";
  tip.style.top = Math.max(8, y) + "px";
}
function hideTip(){ tip.classList.remove("on"); }
function bindTip(node, html){
  node.addEventListener("mouseenter", function(e){ showTip(html, e); });
  node.addEventListener("mousemove", moveTip);
  node.addEventListener("mouseleave", hideTip);
}

/* ---------- KPI ---------- */
(function(){
  const k = D.kpi, m = D.meta;
  const items = [
    [m.total, "条视频"],
    [fmt(k.medianLikes), "点赞中位数"],
    [fmt(k.p75Likes), "点赞 P75"],
    [m.nAuthors, "个账号"]
  ];
  document.getElementById("kpis").innerHTML = items.map(function(it){
    return '<div class="kpi"><b>' + it[0] + '</b><span>' + it[1] + '</span></div>';
  }).join("");
})();

/* ---------- 通用柱状图（竖向） ---------- */
function niceStep(raw){
  if (!(raw > 0)) return 1;
  const p = Math.pow(10, Math.floor(Math.log10(raw)));
  const n = raw / p;
  const m = n <= 1 ? 1 : n <= 2 ? 2 : n <= 5 ? 5 : 10;
  return m * p;
}
function barChart(host, bins, opts){
  const W = chartW(host, 480), H = 280, P = {l:46, r:12, t:30, b:70};
  const iw = W - P.l - P.r, ih = H - P.t - P.b;
  const rawMax = Math.max.apply(null, bins.map(function(b){ return b.count; })) || 1;
  const step = niceStep(rawMax / 4);
  const max = Math.ceil(rawMax / step) * step;   // 纵轴顶到整数刻度，刻度就不会出现 6 / 17 这种数
  host.innerHTML = "";
  const svg = E("svg", {viewBox: "0 0 " + W + " " + H, role: "img", "aria-label": opts.aria}, host);

  // 横向网格 + 纵轴刻度
  const g = E("g", {class:"axis"}, svg);
  const nTicks = Math.round(max / step);
  for (let i = 0; i <= nTicks; i++){
    const v = step * i, y = P.t + ih - ih * v / max;
    E("line", {x1:P.l, x2:W-P.r, y1:y, y2:y, stroke:"#eceff3"}, g);
    E("text", {x:P.l-8, y:y+4, "text-anchor":"end"}, g).textContent = v;
  }

  const bw = iw / bins.length;
  bins.forEach(function(b, i){
    const bh = max ? ih * b.count / max : 0;
    const x = P.l + bw * i + bw * 0.16;
    const w = bw * 0.68;
    const y = P.t + ih - bh;
    const r = E("rect", {
      class: "bar", x:x, y:y, width:w, height:Math.max(bh, b.count ? 2 : 0),
      rx: Math.min(5, w/2)
    }, svg);
    const extra = opts.extra ? opts.extra(b) : "";
    bindTip(r, "<b>" + b.label + "</b><br>" + b.count + " 条 · 占 " +
              (D.meta.total ? (b.count / D.meta.total * 100).toFixed(1) : "0") + "%" + extra);
    E("text", {class:"val", x:x + w/2, y:y-5, "text-anchor":"middle"}, svg).textContent = b.count || "";
    E("text", {class:"val", x:x + w/2, y:P.t + ih + 16, "text-anchor":"middle",
               transform:"rotate(-28 " + (x+w/2) + " " + (P.t+ih+16) + ")"}, svg).textContent = b.label;
  });

  E("line", {x1:P.l, x2:W-P.r, y1:P.t+ih, y2:P.t+ih, stroke:"#d7dce3"}, svg);
  E("text", {class:"val", x:P.l, y:H-6}, svg).textContent = opts.xTitle;
  E("text", {class:"val", x:W-P.r, y:14, "text-anchor":"end"}, svg).textContent = "条数";
}

/* ---------- 图 1：点赞分层 ---------- */
function renderLikes(){
  barChart(document.getElementById("c-likes"), D.likesBins,
    {aria:"点赞数分层", xTitle:"点赞数区间", extra:function(b){
      return "<br><span class='m'>该组点赞中位数 " + fmt(b.medianLikes) + "</span>";
    }});
}

/* ---------- 图 2：时长分布 ---------- */
function renderDur(){
  barChart(document.getElementById("c-dur"), D.durBins,
    {aria:"视频时长分布", xTitle:"视频时长", extra:function(b){
      return "<br><span class='m'>该组点赞中位数 " + fmt(b.medianLikes) + "</span>";
    }});
}

(function(){
  const under500 = D.likesBins[0].count + D.likesBins[1].count;
  const over50k = D.likesBins[6].count + D.likesBins[7].count;
  const longBin = D.durBins[5], shortBin = D.durBins[1];
  document.getElementById("cap-dist").innerHTML =
    "点赞中位数 <b>" + fmt(D.kpi.medianLikes) + "</b>，最高一条 <b>" + fmt(D.kpi.maxLikes) +
    "</b>，差 <b>" + Math.round(D.kpi.maxLikes / Math.max(D.kpi.medianLikes, 1)) + " 倍</b>：" +
    under500 + " 条不到 500 赞，" + over50k + " 条超过 5 万赞。" +
    "时长这一侧是反直觉的——" + longBin.label + "的视频点赞中位数 <b>" + fmt(longBin.medianLikes) +
    "</b>，" + shortBin.label + "的只有 <b>" + fmt(shortBin.medianLikes) + "</b>。" +
    "样本里的长视频多是讲解型科普（「化学博士一口气讲清楚…」），短视频多是日常打卡，" +
    "所以这个差异更可能来自<b>内容类型</b>，不能读成「视频越长越招赞」。";
})();

/* ---------- 图 3：词频 ---------- */
let wordMode = "docs";
function renderWords(){
  const host = document.getElementById("c-words");
  const list = D.words.slice().sort(function(a,b){ return b[wordMode] - a[wordMode]; });
  const key = wordMode;
  const max = list.length ? Math.max.apply(null, list.map(function(x){ return x[key]; })) : 1;

  const rowH = 25, W = chartW(host, 760);
  const P = {l: Math.round(Math.min(160, W * 0.36)), r: 56, t: 8, b: 8};
  const H = list.length * rowH + P.t + P.b;
  host.innerHTML = "";
  const svg = E("svg", {viewBox:"0 0 " + W + " " + H, role:"img", "aria-label":"高频词"}, host);

  list.forEach(function(x, i){
    const y = P.t + i * rowH;
    const bw = (W - P.l - P.r) * x[key] / max;
    E("text", {class:"val", x:P.l-10, y:y+rowH*0.62, "text-anchor":"end", fill:"#3a4350"}, svg).textContent = x.word;
    const r = E("rect", {class:"bar" + (wordMode === "freq" ? " bar2" : ""), x:P.l, y:y+4,
                         width:Math.max(bw, 2), height:rowH-11, rx:4}, svg);
    bindTip(r, "<b>" + x.word + "</b><br>出现在 " + x.docs + " 条视频里<br>总共出现 " + x.freq + " 次");
    E("text", {class:"val", x:P.l + Math.max(bw,2) + 8, y:y+rowH*0.62}, svg).textContent = x[key];
  });
}
document.querySelectorAll("button.tg").forEach(function(btn){
  btn.addEventListener("click", function(){
    wordMode = btn.dataset.mode;
    document.querySelectorAll("button.tg").forEach(function(b){ b.classList.toggle("on", b === btn); });
    renderWords();
  });
});
document.getElementById("cap-words").innerHTML =
  "前三个词是 <b>" + D.words.slice(0,3).map(function(x){ return x.word; }).join("、") +
  "</b>，几乎每条文案都会带。注意：这几个词本来就嵌在搜索词里（抗炎 / 饮食 / 炎症），属于「关键词自带」的高频，不代表它们是内容的独有特征——真正有信息量的是排在中间那些（做法、食材、人群相关的词）。";

/* ---------- 图 4：散点 ---------- */
const AXES = {
  like:  {name:"点赞", get:function(p){ return p.like; }},
  cmt:   {name:"评论", get:function(p){ return p.cmt; }},
  share: {name:"转发", get:function(p){ return p.share; }},
  fav:   {name:"收藏", get:function(p){ return p.fav; }}
};
const selX = document.getElementById("ax-x");
const selY = document.getElementById("ax-y");
Object.keys(AXES).forEach(function(k){
  selX.appendChild(new Option(AXES[k].name, k));
  selY.appendChild(new Option(AXES[k].name, k));
});
selX.value = "like"; selY.value = "fav";

function logTicks(maxV){
  const out = [];
  const top = Math.log10(Math.max(maxV, 1) + 1);
  for (let p = 0; p <= Math.ceil(top); p++) out.push(p);
  return out;
}
function renderScatter(){
  const host = document.getElementById("c-scatter");
  const ax = AXES[selX.value], ay = AXES[selY.value];
  const W = chartW(host, 760), H = 420, P = {l:58, r:18, t:16, b:52};
  const iw = W - P.l - P.r, ih = H - P.t - P.b;

  const maxX = Math.max.apply(null, D.scatter.map(ax.get));
  const maxY = Math.max.apply(null, D.scatter.map(ay.get));
  const nX = Math.max(1, Math.ceil(Math.log10(maxX + 1)));
  const nY = Math.max(1, Math.ceil(Math.log10(maxY + 1)));

  function sx(v){ return P.l + iw * Math.log10(v + 1) / Math.max(nX, 1); }
  function sy(v){ return P.t + ih - ih * Math.log10(v + 1) / Math.max(nY, 1); }

  host.innerHTML = "";
  const svg = E("svg", {viewBox:"0 0 " + W + " " + H, role:"img", "aria-label":"互动指标散点"}, host);

  for (let p = 0; p <= nX; p++){
    const x = sx(Math.pow(10, p) - 1);
    E("line", {x1:x, x2:x, y1:P.t, y2:P.t+ih, stroke:"#f0f2f5"}, svg);
    E("text", {class:"val", x:x, y:P.t+ih+18, "text-anchor":"middle"}, svg).textContent =
      p === 0 ? "0" : (p >= 4 ? (Math.pow(10,p-4) + " 万") : Math.pow(10,p));
  }
  for (let p = 0; p <= nY; p++){
    const y = sy(Math.pow(10, p) - 1);
    E("line", {x1:P.l, x2:P.l+iw, y1:y, y2:y, stroke:"#f0f2f5"}, svg);
    E("text", {class:"val", x:P.l-8, y:y+4, "text-anchor":"end"}, svg).textContent =
      p === 0 ? "0" : (p >= 4 ? (Math.pow(10,p-4) + " 万") : Math.pow(10,p));
  }

  D.scatter.forEach(function(pt){
    const c = E("circle", {class:"dot", cx:sx(ax.get(pt)), cy:sy(ay.get(pt)), r:4}, svg);
    bindTip(c, "<b>" + pt.author + "</b><br><span class='m'>" + pt.desc + "…</span><br>" +
             ax.name + " " + fmt(ax.get(pt)) + " · " + ay.name + " " + fmt(ay.get(pt)));
  });

  E("text", {class:"val", x:P.l+iw/2, y:H-6, "text-anchor":"middle"}, svg).textContent = ax.name + "数（对数刻度）";
  E("text", {class:"val", x:12, y:P.t+ih/2, "text-anchor":"middle",
             transform:"rotate(-90 12 " + (P.t+ih/2) + ")"}, svg).textContent = ay.name + "数（对数刻度）";
}
selX.addEventListener("change", renderScatter);
selY.addEventListener("change", renderScatter);

/* ---------- 相关矩阵 ---------- */
function renderCorr(){
  const m = D.spearman.matrix, L = D.spearman.labels;
  let html = "<table class='corr'><tr><th></th>";
  L.forEach(function(l){ html += "<th>" + l + "</th>"; });
  html += "</tr>";
  m.forEach(function(row, i){
    html += "<tr><th>" + L[i] + "</th>";
    row.forEach(function(v, j){
      const a = Math.min(Math.abs(v), 1);
      const bg = i === j ? "#f0f4fb" : "rgba(47,111,235," + (a * 0.26).toFixed(3) + ")";
      html += "<td style='background:" + bg + "'>" + (i === j ? "—" : v.toFixed(2)) + "</td>";
    });
    html += "</tr>";
  });
  html += "</table>";
  document.getElementById("c-corr").innerHTML = html;

  // 相关系数彼此差不多，分不出「赞派 / 存派」；改用比值
  let mn = 1, mx = 0;
  m.forEach(function(row, i){
    row.forEach(function(v, j){ if (i !== j){ mn = Math.min(mn, v); mx = Math.max(mx, v); } });
  });

  renderRatios();

  const rr = {};
  D.ratios.forEach(function(x){ rr[x.label] = x.v; });
  document.getElementById("cap-corr").innerHTML =
    "四个指标的相关系数都在 <b>" + mn.toFixed(2) + "–" + mx.toFixed(2) +
    "</b> 之间，几乎同步涨落——光看相关分不出「赞派」和「存派」。改看比值就清楚了：每 1 个赞平均换来 <b>" +
    rr["收藏 / 点赞"].toFixed(2) + "</b> 个收藏、" + rr["转发 / 点赞"].toFixed(2) +
    " 个转发，只有 <b>" + rr["评论 / 点赞"].toFixed(2) + "</b> 条评论。有 <b>" + D.favOverHalf +
    "%</b> 的视频收藏数超过点赞数的一半，典型动作是「先存下来，回头照着买菜」，而不是在评论区讨论。比值仍是相关，不是因果。";
}

/* 比值图：相关系数彼此太像，只有比值能把「存」和「转」分开 */
function renderRatios(){
  const host = document.getElementById("c-ratios");
  const list = D.ratios;
  const W = chartW(host, 480), rowH = 46;
  const P = {l: Math.round(Math.min(104, W * 0.30)), r: 60, t: 6, b: 24};
  const H = list.length * rowH + P.t + P.b;
  const max = Math.max.apply(null, list.map(function(x){ return x.v; })) || 1;
  host.innerHTML = "";
  const svg = E("svg", {viewBox:"0 0 " + W + " " + H, role:"img", "aria-label":"互动比值"}, host);
  list.forEach(function(x, i){
    const y = P.t + i * rowH;
    const bw = (W - P.l - P.r) * x.v / max;
    E("text", {class:"val", x:P.l-10, y:y+rowH*0.62, "text-anchor":"end", fill:"#3a4350"}, svg).textContent = x.label;
    const r = E("rect", {class:"bar2", x:P.l, y:y+10, width:Math.max(bw,2), height:rowH-22, rx:4}, svg);
    bindTip(r, "<b>" + x.label + "</b><br>中位数 " + x.v.toFixed(3) + "：每 1 个赞对应 " + x.v.toFixed(2) + " 个");
    E("text", {class:"val", x:P.l+Math.max(bw,2)+8, y:y+rowH*0.62}, svg).textContent = x.v.toFixed(2);
  });
  E("text", {class:"val", x:P.l, y:H-6}, svg).textContent = "中位数：每 1 个赞对应的数量";
}

/* ---------- 图 5：作者 ---------- */
function renderAuthors(){
  const host = document.getElementById("c-authors");
  host.innerHTML = "";
  const list = D.authors.top;
  const max = Math.max.apply(null, list.map(function(x){ return x.n; }));
  const rowH = 26, W = chartW(host, 460);
  const P = {l: Math.round(Math.min(130, W * 0.34)), r: 46, t: 8, b: 26};
  const H = list.length * rowH + P.t + P.b;
  const svg = E("svg", {viewBox:"0 0 " + W + " " + H, role:"img", "aria-label":"高产作者"}, host);
  list.forEach(function(x, i){
    const y = P.t + i * rowH;
    const bw = (W - P.l - P.r) * x.n / max;
    E("text", {class:"val", x:P.l-10, y:y+rowH*0.64, "text-anchor":"end", fill:"#3a4350"}, svg).textContent =
      x.name.length > 10 ? x.name.slice(0, 10) + "…" : x.name;
    const r = E("rect", {class:"bar", x:P.l, y:y+5, width:Math.max(bw,2), height:rowH-12, rx:4}, svg);
    bindTip(r, "<b>" + x.name + "</b><br>" + x.n + " 条视频");
    E("text", {class:"val", x:P.l+Math.max(bw,2)+8, y:y+rowH*0.64}, svg).textContent = x.n;
  });
  E("text", {class:"val", x:P.l, y:H-6}, svg).textContent = "发布条数最多的 " + list.length + " 个账号";
}

function renderAuthorDist(){
  const host = document.getElementById("c-authorDist");
  host.innerHTML = "";
  const list = D.authors.dist;
  const max = Math.max.apply(null, list.map(function(x){ return x.authors; }));
  const W = chartW(host, 480), H = 260, P = {l:46, r:12, t:14, b:56};
  const iw = W - P.l - P.r, ih = H - P.t - P.b;
  const svg = E("svg", {viewBox:"0 0 " + W + " " + H, role:"img", "aria-label":"作者发布条数分布"}, host);
  for (let i = 0; i <= 4; i++){
    const y = P.t + ih - ih * i / 4;
    E("line", {x1:P.l, x2:W-P.r, y1:y, y2:y, stroke:"#eceff3"}, svg);
    E("text", {class:"val", x:P.l-8, y:y+4, "text-anchor":"end"}, svg).textContent = Math.round(max*i/4);
  }
  const bw = iw / list.length;
  list.forEach(function(x, i){
    const bh = ih * x.authors / max;
    const w = bw * 0.6, bx = P.l + bw*i + bw*0.2;
    const r = E("rect", {class:"bar2", x:bx, y:P.t+ih-bh, width:w, height:Math.max(bh,2), rx:4}, svg);
    bindTip(r, "<b>发 " + x.videos + " 条的账号</b><br>" + x.authors + " 个");
    E("text", {class:"val", x:bx+w/2, y:P.t+ih-bh-6, "text-anchor":"middle"}, svg).textContent = x.authors;
    E("text", {class:"val", x:bx+w/2, y:P.t+ih+18, "text-anchor":"middle"}, svg).textContent = x.videos + " 条";
  });
  E("line", {x1:P.l, x2:W-P.r, y1:P.t+ih, y2:P.t+ih, stroke:"#d7dce3"}, svg);
  E("text", {class:"val", x:P.l, y:H-6}, svg).textContent = "每个账号发了几条";
}

/* ---------- 首绘 + 宽度变化时重绘 ---------- */
function renderAll(){
  renderLikes();
  renderDur();
  renderWords();
  renderScatter();
  renderRatios();
  renderAuthors();
  renderAuthorDist();
}

renderCorr();   // 相关矩阵是 HTML 表格 + 文字，不依赖宽度，只画一次
renderAll();

let resizeTimer = null;
window.addEventListener("resize", function(){
  clearTimeout(resizeTimer);
  resizeTimer = setTimeout(renderAll, 160);
});

document.getElementById("cap-authors").innerHTML =
  "高产账号也只有 <b>" + (D.authors.top[0] ? D.authors.top[0].n : 0) + " 条</b>，第一名只占全部的 <b>" +
  D.kpi.top1Share + "%</b>。右边那张图是长尾的形状：绝大多数账号只发过 1 条。" +
  "这对做内容分析是好事——样本不是被少数大号支配的，但反过来也意味着单个账号的粉丝效应解释不了数据里的差异。";
</script>
</body>
</html>
"""

# ---------------------------------------------------------------------------
# 七、把数据塞进模板并写出
# ---------------------------------------------------------------------------

_out_dir = os.path.dirname(OUT)
if _out_dir:
    os.makedirs(_out_dir, exist_ok=True)

subset = df["发布时间"].dt.year == 2026
y2026 = int(subset.sum())
pct = round(y2026 / len(df) * 100, 1)
n_authors_txt = str(n_authors)

sub_line = "抓取于 %s · TikHub 抖音搜索 API（V2）· 综合排序 · %d 页翻到底 · 共 %d 条视频 · %d 个账号" % (
    crawled_at, data["meta"]["papers"], data["meta"]["total"], n_authors
)

html = TEMPLATE
html = html.replace("__DATA__", json.dumps(data, ensure_ascii=False))
html = html.replace("__SUB__", sub_line)
html = html.replace("__PAGES__", str(data["meta"]["papers"]))
html = html.replace("__TOTAL__", str(data["meta"]["total"]))
html = html.replace("__Y2026__", str(y2026))
html = html.replace("__PCT__", str(pct) + "%")
html = html.replace("___N___", n_authors_txt)

with io.open(OUT, "w", encoding="utf-8") as f:
    f.write(html)

print("报告已生成：%s（%.1f KB）" % (OUT, os.path.getsize(OUT) / 1024))
print("高频词前 10：%s" % "、".join("%s(%d)" % (x["word"], x["docs"]) for x in words[:10]))
print("作者：%d 个，第一名占 %.1f%%" % (n_authors, top1_share))
