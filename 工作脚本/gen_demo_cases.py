#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
gen_demo_cases.py —— 生成演示页的第二个案例：豆瓣读书（卡片列表）

数据不是编的：直接取开发时从真实站点采下来的样本
  生成产物/示例数据/豆瓣.xlsx   豆瓣读书列表（书名/作者/评分/评价人数/价格）

这个案例要演示的是"没有 table 的页面也能读"：豆瓣卡片列表既没有表头，
也没有"字段：值"的冒号，字段全靠版式认（标题在 h2、作者在 .pub、
评分和人数在 .star、价格单独一行）。

页面与台账由同一份数据生成，差异按位号"挖"出来，答案键一起写出。
手写数据迟早抄错一个字，抄错就会多报一条真差异，演示当场自证不可信。

产出：
  1. 工作脚本/扩展/_dev/mock-douban.html   6 页 × 10 本
  2. 生成产物/示例数据/台账_豆瓣.xlsx       漏录 3、忘删 1、字段 3 → 7 处
  3. 工作脚本/扩展/_dev/demo_cases_answer.json  答案键

用法：
  PYTHONPATH=工作脚本/vendor python 工作脚本/gen_demo_cases.py
"""

import io
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "工作脚本", "vendor"))

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

DEV = os.path.join(ROOT, "工作脚本", "扩展", "_dev")
DATA = os.path.join(ROOT, "生成产物", "示例数据")

PAGE_SIZE_DB = 10           # 2 列 × 5 行，一屏放得下
DB_MISSING = [6, 22, 38]    # 页面有、台账没有（抄漏了）
DB_STALE = [("万历十五年", "黄仁宇", 8.9, 42110, 28.0)]   # 台账有、页面没有（下架没删）
# 字段错：页面值按台账原值推出来（-0.3 / 少一位 / +5 元），保证两边确实不同
DB_FIELD_IDX = {11: "评分", 28: "评价人数", 45: "价格"}


def xlsx(path, headers, rows, widths, number_formats=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    head_fill = PatternFill("solid", fgColor="F2F4F7")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = Font(bold=True, size=11)
        cell.fill = head_fill
        cell.alignment = Alignment(vertical="center")
        ws.column_dimensions[get_column_letter(c)].width = widths[c - 1]
    for r, row in enumerate(rows, 2):
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.alignment = Alignment(vertical="center")
            if number_formats and number_formats.get(c):
                cell.number_format = number_formats[c]
    ws.freeze_panes = "A2"
    wb.save(path)
    return len(rows)


def _clean_score(v):
    """真实抓取里有 80.1 这种把 8.0 和 1 粘在一起的脏值，演示不能带着它出场"""
    v = float(v)
    while v > 10:
        v = round(v / 10, 1)
    return v


def _money(v):
    """价格有三种脏值：「—」「NTD 350」和正常数字。
    缺价的按同类书均价补，台币按 4.5 折算。"""
    s = str(v).strip()
    try:
        return float(s)
    except ValueError:
        pass
    if "NTD" in s.upper():
        try:
            return round(float(s.upper().replace("NTD", "").strip()) / 4.5, 1)
        except ValueError:
            return 58.0
    return 58.0


def load_books():
    """真实样本里有两类不能直接上台的数据：
    「（无书名，作者）」是抓取时标题没取到的残行；还有两本重名的书。
    演示数据宁可少几条，也不能带着残行和重复行出场——那会让工具报出
    「疑似重复」「漏录」这类跟演示设计无关的结论。"""
    raw = json.loads(io.open(os.path.join(DEV, "_douban_rows.json"), encoding="utf-8").read())
    out, seen = [], set()
    for r in raw:
        name = str(r[0]).strip()
        if name.startswith("（无书名") or name in seen:
            continue
        seen.add(name)
        out.append({
            "name": name,
            "author": str(r[1]).strip(),
            "score": _clean_score(r[2]),
            "votes": int(r[3]),
            "price": _money(r[4]),
        })
    return out


def gen_douban():
    books = load_books()
    page_books = [dict(b) for b in books]

    # 字段错：只改页面，台账保留原值
    answer_field = []
    for idx, field in DB_FIELD_IDX.items():
        b = books[idx]
        page_b = page_books[idx]
        if field == "评分":
            page_b["score"] = round(b["score"] - 0.3, 1)
            answer_field.append((b["name"], field, "%.1f" % page_b["score"], "%.1f" % b["score"]))
        elif field == "评价人数":
            page_b["votes"] = max(1, b["votes"] // 10)
            answer_field.append((b["name"], field, str(page_b["votes"]), str(b["votes"])))
        elif field == "价格":
            page_b["price"] = round(b["price"] + 5, 2)
            answer_field.append((b["name"], field, "%.2f元" % page_b["price"], "%.2f" % b["price"]))

    led_books = [dict(b) for i, b in enumerate(books) if i not in set(DB_MISSING)]
    for s in DB_STALE:
        led_books.append({"name": s[0], "author": s[1], "score": s[2], "votes": s[3], "price": s[4]})

    pages = [page_books[i:i + PAGE_SIZE_DB] for i in range(0, len(page_books), PAGE_SIZE_DB)]
    total_pages = len(pages)

    # 卡片结构照豆瓣图书列表来（li > h2 > a 标题 / .pub 作者 / .star 评分+人数 / 价格）：
    # 卡片探测器就是按这套版式认字段的，换成 dl/dt 反而全认成"字段n"。
    pages_html = []
    for pno, chunk in enumerate(pages):
        items = []
        for b in chunk:
            items.append("""      <li class="subject-item">
        <div class="pic"></div>
        <div class="info">
          <h2><a href="#" title="%s">%s</a></h2>
          <div class="pub">作者：%s</div>
          <div class="star">%.1f分<span class="pl">(%s人评价)</span></div>
          <div class="buy"><span class="price">%.2f元</span></div>
        </div>
      </li>""" % (b["name"], b["name"], b["author"], b["score"], format(b["votes"], ","), b["price"]))
        pages_html.append(
            '  <ul class="list page%s" data-page="%d">\n%s\n  </ul>'
            % (" on" if pno == 0 else "", pno + 1, "\n".join(items))
        )

    pager = "".join(
        '<button class="pn%s" data-goto="%d">%d</button>' % (" on" if i == 0 else "", i + 1, i + 1)
        for i in range(total_pages)
    )

    html = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>豆瓣读书 - 新书速递</title>
<style>
  * { box-sizing: border-box; }
  body { margin: 0; background: #fff; color: #111;
    font: 13px/1.6 Helvetica, Arial, "Microsoft YaHei", sans-serif; }
  .top { background: #f0f3f5; border-bottom: 1px solid #e5e9ef; }
  .top .in { max-width: 1080px; margin: 0 auto; height: 44px; display: flex; align-items: center; gap: 16px; padding: 0 14px; }
  .logo { display: flex; align-items: center; gap: 7px; font-size: 15px; font-weight: 700; color: #1f9e4f; }
  .logo i { width: 22px; height: 22px; border-radius: 4px; background: #1f9e4f; display: block; }
  .top .nav { display: flex; gap: 14px; color: #3f4a56; font-size: 13px; }
  .top .nav b { color: #111; }
  .search { margin-left: auto; display: flex; gap: 6px; }
  .search input { height: 26px; width: 170px; border: 1px solid #d5dbe2; border-radius: 3px; padding: 0 8px; font-size: 12px; }
  .search button { height: 26px; padding: 0 12px; border: 1px solid #d5dbe2; background: #fff; border-radius: 3px; cursor: pointer; font-size: 12px; }

  .wrap { max-width: 1080px; margin: 0 auto; padding: 14px 14px 6px; }
  h1 { font-size: 18px; margin: 0 0 2px; }
  .sub { color: #8a9199; font-size: 12px; margin-bottom: 10px; }

  /* 每页 10 本，2 列 5 行 —— 正好一屏。只读可见行的采集不会漏 */
  .list { list-style: none; margin: 0; padding: 0; display: none;
    grid-template-columns: 1fr 1fr; gap: 4px 22px; }
  .list.on { display: grid; }
  .subject-item { display: flex; gap: 12px; padding: 6px 0; border-bottom: 1px dashed #eef1f4; }
  .pic { flex: none; width: 44px; height: 62px; border-radius: 2px;
    background: linear-gradient(140deg, #33475b, #5b7c99); }
  .info { min-width: 0; flex: 1; }
  .info h2 { margin: 0; font-size: 14px; font-weight: 500; line-height: 1.5;
    overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .info h2 a { color: #1f9e4f; text-decoration: none; }
  .info h2 a:hover { text-decoration: underline; }
  .pub { color: #8a9199; font-size: 12px; margin-top: 1px;
    overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .star { margin-top: 1px; }
  .star { color: #f5a623; font-size: 12.5px; font-weight: 700; }
  .star .pl { color: #9aa1a9; font-size: 11.5px; font-weight: 400; margin-left: 4px; }
  .buy .price { color: #c8342f; font-size: 12px; }

  .pager { display: flex; align-items: center; gap: 4px; margin: 10px 0 14px; justify-content: center; }
  .pager button { min-width: 30px; height: 27px; padding: 0 9px; border: 1px solid #e0e4ea;
    background: #fff; border-radius: 3px; cursor: pointer; font-size: 12.5px; color: #3f4a56; }
  .pager button:hover:not(:disabled) { border-color: #1f9e4f; color: #1f9e4f; }
  .pager button.on { background: #1f9e4f; border-color: #1f9e4f; color: #fff; }
  .pager button:disabled { opacity: .45; cursor: not-allowed; }
  .pager .info { color: #8a9199; font-size: 12px; margin: 0 8px; }
</style>
</head>
<body>
<div class="top">
  <div class="in">
    <span class="logo"><i></i>豆瓣读书</span>
    <div class="nav"><span>首页</span><span>书影音</span><b>新书速递</b><span>分类</span><span>排行榜</span></div>
    <div class="search"><input placeholder="搜索书名、作者、出版社"><button>搜索</button></div>
  </div>
</div>

<div class="wrap">
  <h1>新书速递</h1>
  <div class="sub">共 %d 本 / 分 %d 页，每页 10 本 · 演示用的本地副本，不联网</div>
%s
  <div class="pager">
    <button id="prev">上一页</button>
    <span class="info">第 <b id="cur">1</b> / <b id="all">%d</b> 页</span>
    %s
    <button id="next">下一页</button>
  </div>
</div>

<script>
(function () {
  var PAGE = %d, cur = 0;
  var pages = [].slice.call(document.querySelectorAll('.list'));
  var nums = [].slice.call(document.querySelectorAll('.pager button[data-goto]'));
  function render() {
    pages.forEach(function (p, i) { p.classList.toggle('on', i === cur); });
    nums.forEach(function (b, i) { b.classList.toggle('on', i === cur); });
    document.getElementById('cur').textContent = cur + 1;
    document.getElementById('prev').disabled = cur === 0;
    document.getElementById('next').disabled = cur === PAGE - 1;
    window.scrollTo(0, 0);
  }
  document.getElementById('prev').onclick = function () { if (cur > 0) { cur--; render(); } };
  document.getElementById('next').onclick = function () { if (cur < PAGE - 1) { cur++; render(); } };
  nums.forEach(function (b) { b.onclick = function () { cur = parseInt(b.dataset.goto, 10) - 1; render(); }; });
  render();
})();
</script>
</body>
</html>
""" % (len(page_books), total_pages, "\n".join(pages_html), total_pages, pager, total_pages)

    out_html = os.path.join(DEV, "mock-douban.html")
    io.open(out_html, "w", encoding="utf-8", newline="\n").write(html)

    headers = ["书名", "作者", "评分", "评价人数", "价格(元)"]
    # 台账里评分写成「8.7分」、价格写成「118.00元」：真实台账常常就是这么录的。
    # 两边写法一致，才不会被整列判成"只是写法不同"（那样结果里会多出几十条噪声）。
    led = [[b["name"], b["author"], "%.1f" % b["score"], b["votes"], "%.2f元" % b["price"]] for b in led_books]
    n = xlsx(os.path.join(DATA, "台账_豆瓣.xlsx"), headers, led, [30, 20, 10, 12, 11])

    answer = []
    for i in DB_MISSING:
        b = books[i]
        answer.append({"type": "漏录", "key": b["name"],
                       "sys": "%s / %s / %.1f分 / %s人评价 / %.2f元" % (
                           b["name"], b["author"], b["score"], format(b["votes"], ","), b["price"]),
                       "led": "没有这一本"})
    for s in DB_STALE:
        answer.append({"type": "忘删", "key": s[0], "sys": "页面上没有",
                       "led": "%s / %s / %s分 / %s人评价 / %.2f元" % (s[0], s[1], s[2], format(s[3], ","), s[4])})
    for name, field, page_v, led_v in answer_field:
        answer.append({"type": "字段不一致", "key": name, "field": field, "sys": page_v, "led": led_v})

    return {"id": "douban", "page": "mock-douban.html", "html": out_html,
            "ledger": os.path.join(DATA, "台账_豆瓣.xlsx"), "ledgerRows": n,
            "pageRows": len(page_books), "pages": total_pages, "answer": answer}


def main():
    db = gen_douban()
    out = os.path.join(DEV, "demo_cases_answer.json")
    io.open(out, "w", encoding="utf-8", newline="\n").write(
        json.dumps({db["id"]: {"page": db["page"], "pageRows": db["pageRows"],
                               "ledgerRows": db["ledgerRows"], "answer": db["answer"]}},
                   ensure_ascii=False, indent=1) + "\n")
    print("豆瓣：页面 %d 本 / %d 页，台账 %d 行，差异 %d 处"
          % (db["pageRows"], db["pages"], db["ledgerRows"], len(db["answer"])))
    print("答案键：", out)


if __name__ == "__main__":
    main()
