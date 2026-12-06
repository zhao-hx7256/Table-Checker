#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
gen_demo_data.py —— 生成 240 条工单的演示数据（页面 + 台账 + 答案键）

为什么要生成而不是手写：
  演示要的是"量大、看着像真的、差异位置确定"。
  240 条手写必然抄错字，抄错就会让核对结果多出几条真差异
  （演示页说 14 处，工具报 16 处，等于自证不可信）。
  所以页面和台账都从同一份数据生成，差异只在生成时按位号"挖"出来。

产出：
  1. 工作脚本/扩展/_dev/mock-gongdan.html   页面（24 页 × 10 条 = 240 条）
  2. 生成产物/示例数据/台账_模拟.xlsx        台账（238 条：漏录 5 条不在，忘删 3 条多出来）
  3. 工作脚本/扩展/_dev/demo_answer.json     答案键（差异清单，供校验脚本比对）

差异设计（共 14 处）：
  漏录 5    页面有、台账没有       —— 志愿者抄漏
  忘删 3    台账有、页面没有       —— 上月工单没清
  状态 4    两页都有、状态不一致   —— 抄的时候还没办结
  单位 2    两页都有、承办单位不一致

用法：
  PYTHONPATH=工作脚本/vendor python 工作脚本/gen_demo_data.py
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

TOTAL = 240
PAGE_SIZE = 10

LOCS = [
    "东关村", "西关社区", "南街社区", "北园村", "十里铺村",
    "柳树屯村", "双桥村", "杨家湾村", "马坊村", "田家庄村",
    "新华社区", "育才社区", "建设社区", "文化社区", "工业园社区",
]

# (承办单位, 诉求内容模板)。{loc} 会被地点替换。
TEMPLATES = [
    ("住建局", "{loc}主干道路灯连续三晚不亮，夜间出行不安全"),
    ("住建局", "{loc}老旧小区改造施工围挡占道，居民通行不便"),
    ("住建局", "{loc}小区井盖缺失，担心小孩掉下去"),
    ("住建局", "{loc}居民楼外墙保温层脱落，砸到过路行人"),
    ("住建局", "{loc}燃气管道改造挖开路面两个月未回填"),
    ("住建局", "{loc}电梯故障停运一周，老人上下楼困难"),
    ("城管局", "{loc}早市摊贩占道经营，行人只能走机动车道"),
    ("城管局", "{loc}垃圾中转站清运不及时，异味很大"),
    ("城管局", "{loc}渣土车夜间遗撒，路面全是泥"),
    ("城管局", "{loc}沿街广告牌破损悬挂，有掉落风险"),
    ("城管局", "{loc}公厕长期锁门不对外开放"),
    ("水务局", "{loc}自来水连续停水三天，未提前通知"),
    ("水务局", "{loc}供水管道爆裂，路面塌陷积水"),
    ("水务局", "{loc}河道漂浮垃圾堆积，气味难闻"),
    ("水务局", "{loc}汛期排水沟堵塞，雨天积水半米深"),
    ("教育局", "{loc}小学学区划分范围咨询"),
    ("教育局", "{loc}学校门口上下学时段交通拥堵"),
    ("教育局", "{loc}课后服务收费标准不透明"),
    ("教育局", "{loc}幼儿园违规收取建园费"),
    ("民政局", "{loc}低保申请提交两个月没有结果"),
    ("民政局", "{loc}养老院护理服务不到位"),
    ("民政局", "{loc}殡葬服务收费项目不公示"),
    ("农业农村局", "{loc}灌溉渠淤堵，下游三百亩地浇不上水"),
    ("农业农村局", "{loc}农机购置补贴迟迟未到账"),
    ("农业农村局", "{loc}土地流转合同到期后承租方不归还"),
    ("市场监管局", "{loc}超市售卖过期食品"),
    ("市场监管局", "{loc}农贸市场商户短斤少两"),
    ("市场监管局", "{loc}餐饮店无证经营，后厨卫生差"),
    ("交通局", "{loc}公交线路调整后村民出行不便"),
    ("交通局", "{loc}村道坑槽连片，车辆通行困难"),
    ("交通局", "{loc}出租车拒载并绕路多收费"),
    ("卫健委", "{loc}卫生室常用药短缺，慢病患者跑县城"),
    ("卫健委", "{loc}医保报销材料反复要求补交"),
    ("人社局", "{loc}工地拖欠农民工工资三个月"),
    ("人社局", "{loc}社保关系转移接续办理超期"),
    ("生态环境局", "{loc}养殖场粪污直排，周边气味刺鼻"),
    ("生态环境局", "{loc}建筑工地夜间施工噪音扰民"),
    ("生态环境局", "{loc}砂石厂扬尘严重，附近住户不敢开窗"),
    ("城关镇", "{loc}邻里宅基地界址纠纷，多次调解未果"),
    ("城关镇", "{loc}村道排水沟堵塞，雨水倒灌进院子"),
    ("城关镇", "{loc}危房改造申请材料要求不明确"),
    ("城关镇", "{loc}五保户冬季取暖用煤无人配送"),
]

PREFIX = ["138", "139", "135", "136", "137", "150", "151", "158", "159", "186", "188", "133"]

STATUS_BY_MOD = [(0, "待处理"), (1, "待处理"), (2, "处理中"), (3, "处理中"),
                 (4, "处理中"), (5, "处理中"), (6, "已提交"), (7, "已提交")]

# ---- 差异位号（按总序号，从 0 起）-----------------------------------------
MISSING_IDX = [40, 66, 101, 122, 143]           # 页面有、台账漏抄
STATUS_DIFF_IDX = [26, 89, 131, 205]            # 状态不一致
UNIT_DIFF_IDX = [94, 172]                       # 承办单位不一致
# 忘删的 3 条：上月遗留，只存在于台账
STALE = [
    ["GD20241028003", "13904412287", "城区主次干道果皮箱破损集中更换", "城管局", "已办结"],
    ["GD20241029006", "13604425531", "国庆假期景区周边秩序维护值守", "交通局", "已办结"],
    ["GD20241030002", "15804426640", "秋收期间秸秆禁烧巡查", "生态环境局", "已办结"],
]

OTHER_UNIT = {"住建局": "城管局", "城管局": "住建局", "水务局": "城关镇",
              "交通局": "城关镇", "农业农村局": "水务局"}


def status_of(i):
    for m, s in STATUS_BY_MOD:
        if i % 20 == m:
            return s
    return "已办结"


def build_orders():
    rows = []
    for i in range(TOTAL):
        day = i // 8 + 1
        seq = i % 8 + 1
        oid = "GD202411%02d%03d" % (day, seq)
        t = i % len(TEMPLATES)
        unit, tpl = TEMPLATES[t]
        loc = LOCS[(t * 5 + (i // len(TEMPLATES)) * 2) % len(LOCS)]
        text = tpl.replace("{loc}", loc)
        phone = PREFIX[i % len(PREFIX)] + "%08d" % ((i * 8191 + 1234567) % 100000000)
        rows.append([oid, phone, text, unit, status_of(i)])
    return rows


def build_ledger(page_rows):
    led = []
    for i, r in enumerate(page_rows):
        if i in MISSING_IDX:
            continue                      # 漏录：台账里没有
        row = list(r)
        if i in STATUS_DIFF_IDX:
            row[4] = "处理中" if r[4] == "已办结" else "已办结"
        if i in UNIT_DIFF_IDX:
            row[3] = OTHER_UNIT.get(r[3], "城关镇")
        led.append(row)
    led.extend([list(s) for s in STALE])
    led.sort(key=lambda x: x[0])
    return led


def answer_key(page_rows, led_rows):
    led_map = {r[0]: r for r in led_rows}
    page_map = {r[0]: r for r in page_rows}
    items = []
    for i in MISSING_IDX:
        r = page_rows[i]
        items.append({"kind": "漏录", "id": r[0], "sys": r[4], "led": None,
                      "text": r[2], "note": "页面有这条，台账里没有"})
    for r in STALE:
        items.append({"kind": "忘删", "id": r[0], "sys": None, "led": r[4],
                      "text": r[2], "note": "台账里还留着上月已办结的工单"})
    for i in STATUS_DIFF_IDX:
        r = page_rows[i]
        items.append({"kind": "状态不一致", "id": r[0], "sys": r[4],
                      "led": led_map[r[0]][4], "text": r[2], "note": "抄台账时还没办结"})
    for i in UNIT_DIFF_IDX:
        r = page_rows[i]
        items.append({"kind": "承办单位不一致", "id": r[0], "sys": r[3],
                      "led": led_map[r[0]][3], "text": r[2], "note": "承办单位抄错"})
    for it in items:
        assert (it["sys"] is None) != (it["led"] is None) or it["sys"] != it["led"], it
    return items


def write_page(page_rows):
    js_rows = ",\n".join(
        '    [%s]' % ", ".join(json.dumps(c, ensure_ascii=False) for c in r)
        for r in page_rows
    )
    html = PAGE_HEAD + PAGE_BODY.replace("__ROWS__", js_rows) \
        .replace("__TOTAL__", str(len(page_rows))) \
        .replace("__PAGES__", str((len(page_rows) + PAGE_SIZE - 1) // PAGE_SIZE)) \
        .replace("__SIZE__", str(PAGE_SIZE))
    p = os.path.join(DEV, "mock-gongdan.html")
    io.open(p, "w", encoding="utf-8", newline="\n").write(html)
    return p


def write_ledger(led_rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "11月台账"
    ws["A1"] = "XX镇 12345 便民服务热线工单台账"
    ws["A1"].font = Font(size=14, bold=True)
    ws.merge_cells("A1:E1")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws["A2"] = "统计周期：2024-11-01 至 2024-11-30　单位：件"
    ws["A2"].font = Font(size=10, color="595959")
    ws.merge_cells("A2:E2")

    head = ["工单编号", "来电号码", "诉求内容", "承办单位", "办理状态"]
    for c, name in enumerate(head, 1):
        cell = ws.cell(row=3, column=c, value=name)
        cell.font = Font(bold=True, size=10)
        cell.fill = PatternFill("solid", fgColor="DDEBF7")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r, row in enumerate(led_rows, 4):
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = Font(size=10)
            cell.alignment = Alignment(vertical="center",
                                       horizontal="center" if c in (1, 2, 4, 5) else "left")

    for c, w in enumerate([17, 14, 52, 12, 10], 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "A4"

    p = os.path.join(DATA, "台账_模拟.xlsx")
    wb.save(p)
    return p


PAGE_HEAD = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>便民服务热线工单管理系统</title>
<style>
  * { box-sizing: border-box; }
  body {
    margin: 0; background: #f0f2f5; color: #1f2329;
    font: 14px/1.6 "Microsoft YaHei", "PingFang SC", system-ui, sans-serif;
  }
  .topbar {
    height: 56px; background: #1a5fb4; color: #fff;
    display: flex; align-items: center; padding: 0 24px; gap: 14px;
  }
  .topbar .logo {
    width: 28px; height: 28px; border-radius: 6px; background: rgba(255,255,255,.22);
    display: grid; place-items: center; font-size: 13px; font-weight: 700;
  }
  .topbar h1 { font-size: 16px; font-weight: 500; margin: 0; letter-spacing: .5px; }
  .topbar .who { margin-left: auto; font-size: 13px; opacity: .85; }

  .wrap { padding: 14px 24px 28px; max-width: 1180px; margin: 0 auto; }

  .filters {
    background: #fff; border-radius: 8px; padding: 12px 16px;
    display: flex; gap: 12px; align-items: center; flex-wrap: wrap;
    box-shadow: 0 1px 2px rgba(0,0,0,.04);
  }
  .filters label { font-size: 13px; color: #646a73; }
  .filters input {
    height: 32px; border: 1px solid #d0d3d6; border-radius: 4px;
    padding: 0 10px; font-size: 13px; width: 180px; outline: none;
  }
  .filters input:focus { border-color: #1a5fb4; }
  .btn {
    height: 32px; padding: 0 16px; border-radius: 4px; border: 1px solid #d0d3d6;
    background: #fff; font-size: 13px; cursor: pointer; color: #1f2329;
  }
  .btn.primary { background: #1a5fb4; border-color: #1a5fb4; color: #fff; }
  .btn:disabled { opacity: .45; cursor: not-allowed; }

  .tabs { display: flex; gap: 26px; margin: 12px 2px 0; border-bottom: 1px solid #e5e6eb; }
  .tab {
    padding: 9px 2px 11px; font-size: 14px; color: #646a73; cursor: pointer;
    border-bottom: 2px solid transparent; margin-bottom: -1px;
  }
  .tab.active { color: #1a5fb4; border-bottom-color: #1a5fb4; font-weight: 500; }

  .card {
    background: #fff; border-radius: 8px; margin-top: 12px;
    box-shadow: 0 1px 2px rgba(0,0,0,.04); overflow: hidden;
  }
  /* 不做内部滚动：表格一滚动，只读"屏幕上看得见"的采集就会少读几行，
     演示里会凭空多出一堆"忘删"。每页 10 条正好一屏放得下。 */
  .grid { border-bottom: 1px solid #e5e6eb; }
  table { border-collapse: collapse; width: 100%; }
  thead th {
    background: #f7f8fa; font-weight: 500; font-size: 13px; color: #646a73;
    text-align: left; padding: 10px 12px; border-bottom: 1px solid #e5e6eb;
    white-space: nowrap;
  }
  tbody td {
    padding: 8px 12px; border-bottom: 1px solid #f0f1f3;
    font-size: 13px; vertical-align: middle; white-space: nowrap;
  }
  tbody tr:hover { background: #f7faff; }
  td.mono { font-family: Consolas, "Courier New", monospace; font-size: 12.5px; }
  td.subject { max-width: 330px; overflow: hidden; text-overflow: ellipsis; }

  .tag { display: inline-block; padding: 1px 9px; border-radius: 10px; font-size: 12px; }
  .tag.pending { background: #e8f3ff; color: #1a5fb4; }
  .tag.doing   { background: #fff4e6; color: #b35c00; }
  .tag.done    { background: #e8f8ee; color: #1a7f43; }
  .tag.sent    { background: #f2f3f5; color: #5c6370; }

  .link { color: #1a5fb4; cursor: pointer; text-decoration: none; }
  .link + .link { margin-left: 10px; }

  .pager {
    display: flex; align-items: center; gap: 10px;
    padding: 10px 16px; font-size: 13px; color: #646a73;
  }
  .pager .spacer { margin-left: auto; }

  .mini { margin-top: 12px; background: #fff; border-radius: 8px; overflow: hidden; }
  .mini th, .mini td { padding: 7px 12px; font-size: 13px; }
</style>
</head>
<body>

<div class="topbar">
  <div class="logo">12345</div>
  <h1>便民服务热线工单管理系统</h1>
  <span class="who">当前用户：志愿者小李 · 城关镇</span>
</div>

<div class="wrap">
  <div class="filters">
    <label>工单编号</label><input placeholder="请输入工单编号">
    <label>来电号码</label><input placeholder="请输入来电号码">
    <label>办理状态</label><input placeholder="全部" readonly style="width:104px">
    <button class="btn primary">查询</button>
    <button class="btn">重置</button>
  </div>

  <div class="tabs">
    <div class="tab active">全部</div>
    <div class="tab">待处理</div>
    <div class="tab">处理中</div>
    <div class="tab">已提交</div>
    <div class="tab">已办结</div>
  </div>

  <div class="card">
    <div class="grid" id="grid">
      <table id="orderTable">
        <thead>
          <tr>
            <th style="width:150px">工单编号</th>
            <th style="width:130px">来电号码</th>
            <th>诉求内容</th>
            <th style="width:110px">承办单位</th>
            <th style="width:96px">办理状态</th>
            <th style="width:104px">操作</th>
          </tr>
        </thead>
        <tbody id="tbody"></tbody>
      </table>
    </div>
    <div class="pager">
      <span>共 <b id="total">__TOTAL__</b> 条，第 <b id="curPage">1</b>/<b id="pageCount">__PAGES__</b> 页</span>
      <span class="spacer"></span>
      <button class="btn" id="prev">上一页</button>
      <button class="btn" id="next">下一页</button>
    </div>
  </div>

  <table class="mini">
    <thead><tr><th>日期</th><th>新增</th><th>办结</th><th>超期</th></tr></thead>
    <tbody>
      <tr><td>11-28</td><td>8</td><td>5</td><td>1</td></tr>
      <tr><td>11-29</td><td>8</td><td>6</td><td>0</td></tr>
      <tr><td>11-30</td><td>8</td><td>4</td><td>2</td></tr>
    </tbody>
  </table>
</div>

<script>
"""

PAGE_BODY = """  // 系统里的全部工单（页面上的真实文本，扩展读 DOM 拿到的就是这些）
  const ORDERS = [
__ROWS__
  ];

  const PAGE_SIZE = __SIZE__;
  const pages = Math.ceil(ORDERS.length / PAGE_SIZE);
  let current = 1;

  const tagClass = (s) => {
    if (s === "待处理") return "pending";
    if (s === "已办结") return "done";
    if (s === "已提交") return "sent";
    return "doing";
  };

  function render() {
    const start = (current - 1) * PAGE_SIZE;
    const slice = ORDERS.slice(start, start + PAGE_SIZE);
    document.getElementById("tbody").innerHTML = slice.map((o) => `
      <tr>
        <td class="mono">${o[0]}</td>
        <td class="mono">${o[1]}</td>
        <td class="subject" title="${o[2]}">${o[2]}</td>
        <td>${o[3]}</td>
        <td><span class="tag ${tagClass(o[4])}">${o[4]}</span></td>
        <td><a class="link">详情</a><a class="link">办理</a></td>
      </tr>`).join("");

    document.getElementById("curPage").textContent = current;
    document.getElementById("total").textContent = ORDERS.length;
    document.getElementById("pageCount").textContent = pages;
    document.getElementById("prev").disabled = current <= 1;
    document.getElementById("next").disabled = current >= pages;
  }

  document.getElementById("prev").onclick = () => { if (current > 1) { current--; render(); } };
  document.getElementById("next").onclick = () => { if (current < pages) { current++; render(); } };

  render();
</script>
</body>
</html>
"""


def main():
    page = build_orders()
    led = build_ledger(page)
    key = answer_key(page, led)
    p1 = write_page(page)
    p2 = write_ledger(led)
    p3 = os.path.join(DEV, "demo_answer.json")
    io.open(p3, "w", encoding="utf-8", newline="\n").write(
        json.dumps({"page": len(page), "ledger": len(led), "items": key},
                   ensure_ascii=False, indent=1) + "\n")

    kinds = {}
    for it in key:
        kinds[it["kind"]] = kinds.get(it["kind"], 0) + 1
    print("页面 %d 条 / 台账 %d 条" % (len(page), len(led)))
    print("差异 %d 处：%s" % (len(key), kinds))
    print("  →", p1)
    print("  →", p2)
    print("  →", p3)

    print("\n答案表 HTML 片段（贴进 docs/demo/index.html）：")
    for it in key:
        t = it.get("text") or ""
        t = t[:19] + "…" if len(t) > 20 else t
        sysv = "没有这一行" if it["sys"] is None else "%s · %s" % (t, it["sys"])
        ledv = "没有这一行" if it["led"] is None else "%s · %s" % (t, it["led"])
        print('<tr>\n  <td><span class="pill %s">%s</span></td>\n  <td><code>%s</code></td>\n'
              '  <td>%s</td>\n  <td>%s</td>\n</tr>' % (
                  {"漏录": "miss", "忘删": "extra"}.get(it["kind"], "diff"),
                  it["kind"], it["id"], sysv, ledv))


if __name__ == "__main__":
    main()
