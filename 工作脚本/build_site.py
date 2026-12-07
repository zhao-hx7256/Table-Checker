#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
build_site.py —— 把扩展的真实源码与素材同步进作品集站点（docs/）

为什么要这个脚本：
  demo 页面跑的是「和发布包完全一致」的 src/*.js，不是另写的一套演示界面。
  但站点目录需要能独立部署（GitHub Pages 只发布 docs/），所以必须有一份副本。
  手工复制两份代码，用不了多久就会漂移；这里每次从源目录重新生成。

用法：
  python 工作脚本/build_site.py
"""

import base64
import io
import json
import os
import re
import shutil

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXT = os.path.join(ROOT, "工作脚本", "扩展")
DOCS = os.path.join(ROOT, "docs")
DEMO = os.path.join(DOCS, "demo")


def read(p):
    return io.open(p, encoding="utf-8").read()


def write(p, s):
    d = os.path.dirname(p)
    if d and not os.path.isdir(d):
        os.makedirs(d)
    io.open(p, "w", encoding="utf-8", newline="\n").write(s)


def script_files():
    """从 background.js 里读注入顺序 —— 单一事实来源，避免手工维护两份清单"""
    s = read(os.path.join(EXT, "src", "background.js"))
    m = re.search(r"const FILES\s*=\s*\[(.*?)\];", s, re.S)
    if not m:
        raise SystemExit("没找到 FILES 清单")
    return re.findall(r'"([^"]+\.js)"', m.group(1))


def sync_src():
    dst = os.path.join(DEMO, "ext", "src")
    if os.path.isdir(dst):
        shutil.rmtree(dst)
    n = 0
    for name in script_files():
        src = os.path.join(EXT, name)
        if not os.path.isfile(src):
            raise SystemExit("脚本清单里的文件不存在: " + name)
        out = os.path.join(DEMO, "ext", name)
        os.makedirs(os.path.dirname(out), exist_ok=True)
        shutil.copyfile(src, out)
        n += 1
    return n


def sync_manifest():
    shutil.copyfile(
        os.path.join(EXT, "manifest.json"),
        os.path.join(DEMO, "ext", "manifest.json"),
    )


def sync_system_page():
    """模拟业务系统页面：demo 的 iframe 直接加载它"""
    shutil.copyfile(
        os.path.join(EXT, "_dev", "mock-gongdan.html"),
        os.path.join(DEMO, "system.html"),
    )
    # 第二个案例：豆瓣读书（卡片列表）
    shutil.copyfile(
        os.path.join(EXT, "_dev", "mock-douban.html"),
        os.path.join(DEMO, "system-douban.html"),
    )


def build_ledger():
    """把演示台账内联成 base64 —— 让 demo 零网络请求，file:// 打开也能跑"""
    return build_cases()


def build_videos():
    """
    两个真实站点的操作录屏：把转码产物复制进 docs/demo/assets/。

    为什么不是原片：原片是 2558×1522、16Mbps 的屏幕录制，一条 120~150MB，
    GitHub 单文件上限 100MB 推不上去；而且原片带着浏览器标签栏（上面有别的项目名）。
    这里的版本已经裁掉工具栏、缩到 1440 宽、CRF 26，一条 2~3MB。
    """
    src_dir = os.path.join(EXT, "_dev", "out_video", "enc")
    dst_dir = os.path.join(DEMO, "assets")
    if not os.path.isdir(dst_dir):
        os.makedirs(dst_dir)
    total = 0
    for tag in ("ths", "nbs"):
        for src_name, dst_name in (
            ("c_%s.mp4" % tag, "%s.mp4" % tag),
            ("poster_%s.jpg" % tag, "%s.jpg" % tag),
        ):
            src = os.path.join(src_dir, src_name)
            if not os.path.isfile(src):
                raise SystemExit("缺少转码产物：%s" % src)
            shutil.copyfile(src, os.path.join(dst_dir, dst_name))
            total += os.path.getsize(src)
    return total


def _b64(p):
    return base64.b64encode(open(p, "rb").read()).decode("ascii")


def _load_json(p):
    return json.loads(io.open(p, encoding="utf-8").read())


def build_cases():
    """
    把两个案例的台账、答案表、文案打成一个 cases.data.js。

    为什么不是两套页面：演示的重点是"同一套面板，换一个形态的页面还能读"，
    所以案例切换只换 iframe 与台账，面板代码一个字不改。
    """
    dev = os.path.join(EXT, "_dev")
    sample = os.path.join(ROOT, "生成产物", "示例数据")

    gd_key = _load_json(os.path.join(dev, "demo_answer.json"))
    db_key = _load_json(os.path.join(dev, "demo_cases_answer.json"))

    def gd_rows():
        out = []
        for it in gd_key["items"]:
            out.append({
                "type": it["kind"],
                "key": it["id"],
                "sys": ((it.get("text") or "") + " · " + (it.get("sys") or "")).strip(" ·"),
                "led": it.get("led") or None,
            })
        return out

    def db_rows():
        return [{"type": a["type"], "key": a["key"], "sys": a.get("sys") or "", "led": a.get("led") or ""}
                for a in db_key["douban"]["answer"]]

    cases = {
        "order": ["gongdan", "douban", "ths", "nbs"],
        "data": {
            "gongdan": {
                "name": "便民热线工单",
                "short": "工单表格",
                "url": "ggfw.example.gov.cn/order/list",
                "sys": "system.html",
                "title": "在一个模拟的政务工单系统里，完整走一遍核对",
                "lead": "网页上是 240 条工单，分 24 页；Excel 台账里是 238 条，还有 3 条是上个月没清掉的旧单。"
                        "点几下，看它把两边的漏录、忘删、字段不一致逐条挑出来。",
                "steps": [
                    "点「采集本页并预览」，看一眼行列对不对",
                    "关掉预览，在页面上点「下一页」，每翻一页它自己跟读",
                    "翻到第 24 页点「翻完了，去确认」，再点「确认采集并进入核对」",
                ],
                "answerTitle": "这次演示埋了 14 处差异，你可以逐条核对",
                "answerSub": "页面 240 条、台账 238 条，差的不只是条数：有 5 条抄漏了，有 3 条上月旧单忘了删，"
                             "还有 6 条编号对得上但字段对不上。工具应该不多不少地找出下面这 14 条——如果它报出别的，那就是误报。",
                "keyLabel": "工单编号",
                "autoNote": "点一下，自动把上面三步走一遍（24 页全翻完，约 35 秒）；也可以不点它，自己一步步手动体验。",
                "ledger": {"name": "台账_模拟.xlsx", "b64": _b64(os.path.join(sample, "台账_模拟.xlsx"))},
                "answer": gd_rows(),
            },
            "douban": {
                "name": "豆瓣读书",
                "short": "卡片列表",
                "url": "book.douban.com/subject/new",
                "sys": "system-douban.html",
                "title": "换成一张没有表格的页面：豆瓣读书列表",
                "lead": "这个页面没有表头、没有「字段：值」，一本书就是一张卡片：书名在标题上，作者在下面，"
                        "评分和评价人数挤在一行，价格单独一行。55 本书分 6 页，台账里只有 53 本——"
                        "看它能不能只靠版式把这些字段认出来。",
                "steps": [
                    "点「采集本页并预览」，看它认出的 5 列对不对",
                    "关掉预览，点页面上的「下一页」，一直翻到第 6 页",
                    "点「翻完了，去确认」，再点「确认采集并进入核对」",
                ],
                "answerTitle": "这次埋了 7 处差异",
                "answerSub": "页面 55 本、台账 53 本：3 本抄漏了，1 本下架了没删，还有 3 本的评分、评价人数、价格录错了。"
                             "卡片页没有编号列，它得靠书名对齐——同名书、写错一个字都会露馅。",
                "keyLabel": "书名",
                "autoNote": "点一下，自动把上面三步走一遍（6 页全翻完，约 18 秒）；也可以不点它，自己一步步手动体验。",
                "ledger": {"name": "台账_豆瓣.xlsx", "b64": _b64(os.path.join(sample, "台账_豆瓣.xlsx"))},
                "answer": db_rows(),
            },

            # ---------------- 下面两个不是仿真页，是真实站点上的录屏 ----------------
            # 真实站点禁止被 iframe 嵌入（X-Frame-Options / CSP），跨域后也读不到 DOM，
            # 所以没法"现场跑"。退一步：把用发布版扩展在真实页面上的操作录下来，
            # 裁掉浏览器工具栏后嵌进来。这比再造一个仿真页诚实——它没法被我"摆拍"。
            "ths": {
                "kind": "video",
                "name": "同花顺 F10",
                "short": "横向宽表",
                "url": "basic.10jqka.com.cn/601318/finance.html",
                "tagLabel": "真实站点 · 录屏",
                "src": "assets/ths.mp4",
                "poster": "assets/ths.jpg",
                "duration": "1 分 12 秒",
                "title": "同花顺 F10：23 个年度横着排，左边的科目列不动",
                "lead": "这是真实站点上的录屏，不是我造的页面。财务指标表一年一列，23 个年度横着铺开，"
                        "得拖底部的滚动条才看得全；左边「科目」那一列始终钉在原地。"
                        "页面自己会随窗口变形，表格也不会给你一个「标准表头」——它得自己认。",
                "steps": [
                    "看表头：不是「字段名」，是一串年份，从 2025 一路排到 2003",
                    "看写法：页面写「1,347.78亿」，台账写「1347.78 亿元」，数字其实一样",
                    "看结论：真正对不上的只有一处，其余 65 处是写法不同",
                ],
                "answerTitle": "这一段里，它只报了 1 处真差异",
                "answerSub": "另外 65 处是千分位、单位、全角括号这类写法差异，它没有当成差异报出来。"
                             "这类工具最容易做错的地方，就是把上千个格式不一致全推给人——那样人干脆就不看了。"
                             "面板上还挂着 2 条「要留意」，是它自己拿不准的地方：宁可多标一条，也不替你拍板。",
                "note": "录屏没有预埋答案，也没有剪过顺序。页面是当天打开的同花顺 F10（中国平安 601318），"
                        "台账是手上真实的「表头冻结+左右滑动翻页+全部.xlsx」。报表里的数字是公开数据，"
                        "浏览器工具栏已经裁掉，不涉及任何账号信息。",
                "autoNote": "",
                "ledger": None,
                "answer": [],
            },
            "nbs": {
                "kind": "video",
                "name": "国家统计局",
                "short": "月度统计表",
                "url": "data.stats.gov.cn/easyquery.htm?cn=A01",
                "tagLabel": "真实站点 · 录屏",
                "src": "assets/nbs.mp4",
                "poster": "assets/nbs.jpg",
                "duration": "58 秒",
                "title": "国家统计局：表头是月份，指标还分了三层",
                "lead": "真实站点录屏。左边是一棵指标树，「交通运输量」底下挂着货运量、货物周转量、"
                        "旅客运输量……右边是「2026年10月」「2026年9月」这样的月份列。"
                        "表头是时间不是字段名，指标名还带圈号和缩进——这两件事它都得先想明白。",
                "steps": [
                    "看左边：指标名带缩进和①②③，同名的「货运量」在不同父类下是两个东西",
                    "看表头：「2026年10月」在台账里写的是「2026-10-01」，得对上才算同一列",
                    "看态度：面板先说「本页 15 条」，没采齐就不让你下结论",
                ],
                "answerTitle": "真实数据不会给你一份干净的答案",
                "answerSub": "这段录屏里没有埋点：页面上有多少行、台账里有多少行，都是当时真实的样子。"
                             "所以面板上出现的不是「14 处差异」这种漂亮数字，而是「本页 15 条」「已采集几条」，"
                             "以及它拿不准的那几项——先标出来，而不是替你拍板。",
                "note": "用发布版扩展（v0.22.0）在 data.stats.gov.cn 上实拍，台账是「国家统计局.xlsx」。"
                        "统计局页面上的数字是公开统计口径，录屏同样裁掉了浏览器工具栏。",
                "autoNote": "",
                "ledger": None,
                "answer": [],
            },
        },
    }

    js = (
        "/* 自动生成，勿改。案例：台账 + 答案表 + 文案；由 build_site.py 产出 */\n"
        "window.DEMO_CASES = %s;\n" % json.dumps(cases, ensure_ascii=False, indent=1)
    )
    write(os.path.join(DEMO, "cases.data.js"), js)
    return len(cases["order"])


def main():
    n = sync_src()
    sync_manifest()
    sync_system_page()
    ncase = build_ledger()
    vbytes = build_videos()
    print("同步脚本 %d 个" % n)
    print("案例 %d 个（台账已内联，答案表已就绪）" % ncase)
    print("录屏 %d 字节（%.1f MB）" % (vbytes, vbytes / 1048576.0))
    print("模拟系统页已就位")
    # 旧的单案例文件不再生成，留着会和 cases.data.js 打架
    old = os.path.join(DEMO, "ledger.data.js")
    if os.path.isfile(old):
        os.remove(old)
    # 脚本清单也落一份，demo 页据此动态加载
    files = script_files()
    write(
        os.path.join(DEMO, "ext", "scripts.json"),
        json.dumps(files, ensure_ascii=False, indent=1) + "\n",
    )
    # 再落一份 .js 版：demo 页用 <script src> 读它，这样 file:// 直接打开也能跑
    write(
        os.path.join(DEMO, "ext", "scripts.js"),
        "/* 自动生成，勿改。来源：background.js 的 FILES 清单 */\n"
        "window.GD_FILES = %s;\n" % json.dumps(files, ensure_ascii=False, indent=1),
    )
    print("完成")


if __name__ == "__main__":
    main()
