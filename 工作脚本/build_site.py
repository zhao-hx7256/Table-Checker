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
        "order": ["gongdan", "douban"],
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
                "autoNote": "自动按下面三步点一遍，会把 24 页翻完，约 35 秒；想自己动手就别点它。",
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
                "autoNote": "自动按下面三步点一遍，会把 6 页翻完，约 18 秒；想自己动手就别点它。",
                "ledger": {"name": "台账_豆瓣.xlsx", "b64": _b64(os.path.join(sample, "台账_豆瓣.xlsx"))},
                "answer": db_rows(),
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
    print("同步脚本 %d 个" % n)
    print("案例 %d 个（台账已内联，答案表已就绪）" % ncase)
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
