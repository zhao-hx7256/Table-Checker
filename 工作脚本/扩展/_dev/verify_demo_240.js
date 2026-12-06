/**
 * verify_demo_240.js —— 验证 240 条版本的演示页
 *
 * 只看"面试官点进去会看到什么"：点一键按钮，等它自己跑完，然后数差异。
 * 期望：系统 240 条、台账 238 条、差异 14 条，且与 demo_answer.json 完全一致。
 *
 * 用法：node verify_demo_240.js [端口=9251]
 */

"use strict";

const fs = require("fs");
const path = require("path");
const { CDP } = require("./cdp");

const PORT = process.argv[2] || "9251";
const OUT = path.join(__dirname, "out_demo");
const BASE = process.env.DEMO_URL || "http://127.0.0.1:8770/demo/";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

const KIND = {
  missing_in_ledger: "漏录",
  missing_in_system: "忘删",
  field_mismatch: "字段不一致",
  ambiguous: "待确认",
};

(async () => {
  if (!fs.existsSync(OUT)) fs.mkdirSync(OUT, { recursive: true });
  const tab = await (await fetch(`http://127.0.0.1:${PORT}/json/new?about:blank`, { method: "PUT" })).json();
  const p = await new CDP(tab.webSocketDebuggerUrl).connect();
  await p.send("Runtime.enable");
  await p.send("Page.enable");
  await p.send("Network.enable");
  await p.send("Network.setCacheDisabled", { cacheDisabled: true });
  await p.send("Emulation.setDeviceMetricsOverride", { width: 1440, height: 900, deviceScaleFactor: 1, mobile: false });

  const errors = [];
  p.on("Runtime.exceptionThrown", (e) =>
    errors.push((e.exceptionDetails.exception?.description || e.exceptionDetails.text || "").split("\n")[0]));

  await p.send("Page.navigate", { url: BASE + "?t=" + Date.now() });
  const ev = async (x) =>
    (await p.send("Runtime.evaluate", { expression: x, returnByValue: true, awaitPromise: true })).result.value;

  for (let i = 0; i < 60; i++) {
    const ok = await ev(`(() => { const f = document.getElementById('sys'); const w = f && f.contentWindow;
      return !!(w && w.__GONGDAN_ASSIST); })()`);
    if (ok) break;
    await sleep(300);
  }
  console.log("第 1 页行数:", await ev(`document.getElementById('sys').contentDocument.querySelectorAll('#tbody tr').length`));

  const t0 = Date.now();
  await ev(`document.getElementById('autoBtn').click(), 1`);

  let finished = false;
  for (let i = 0; i < 150; i++) {
    const s = await ev(`(() => {
      const w = document.getElementById('sys').contentWindow;
      const st = w && w.__GONGDAN_ASSIST && w.__GONGDAN_ASSIST._state;
      const btn = document.getElementById('autoBtn');
      return { has: !!(st && st.result), disabled: btn.disabled, label: btn.textContent.trim() };
    })()`);
    if (s.has && !s.disabled) { finished = true; break; }
    if (i % 10 === 0) console.log(`  …${((Date.now() - t0) / 1000).toFixed(0)}s ${s.label}`);
    await sleep(1000);
  }
  console.log(finished ? `跑完，用时 ${((Date.now() - t0) / 1000).toFixed(1)}s` : "❌ 150 秒内没跑完");

  const st = await ev(`
    (() => {
      const w = document.getElementById('sys').contentWindow;
      const s = w.__GONGDAN_ASSIST._state;
      const r = s.result;
      return {
        sysOrders: r && Array.isArray(r.systemOrders) ? r.systemOrders.length : null,
        ledOrders: r && Array.isArray(r.ledgerOrders) ? r.ledgerOrders.length : null,
        matched: r && Array.isArray(r.matched) ? r.matched.length : 0,
        diffs: ((r && r.diffs) || []).map(d => ({
          kind: d.kind, id: d.orderId, field: d.field,
          sys: d.systemValue, led: d.ledgerValue,
          msg: d.message, sim: d.similarity, how: d.how,
          ev: d.evidence && JSON.stringify(d.evidence).slice(0, 260)
        })),
      };
    })()
  `);

  const key = JSON.parse(fs.readFileSync(path.join(__dirname, "demo_answer.json"), "utf8"));
  console.log(`页面 ${st.sysOrders} 条 / 台账 ${st.ledOrders} 条 / 匹配 ${st.matched} 条 / 差异 ${st.diffs.length} 条`);
  console.log("期望: 240 / 238 / 14");

  console.log("\n差异明细：");
  st.diffs.forEach((d) => {
    console.log(`  ${(KIND[d.kind] || d.kind).padEnd(6)} ${String(d.id || "").padEnd(15)} ${String(d.field || "").padEnd(6)} ${d.sys ?? ""} → ${d.led ?? ""}`);
    if (d.kind === "ambiguous") console.log("    ↳ " + d.msg + " | " + d.how + " | " + d.ev);
  });

  const gotIds = st.diffs.map((d) => d.id).sort();
  const wantIds = key.items.map((d) => d.id).sort();
  const miss = wantIds.filter((x) => !gotIds.includes(x));
  const extra = gotIds.filter((x) => !wantIds.includes(x));
  const okCount = st.diffs.length === key.items.length;
  console.log("\n" + (okCount && !miss.length && !extra.length ? "✅ 与答案键完全一致（14 处）" : "❌ 与答案键不一致"));
  if (miss.length) console.log("  答案键里有、结果里没有:", miss.join(", "));
  if (extra.length) console.log("  结果里有、答案键里没有:", extra.join(", "));

  const shot = await p.send("Page.captureScreenshot", { format: "png" });
  fs.writeFileSync(path.join(OUT, "v240_1_result.png"), Buffer.from(shot.data, "base64"));
  console.log("\n错误:", errors.length ? errors.slice(0, 5) : "无");
  p.close();
  await fetch(`http://127.0.0.1:${PORT}/json/close/${tab.id}`).catch(() => {});
})().catch((e) => { console.error("失败:", e.message); process.exit(1); });
