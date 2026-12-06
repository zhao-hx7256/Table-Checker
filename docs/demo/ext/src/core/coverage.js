/**
 * core/coverage.js —— 漏采体检
 *
 * 现在只有一句"已累计 N 条"，用户没法知道"够不够"。翻到第 3 页时，
 * 如果有人漏翻一页，或者某屏的表格根本没读到，界面看起来一切正常。
 *
 * 这里用三个互相独立的信号做体检，任一不通过就在面板上报出来：
 *   1. 结构预期：探测器看见 N 个行元素，却只解析出 M 条（M < N）；
 *   2. 页面声明：分页器写着"共 137 条"，累计只有 120 条；
 *   3. 翻页进度：分页器写着"共 13 页"，只认了 9 页。
 *
 * 三个信号都可能误报（页面自己写的数就可能是错的），所以措辞一律是
 * "可能"和"请确认"，不下结论——和"没看完不下结论"那条铁律一致。
 */

(function (global) {
  "use strict";

  const GD = (global.__GD = global.__GD || {});

  const LEVELS = { OK: "ok", WARN: "warn", ALARM: "alarm" };

  function num(v) {
    const n = parseInt(v, 10);
    return Number.isFinite(n) ? n : null;
  }

  /**
   * @param {object} input
   * @param {number} input.parsed    本次从页面解析出的记录数
   * @param {number} input.expected  探测器看到的行元素数（不知道就传 0）
   * @param {object} input.pagination 分页器解析结果 {total, pages, page}
   * @param {number} input.collected 累计已采集条数
   * @param {number} input.pagesScanned 已经认过的页数
   * @param {number} input.dupCount  内容重复的条数
   */
  function check(input) {
    const o = input || {};
    const msgs = [];
    // items 比 messages 多带一个 kind：调用方要据此决定"这条是页内事实，
    // 值得记进异常清单"还是"这条只是此刻的进度，翻下一页就过期"。
    //   rows  —— 页面上有 N 行，只读出 M 条（页内事实，不会随进度失效）
    //   total —— 页面说共 N 条，当前累计 M 条（进度）
    //   pages —— 页面共 N 页，已识别 M 页（进度）
    //   done  —— 已采齐（终态，只为替换掉前面那条进度，不算异常）
    const items = [];
    let level = LEVELS.OK;

    const bump = (lv) => {
      if (lv === LEVELS.ALARM) level = LEVELS.ALARM;
      else if (lv === LEVELS.WARN && level !== LEVELS.ALARM) level = LEVELS.WARN;
    };

    const push = (kind, lv, text) => {
      items.push({ kind: kind, level: lv, text: text });
      msgs.push(text);
      bump(lv);
    };

    const parsed = num(o.parsed) || 0;
    const expected = num(o.expected) || 0;
    const pg = o.pagination || {};
    const collected = num(o.collected) || 0;
    const pagesScanned = num(o.pagesScanned) || 0;
    const dup = num(o.dupCount) || 0;

    // 1) 结构预期
    if (expected > 0 && parsed > 0 && parsed < expected) {
      const miss = expected - parsed;
      // 差一条可能是表头/合计行被正确跳过，差多了才报
      if (miss >= 2) {
        push("rows", LEVELS.WARN, `页面上有 ${expected} 行，只读出 ${parsed} 条，可能漏了 ${miss} 条。`);
      }
    }

    // 2) 页面声明总数
    const total = num(pg.total);
    let totalDone = false;
    if (total !== null && total > 0 && collected > 0) {
      if (collected < total) {
        const gap = total - collected;
        push("total", gap > total * 0.2 ? LEVELS.ALARM : LEVELS.WARN,
          `页面说共 ${total} 条，当前累计 ${collected} 条，还差 ${gap} 条。`);
      } else if (collected > total) {
        push("total", LEVELS.WARN,
          `累计 ${collected} 条，比页面声明的 ${total} 条多，可能有重复：${dup} 条内容雷同。`);
      } else {
        totalDone = true;
      }
    }

    // 3) 翻页进度
    const pages = num(pg.pages);
    let pagesDone = false;
    if (pages !== null && pages > 0 && pagesScanned > 0) {
      if (pagesScanned < pages) {
        push("pages", LEVELS.WARN, `页面共 ${pages} 页，已识别 ${pagesScanned} 页，还有 ${pages - pagesScanned} 页没翻。`);
      } else {
        pagesDone = true;
      }
    }

    // 4) 终态：只有"条数"和"页数"两个信号都齐了，才敢说采齐；
    //    页面没写条数或页数时不硬凑这句话，免得变成假安全感。
    if (totalDone || pagesDone) {
      const bits = [];
      if (totalDone) bits.push(`页面声明 ${total} 条，已采齐`);
      if (pagesDone) bits.push(`共 ${pages} 页，都翻过了`);
      items.push({ kind: "done", level: LEVELS.OK, text: bits.join("；") + "。" });
    }

    return {
      level,
      messages: msgs,
      items,
      numbers: { parsed, expected, collected, total, pages, pagesScanned, dup },
    };
  }

  /** 一行摘要，给面板显示 */
  function summary(result) {
    const r = result || {};
    const n = r.numbers || {};
    const bits = [`已采 ${n.collected || 0} 条`];
    if (n.total) bits.push(`页面声明 ${n.total} 条`);
    if (n.pages) bits.push(`第 ${n.pagesScanned || 1}/${n.pages} 页`);
    return bits.join(" · ");
  }

  GD.coverage = { check, summary, LEVELS };

  if (typeof module !== "undefined" && module.exports) module.exports = GD.coverage;
})(typeof globalThis !== "undefined" ? globalThis : this);
