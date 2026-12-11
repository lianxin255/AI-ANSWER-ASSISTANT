// 审查修复 R5（页内换题后按开始 / 暂停键）
import { test, waitFor } from "../lib/harness.mjs";
import { equal, ok } from "../lib/assert.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { startMockAi } from "../lib/mock-ai.mjs";
import { startStaticServer } from "../lib/static-server.mjs";

const API_KEY = "test-review-key";
const MODEL_ID = "review-model-1";
const SCAN_KEY = "Alt+KeyS";
const TOGGLE_KEY = "Alt+KeyA";

// next.html 每一页的选择器都一样（#q-a … #q-d），一份手写的分析结果哪一页都能用
const ANALYZE_ONE = {
  success: true,
  questions: [
    {
      index: 1,
      type: "single",
      text: "一页一题的测试题",
      options: ["a", "b", "c", "d"].map((letter, i) => ({
        label: "ABCD"[i],
        text: String(i + 1),
        selector: `#q-${letter}`,
      })),
    },
  ],
};
const ANSWER_B = { type: "single", answer: "B", explanation: "答案是 B" };
const ANSWER_C = { type: "single", answer: "C", explanation: "答案是 C" };
const ANSWER_D = { type: "single", answer: "D", explanation: "答案是 D" };

/** 起一套：静态服务器 + 模拟 AI + 浏览器 + 面板（当前模型已指向模拟 AI）；测试页由用例自己开 */
async function setup() {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  const panel = await openPanel(ext.context, ext.extensionId);
  await addCustomModel(panel, { name: "审查修复模型", baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
  const teardown = async () => {
    await ext.close();
    await ai.close();
    await server.close();
  };
  return { ai, ext, server, panel, teardown };
}


/** 等这个标签页里的内容脚本就位（能应答 getStatus）；返回标签页 id */
async function waitContentReady(panel, urlPart) {
  const tabId = await waitFor(
    () =>
      panel.evaluate(async (part) => {
        const tab = (await chrome.tabs.query({})).find((item) => (item.url || "").includes(part));
        if (!tab) return false;
        try {
          await chrome.tabs.sendMessage(tab.id, { action: "getStatus" });
          return tab.id;
        } catch {
          return false;
        }
      }, urlPart),
    { timeout: 20000, label: "内容脚本就位" },
  );
  ok(Number.isInteger(tabId), "前提：找到了测试页的标签页 id");
  return tabId;
}

/** 页面上小提示现在的文字；没有小提示时是 null */
function readPageToast(page) {
  return page.evaluate(() => document.getElementById("ai-answer-page-toast")?.textContent ?? null);
}

/** 在网页里按扫描键：只识别，不答题。等这次扫描收尾了才返回，之后才轮到按开始 / 暂停键。
 *  收尾的信号是页面小提示「发现 N 道题」：它和「扫描结束」在内容脚本的同一个同步块里，
 *  看到它时扫描已经真的结束，接着按开始 / 暂停键不会被「正在扫描」挡掉。
 *  上一条提示还挂在页面上时，新提示只是改它的文字、分不清是哪一次的，所以按之前先等它消失。 */
async function scanWithHotkey(page) {
  await waitFor(async () => (await readPageToast(page)) === null, { timeout: 5000, label: "页面上的上一条小提示已经消失" });
  await page.keyboard.press(SCAN_KEY);
  await waitFor(async () => /^发现 \d+ 道题$/.test((await readPageToast(page)) || ""), {
    timeout: 45000,
    label: "页面小提示报出「发现 N 道题」（这次扫描收尾）",
  });
}

/** 面板日志里「扫描完成: N 题」的条数 */
function countPanelScans(panel) {
  return panel.evaluate(
    () =>
      Array.from(document.querySelectorAll("#logContent .log-msg")).filter((item) => /^扫描完成: \d+ 题$/.test(item.textContent.trim()))
        .length,
  );
}

/** 在面板上点「扫描」：只识别，不答题。等这次扫描收尾了才返回，之后才轮到点「开始自动答题」。
 *  收尾的信号是面板日志里多出一条「扫描完成: N 题」：它是面板收到内容脚本的回话之后才写的，
 *  题数、「开始自动答题」按钮也是那一段里才更新。
 *  这里用页面里的 click，不把面板切到前台：面板的「扫描」「开始」作用在活动标签页上 */
async function scanFromPanel(panel) {
  const scansBefore = await countPanelScans(panel);
  await panel.evaluate(() => document.getElementById("scanBtn").click());
  await waitFor(async () => (await countPanelScans(panel)) > scansBefore, {
    timeout: 45000,
    label: "面板这次扫描收尾（日志里多了一条「扫描完成」）",
  });
}

/** 面板收到的内容脚本状态：扫到几题、答了几题、是否在运行 */
async function readContentStatus(panel, tabId) {
  const response = await panel.evaluate(
    (id) => chrome.tabs.sendMessage(id, { action: "getStatus" }),
    tabId,
  );
  return { questionCount: response.questionCount, answeredCount: response.answeredCount, isRunning: response.isRunning };
}

// next.html 现在停在哪道题、四个选项勾没勾、各按钮点了几次
function readFlow(page) {
  return page.evaluate(() => {
    const section = document.querySelector("section.question");
    return {
      stem: section.querySelector(".stem").textContent,
      checked: ["A", "B", "C", "D"].map((letter) => [letter, section.querySelector(`input[value="${letter}"]`).checked]),
      clicks: { ...window.__clicks },
    };
  });
}

// 会失败的生产代码改动：
//   - content.js 的 toggleHotkey 在「已有题目、直接开始」的分支里不看第一题的元素还在不在文档里：
//     页内换了题以后按开始键，拿上一题的旧列表去答，0 个请求、新题什么都没填。
test("K13 页内换题后按开始 / 暂停键：先重新扫描再答，新题答上", async () => {
  const { ai, ext, server, panel, teardown } = await setup();
  try {
    // next=disabled：答完第 1 题流程就结束（「下一题」置灰），页面上停在第 1 题
    const page = await openFixturePage(ext.context, `${server.url}/next.html?next=disabled`);
    const tabId = await waitContentReady(panel, "next.html");
    ai.setAnalyze(ANALYZE_ONE);
    ai.setAnswers([ANSWER_B, ANSWER_C, ANSWER_D]);

    await scanWithHotkey(page);
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(async () => {
      const status = await readContentStatus(panel, tabId);
      return status.answeredCount === 1 && !status.isRunning;
    }, { label: "按扫描键、开始键答完第 1 题" });
    equal(await readFlow(page).then((flow) => flow.checked), [["A", false], ["B", true], ["C", false], ["D", false]], "前提：第 1 题答上了 B");
    const requestsBefore = ai.requests.length;

    // 页内换到第 2 题（不刷新）：把置灰的「下一题」解开，由页面自己翻过去
    await page.evaluate(() => {
      const next = document.getElementById("next");
      next.removeAttribute("disabled");
      next.click();
    });
    equal(await readFlow(page).then((flow) => flow.stem), "2. 1 + 2 等于几？", "前提：页面自己翻到了第 2 题");

    await page.keyboard.press(TOGGLE_KEY);
    // 先等这一轮真的把「分析 + 答题」两个请求都发出去：按键之后要先读配置才进答题，
    // 那段时间 isRunning 还是 false、answeredCount 还留着上一轮的 1，只看它俩会提前放行
    await waitFor(() => ai.requests.length >= requestsBefore + 2, { label: "按开始键后重新分析、请求了第 2 题的答案" });
    await waitFor(async () => {
      const status = await readContentStatus(panel, tabId);
      return status.answeredCount >= 1 && !status.isRunning;
    }, { label: "按开始键以后的这一轮跑完" });
    const flow = await readFlow(page);
    equal(flow.stem, "2. 1 + 2 等于几？", "重新扫描后答的是页面上现在这道题（第 2 题），没有乱翻");
    equal(flow.checked, [["A", false], ["B", false], ["C", true], ["D", false]], "第 2 题答上了 C");
    equal(
      ai.requests.slice(requestsBefore).map((request) => request.kind),
      ["analyze", "answer"],
      "按开始键后重新扫描了一次，接着答了第 2 题",
    );
    equal(flow.clicks.submit, 0, "「交卷」没点");
  } finally {
    await teardown();
  }
});

/**
 * 把扩展重载一次，等它重新可用。
 * chrome.runtime.reload() 之后扩展会变成 DISABLED（disableReasons.unsupportedDeveloperExtension），
 * 得在 chrome://extensions/ 页里用 chrome.management.setEnabled 打开，再等状态回到 ENABLED。
 */
async function reloadExtension(ext) {
  const panel = await openPanel(ext.context, ext.extensionId);
  await panel.evaluate(() => {
    setTimeout(() => chrome.runtime.reload(), 200);
    return true;
  });
  await new Promise((resolve) => setTimeout(resolve, 1500));

  const extPage = await ext.context.newPage();
  try {
    await extPage.goto("chrome://extensions/");
    const state = await extPage.evaluate(
      (id) =>
        new Promise((resolve) => {
          chrome.management.setEnabled(id, true, () => {
            const started = Date.now();
            const poll = () => {
              chrome.developerPrivate.getExtensionsInfo({ includeDisabled: true, includeTerminated: true }, (list) => {
                const mine = (list || []).find((item) => item.id === id);
                if (mine && mine.state === "ENABLED") resolve(mine.state);
                else if (Date.now() - started > 15000) resolve(mine ? mine.state : "没找到扩展");
                else setTimeout(poll, 100);
              });
            };
            poll();
          });
        }),
      ext.extensionId,
    );
    ok(state === "ENABLED", `前提：重载后扩展重新启用（${state}）`);
  } finally {
    await extPage.close();
  }
}

/** 在测试页里挂一个提示记录器：页面上出现 / 换了 #ai-answer-page-toast 的文字都记下来 */
function watchToasts(page) {
  return page.evaluate(() => {
    window.__toasts = [];
    const record = () => {
      const toast = document.getElementById("ai-answer-page-toast");
      if (toast && window.__toasts[window.__toasts.length - 1] !== toast.textContent) window.__toasts.push(toast.textContent);
    };
    new MutationObserver(record).observe(document.documentElement, { childList: true, subtree: true, characterData: true });
    return true;
  });
}

// 会失败的生产代码改动：
//   - content.js 的 onHotkey 不在拦下按键之前发现「扩展上下文已失效」（chrome.runtime.id 没了）：
//     重载后旧脚本先把按键吃掉、再抛 "Extension context invalidated"，页面弹「扫描失败」，
//     补注入的新脚本也永远收不到这个键。
test("K12 扩展重载后旧标签页里的快捷键：不弹「扫描失败」、没有未捕获错误；补注入新脚本后不刷新页面就能重新扫描答题", async () => {
  const { ai, ext, server, panel, teardown } = await setup();
  try {
    const page = await openFixturePage(ext.context, `${server.url}/one.html?p=1`);
    await page.bringToFront(); // 面板的「扫描」按钮作用在活动标签页上
    const pageErrors = [];
    page.on("pageerror", (error) => pageErrors.push(error.message));
    const tabId = await waitContentReady(panel, "one.html");
    ai.setAnalyze(ANALYZE_ONE);
    ai.setAnswers([ANSWER_B]);

    // 前提：重载之前，这个页面的快捷键是好用的（扫描键只识别，开始 / 暂停键才开始答）
    await scanWithHotkey(page);
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(async () => {
      const status = await readContentStatus(panel, tabId);
      return status.answeredCount === 1 && !status.isRunning;
    }, { label: "重载前按扫描键、开始键答完第 1 题" });
    equal(await page.evaluate(() => document.getElementById("q-b").checked), true, "前提：第 1 题答上了 B");

    await watchToasts(page);
    const requestsBefore = ai.requests.length;
    pageErrors.length = 0; // 重载那一瞬间本身会冒一条，和按键无关；下面只数按键引起的

    await reloadExtension(ext);

    // ① 重载后直接按扫描键：旧脚本应该自己退场，不弹提示、不抛错
    await page.bringToFront();
    await page.keyboard.press(SCAN_KEY);
    await page.waitForTimeout(1500);
    // 页面提示里正常的「发现 N 道题」不算；只要出现带「失败 / 错误 / 出错」的一类就是红
    const failureToasts = () => page.evaluate(() => window.__toasts.filter((text) => /失败|错误|出错/.test(text)));
    equal(await failureToasts(), [], "重载后按扫描键：页面上没有「扫描失败」一类的提示");
    equal(pageErrors, [], "重载后按扫描键：页面没有未捕获的错误");
    equal(ai.requests.length, requestsBefore, "重载后按扫描键：旧脚本没有拿着失效的配置再去请求模型");

    // ② 打开面板点「扫描」让它补注入新脚本（面板打开本身不注入），不刷新页面。
    //    补注入的新脚本（同一个隔离环境里再跑一遍 content.js）从面板收到扫描请求；扫描只识别，
    //    再点「开始自动答题」它才开始答
    const freshPanel = await openPanel(ext.context, ext.extensionId);
    ai.setAnswers([ANSWER_B]);
    await page.bringToFront(); // 面板的「扫描」按钮作用在活动标签页上；用页面里点按钮，不把面板切到前台
    await scanFromPanel(freshPanel);
    const freshTabId = await waitContentReady(freshPanel, "one.html");
    equal(freshTabId, tabId, "前提：补注入的还是同一个标签页，页面没有刷新");
    await freshPanel.evaluate(() => document.getElementById("startBtn").click());
    await waitFor(async () => {
      const status = await readContentStatus(freshPanel, freshTabId);
      return status.answeredCount >= 1 && !status.isRunning;
    }, { label: "补注入的新脚本从面板点「开始」答完第 1 题" });

    // 新脚本注入后，旧脚本的监听必须让位，网页里的快捷键才能重新落到新脚本上
    const requestsBeforeKey = ai.requests.length;
    await page.evaluate(() => {
      window.__toasts = [];
    });
    pageErrors.length = 0;
    await page.keyboard.press(SCAN_KEY);
    await waitFor(() => ai.requests.length > requestsBeforeKey, { label: "补注入后按扫描键，新脚本重新扫描" });
    equal(
      ai.requests.slice(requestsBeforeKey).map((request) => request.kind)[0],
      "analyze",
      "补注入后按扫描键：新脚本真的重新扫描了一次",
    );
    equal(await failureToasts(), [], "补注入后按扫描键：没有「扫描失败」的提示");
    equal(pageErrors, [], "补注入后按扫描键：页面没有未捕获的错误");
  } finally {
    await teardown();
  }
});
