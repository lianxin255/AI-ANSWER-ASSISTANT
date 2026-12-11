// 面板跟随活动标签页 + 扫描状态：PT1 面板切到 B 后状态和动作都属于 B；PT2 同一标签页整页跳转；
// PT3 网页里扫描时面板按钮置灰；PT4 扫描失败后面板复位。共用 tests/fixtures/multi.html。
import { test, waitFor } from "../lib/harness.mjs";
import { equal, ok } from "../lib/assert.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { startMockAi } from "../lib/mock-ai.mjs";
import { startStaticServer } from "../lib/static-server.mjs";

const MODEL_NAME = "面板跟随模型";
const API_KEY = "test-pt-m3nq";
const MODEL_ID = "panel-tabs-model";

// 和 multi.html 的 4 道题对得上：选项 selector 直接指向输入框的 id
const ANALYZE_RESULT = {
  success: true,
  questions: [
    {
      index: 1,
      type: "single",
      text: "法国的首都是哪里？",
      options: [
        { label: "A", text: "伦敦", selector: "#q1-a" },
        { label: "B", text: "巴黎", selector: "#q1-b" },
        { label: "C", text: "柏林", selector: "#q1-c" },
        { label: "D", text: "罗马", selector: "#q1-d" },
      ],
    },
    {
      index: 2,
      type: "multiple",
      text: "下列哪些是编程语言？（多选）",
      options: [
        { label: "A", text: "Python", selector: "#q2-a" },
        { label: "B", text: "HTML", selector: "#q2-b" },
        { label: "C", text: "JavaScript", selector: "#q2-c" },
        { label: "D", text: "CSS", selector: "#q2-d" },
      ],
    },
    { index: 3, type: "fill", text: "法国的首都是哪座城市？（填空）", inputs: [{ selector: "#q3" }] },
    { index: 4, type: "fill", text: "塞纳河流经哪座城市？（多行填空）", inputs: [{ selector: "#q4" }] },
  ],
};

const ANSWERS = [
  { type: "single", answer: "B", explanation: "法国的首都是巴黎" },
  { type: "multiple", answer: ["A", "C"], explanation: "Python 和 JavaScript 是编程语言" },
  { type: "fill", answer: "巴黎", explanation: "法国的首都是巴黎" },
  { type: "fill", answer: "塞纳河", explanation: "塞纳河流经巴黎" },
];

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

/**
 * 把 AI 请求拖慢 ms 毫秒，看得清「扫描中」（模拟 AI 的分析请求是立刻回的）。
 * 内容脚本的 AI 请求都经 background 转发，所以包在 service worker 的 fetch 上。
 */
async function slowDownAi(ext, ms) {
  const worker = await serviceWorker(ext);
  await worker.evaluate((delay) => {
    if (!self.__realFetchBeforeSlow) {
      self.__realFetchBeforeSlow = self.fetch.bind(self);
      self.fetch = async (input, options) => {
        const url = typeof input === "string" ? input : (input && input.url) || "";
        if (!url.includes("yikfun") && self.__aiDelayMs > 0) {
          await new Promise((resolve) => setTimeout(resolve, self.__aiDelayMs));
        }
        return self.__realFetchBeforeSlow(input, options);
      };
    }
    self.__aiDelayMs = delay;
  }, ms);
}

/** 扩展的 service worker */
async function serviceWorker(ext) {
  return ext.context.serviceWorkers()[0] || ext.context.waitForEvent("serviceworker", { timeout: 45000 });
}

/** 网址里带 urlPart 的那个测试页：等内容脚本就位（能应答 getStatus），返回它的标签 id */
async function tabReady(ext, urlPart) {
  const worker = await serviceWorker(ext);
  return waitFor(
    () =>
      worker.evaluate(async (part) => {
        const tab = (await chrome.tabs.query({})).find((item) => (item.url || "").includes(part));
        if (!tab) return false;
        try {
          await chrome.tabs.sendMessage(tab.id, { action: "getStatus" });
          return tab.id;
        } catch {
          return false;
        }
      }, urlPart),
    { timeout: 45000, label: `网址含「${urlPart}」的测试页的内容脚本就位` },
  );
}

/** 问某个标签页的内容脚本现在的状态 */
async function contentStatus(ext, tabId) {
  const worker = await serviceWorker(ext);
  return worker.evaluate((id) => chrome.tabs.sendMessage(id, { action: "getStatus" }), tabId);
}

/** 面板上的数字、按钮文字、状态文字和三个按钮的亮灰 */
function readPanel(panel) {
  return panel.evaluate(() => ({
    questionCount: document.getElementById("questionCount").textContent.trim(),
    answeredCount: document.getElementById("answeredCount").textContent.trim(),
    startButtonText: document.getElementById("startBtnText").textContent.trim(),
    statusText: document.getElementById("statusText").textContent.trim(),
    startDisabled: document.getElementById("startBtn").disabled,
    scanDisabled: document.getElementById("scanBtn").disabled,
    answerOneDisabled: document.getElementById("answerOneBtn").disabled,
  }));
}

/** 等面板满足条件，返回满足时的那份状态 */
async function waitPanel(panel, predicate, label, timeout = 45000) {
  await waitFor(async () => predicate(await readPanel(panel)), { timeout, label });
  return readPanel(panel);
}

/** 面板日志里每一条的文字 */
function readPanelLog(panel) {
  return panel.evaluate(() =>
    Array.from(document.querySelectorAll("#logContent .log-msg"), (item) => item.textContent.trim()),
  );
}

/** 面板日志里「扫描完成: N 题」的条数 */
async function countPanelScans(panel) {
  return (await readPanelLog(panel)).filter((text) => /^扫描完成: \d+ 题$/.test(text)).length;
}

/** 在面板上点「扫描」，等这次扫描收尾（日志里多出一条「扫描完成」） */
async function scanFromPanel(panel) {
  const before = await countPanelScans(panel);
  await panel.click("#scanBtn");
  await waitFor(async () => (await countPanelScans(panel)) > before, {
    timeout: 45000,
    label: "面板这次扫描收尾（日志里多了一条「扫描完成」）",
  });
}

/** 页面上小提示现在的文字；没有小提示时是 null */
function readPageToast(page) {
  return page.evaluate(() => document.getElementById("ai-answer-page-toast")?.textContent ?? null);
}

/** 在页面里发一次快捷键的 keydown。直接派发事件，页面不在前台也能触发内容脚本的快捷键 */
function pressHotkey(page, key, code) {
  return page.evaluate(
    ({ key, code }) =>
      window.dispatchEvent(
        new KeyboardEvent("keydown", { key, code, altKey: true, bubbles: true, cancelable: true }),
      ),
    { key, code },
  );
}

/** 在网页里按扫描键（⌥S），等这次扫描收尾的小提示 */
async function scanWithHotkey(page) {
  await waitFor(async () => (await readPageToast(page)) === null, {
    timeout: 5000,
    label: "页面上的上一条小提示已经消失",
  });
  await pressHotkey(page, "s", "KeyS");
  await waitFor(async () => /^发现 \d+ 道题$/.test((await readPageToast(page)) || ""), {
    timeout: 45000,
    label: "页面小提示报出「发现 N 道题」（这次扫描收尾）",
  });
}

/** 起一套：静态服务器 + 模拟 AI + 浏览器 + 面板（已把当前模型指向模拟 AI） */
async function setupPanel() {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  // 模拟真侧栏：跟随活动标签页的代码只在侧栏（不是标签页）里生效
  const panel = await openPanel(ext.context, ext.extensionId, { asSidePanel: true });
  await addCustomModel(panel, { name: MODEL_NAME, baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
  const teardown = async () => {
    await ext.close();
    await ai.close();
    await server.close();
  };
  return { ai, ext, panel, server, teardown };
}

// PT1 面板跟着活动标签页走，动作也只作用于当前标签页。
// 会让它失败的生产代码改动：
//   - popup.js 不监听 chrome.tabs.onActivated（面板一直绑在打开时的 A 上）；
//   - 切换时不先清成中性状态，把 A 的题数/运行态挂在 B 上；
//   - 点「暂停」时又去问一次「现在活动的是谁」，stop 发给 A；
//   - 消息过滤不按 panelTabId：A 后来推的状态把面板从 B 的答题中翻回未运行。
test("PT1 面板跟随活动标签页：切到 B 后数字和运行态都是 B 的，A 的旧消息进不来，点「暂停」只作用于 B", async () => {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  try {
    // A 先建：测试里 tabs.query 的替身返回所有 http(s) 标签页，面板打开时拿到第一个，也就是 A
    const pageA = await openFixturePage(ext.context, `${server.url}/multi.html?tab=a`);
    const pageB = await openFixturePage(ext.context, `${server.url}/multi.html?tab=b`);
    // 模拟真侧栏：跟随活动标签页的代码只在侧栏（不是标签页）里生效
    const panel = await openPanel(ext.context, ext.extensionId, { asSidePanel: true });
    await addCustomModel(panel, { name: MODEL_NAME, baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
    const tabA = await tabReady(ext, "?tab=a");
    const tabB = await tabReady(ext, "?tab=b");
    ok(tabA !== tabB, "A、B 是两个不同的标签页");

    ai.setAnalyze(ANALYZE_RESULT);
    // 第 1 题 600ms 回来，第 2 题 4 秒：面板切到 B 以后能稳定看到「答题中、答了 1 题」
    ai.setAnswers([{ ...ANSWERS[0], delayMs: 600 }, { ...ANSWERS[1], delayMs: 4000 }, ...ANSWERS.slice(2)]);

    // A 扫描一次：面板绑在 A 上，显示 A 的题数
    await pageA.bringToFront();
    await waitPanel(panel, (state) => state.statusText === "等待开始", "切到 A 后面板先接上 A（未扫描）");
    await scanWithHotkey(pageA);
    await waitPanel(
      panel,
      (state) => state.questionCount === "4" && state.answeredCount === "0" && state.statusText === "就绪",
      "A 扫描完成：面板显示 A 的 4 道题",
    );

    // 切到 B：面板换绑，B 还没扫描过，数字归 0、开始按钮回到不可点
    await pageB.bringToFront();
    await waitPanel(
      panel,
      (state) =>
        state.questionCount === "0" &&
        state.answeredCount === "0" &&
        state.statusText === "等待开始" &&
        state.startDisabled &&
        state.answerOneDisabled,
      "切到 B：面板换成 B 的中性状态",
    );

    // B 自己扫描并开始答题
    await scanWithHotkey(pageB);
    await waitPanel(
      panel,
      (state) => state.questionCount === "4" && state.statusText === "就绪",
      "B 扫描完成：面板显示 B 的 4 道题",
    );
    await pressHotkey(pageB, "a", "KeyA");
    await waitFor(
      async () => {
        const status = await contentStatus(ext, tabB);
        return status.isRunning && status.answeredCount >= 1;
      },
      { timeout: 30000, label: "B 正在答题，已经答完第 1 题" },
    );
    await waitPanel(
      panel,
      (state) =>
        state.questionCount === "4" &&
        state.answeredCount === "1" &&
        state.startButtonText === "暂停答题" &&
        state.statusText === "答题中...",
      "面板显示 B 的答题中状态",
    );

    // A 在后台再扫描一次：面板此刻绑在 B 上，A 推来的状态和日志都不该进来
    await pressHotkey(pageA, "s", "KeyS");
    await waitFor(async () => /^发现 4 道题$/.test((await readPageToast(pageA)) || ""), {
      timeout: 30000,
      label: "A 的第二次扫描收尾",
    });
    await sleep(400);
    const afterA = await readPanel(panel);
    equal(
      {
        questionCount: afterA.questionCount,
        startButtonText: afterA.startButtonText,
        statusText: afterA.statusText,
      },
      { questionCount: "4", startButtonText: "暂停答题", statusText: "答题中..." },
      "A 后来推送的状态没有影响 B 的面板",
    );
    ok(
      !(await readPanelLog(panel)).some((text) => text.includes("正在扫描题目")),
      "A 的扫描日志没有混进面板",
    );

    // 记下面板发出的消息，再点「暂停」：stop 和续答记录清理都只能发给 B
    await panel.evaluate(() => {
      window.__panelSent = [];
      const tabsSend = chrome.tabs.sendMessage.bind(chrome.tabs);
      chrome.tabs.sendMessage = (tabId, message, ...rest) => {
        window.__panelSent.push({ kind: "tabs", tabId, action: message && message.action });
        return tabsSend(tabId, message, ...rest);
      };
      const runtimeSend = chrome.runtime.sendMessage.bind(chrome.runtime);
      chrome.runtime.sendMessage = (message, ...rest) => {
        window.__panelSent.push({ kind: "runtime", tabId: message && message.tabId, action: message && message.action });
        return runtimeSend(message, ...rest);
      };
    });

    // 不把面板标签页切到前台：真侧栏里没有「面板自己」这个标签页，
    // 用 panel.click 在后台标签页上点也一样会触发按钮的 click
    await panel.click("#startBtn");
    await waitFor(async () => !(await contentStatus(ext, tabB)).isRunning, {
      timeout: 45000,
      label: "B 被暂停，这一轮已经结束",
    });
    await sleep(300);

    const sent = await panel.evaluate(() => window.__panelSent);
    const stops = sent.filter((item) => item.action === "stop");
    equal(stops.map((item) => item.tabId), [tabB], "stop 只发给当前绑定的 B");
    ok(
      !stops.some((item) => item.tabId === tabA),
      "A 没有收到 stop",
    );
    const clears = sent.filter((item) => item.action === "clearAutoNextSession");
    equal(clears.map((item) => item.tabId), [tabB], "续答记录清理也发给 B");
  } finally {
    await ext.close();
    await ai.close();
    await server.close();
  }
});

// PT2 同一个标签页整页跳转：内容脚本重新初始化，面板要重新拿到状态，不能停在旧的「答题中」。
// 会让它失败的生产代码改动：
//   - popup.js 不监听 chrome.tabs.onUpdated；content.js 初始化时不推状态；
//   - 跳转后 getStatus 的回话不带 isScanning / 不照实回运行态。
test("PT2 同一标签页整页跳转：面板重新拿到状态，不停在旧的「答题中」", async () => {
  const { ai, ext, panel, server, teardown } = await setupPanel();
  try {
    const page = await openFixturePage(ext.context, `${server.url}/multi.html?tab=reload-before`);
    const tabId = await tabReady(ext, "?tab=reload-before");

    ai.setAnalyze(ANALYZE_RESULT);
    // 第 2 题迟迟不回：跳转时这一轮还在答题中
    ai.setAnswers([{ ...ANSWERS[0], delayMs: 600 }, { ...ANSWERS[1], delayMs: 5000 }, ...ANSWERS.slice(2)]);

    await scanFromPanel(panel);
    await panel.click("#startBtn");
    await waitFor(async () => (await contentStatus(ext, tabId)).answeredCount >= 1, {
      timeout: 30000,
      label: "跳转前已经答完第 1 题",
    });
    await waitPanel(
      panel,
      (state) => state.startButtonText === "暂停答题" && state.statusText === "答题中...",
      "跳转前面板在「答题中」",
    );

    // 同一个标签页整页跳转：新页面不是从续答记录接手的，面板应该回到未运行、0 题
    await page.goto(`${server.url}/multi.html?tab=reload-after`);
    const after = await waitPanel(
      panel,
      (state) =>
        state.questionCount === "0" &&
        state.answeredCount === "0" &&
        state.startButtonText === "开始自动答题" &&
        state.statusText !== "答题中...",
      "整页跳转后：面板回到未答题状态",
    );
    ok(after.startDisabled, "跳转后「开始自动答题」置灰（这一页还没扫描）");
    ok(after.answerOneDisabled, "跳转后「答一题」置灰");
  } finally {
    await teardown();
  }
});

// PT3 网页里按 ⌥S 扫描的几秒内，面板的三个动作按钮都要置灰，扫完按实际状态恢复。
// 会让它失败的生产代码改动：
//   - content.js 的 notifyStateChange 不带 isScanning，或者扫描开始时（只在收尾时）才推状态；
//   - popup.js 的 stateChange 处理不看 isScanning，扫描期间「开始」「答一题」还能点。
test("PT3 网页里扫描进行中：面板「扫描」「开始」「答一题」都置灰，扫完恢复可点", async () => {
  const { ai, ext, panel, server, teardown } = await setupPanel();
  try {
    const page = await openFixturePage(ext.context, `${server.url}/multi.html?tab=scanning`);
    await tabReady(ext, "?tab=scanning");
    ai.setAnalyze(ANALYZE_RESULT);

    // 先扫一次，让「开始」「答一题」亮起来
    await scanFromPanel(panel);
    await waitPanel(
      panel,
      (state) => !state.startDisabled && !state.answerOneDisabled && !state.scanDisabled,
      "第一次扫描后三个按钮都可点",
    );

    // 把第二次扫描的分析请求拖慢 2 秒，看得清扫描中的面板状态
    await slowDownAi(ext, 2000);
    try {
      await pressHotkey(page, "s", "KeyS");
      await waitPanel(
        panel,
        (state) =>
          state.scanDisabled &&
          state.startDisabled &&
          state.answerOneDisabled &&
          state.statusText === "扫描中...",
        "网页里扫描进行中：三个按钮置灰、状态「扫描中...」",
        15000,
      );
    } finally {
      // 等扫描真的收尾再撤掉拖慢
      await waitPanel(
        panel,
        (state) =>
          !state.scanDisabled && !state.startDisabled && !state.answerOneDisabled && state.questionCount === "4",
        "扫描结束：按钮恢复可点",
      );
      await slowDownAi(ext, 0);
    }
  } finally {
    await teardown();
  }
});

// PT4 面板扫描连不上当前标签页（标签页已经关掉）：失败分支要清掉已扫描状态、按钮复位，
// 不能永久卡灰，也不能留着上一次的题数让「开始」还能点。
// 会让它失败的生产代码改动：
//   - popup.js 的 scanActiveTab 失败时不清 hasScanned / startBtn.disabled；
//   - 异常没包在 try/finally 里，扫描按钮永久置灰。
test("PT4 面板扫描失败：清掉已扫描状态，「开始」「答一题」置灰，「扫描」能再点，日志说明原因", async () => {
  const { ai, ext, panel, server, teardown } = await setupPanel();
  try {
    const page = await openFixturePage(ext.context, `${server.url}/multi.html?tab=fail`);
    await tabReady(ext, "?tab=fail");
    ai.setAnalyze(ANALYZE_RESULT);

    await scanFromPanel(panel);
    await waitPanel(
      panel,
      (state) => state.questionCount === "4" && !state.startDisabled && !state.answerOneDisabled,
      "扫描成功：开始 / 答一题都可点",
    );

    // 把面板绑定的标签页导航到系统页面：再点扫描不能扫，失败分支要清掉旧结果
    await page.goto("about:blank");
    await panel.waitForTimeout(200);
    await panel.click("#scanBtn");

    const after = await waitPanel(
      panel,
      (state) =>
        state.questionCount === "0" &&
        state.startDisabled &&
        state.answerOneDisabled &&
        !state.scanDisabled,
      "扫描失败：数字清空、开始 / 答一题置灰、扫描恢复可点",
      15000,
    );
    ok(after.startButtonText === "开始自动答题", "失败后开始按钮回到「开始自动答题」");

    const logs = await readPanelLog(panel);
    ok(
      logs.some(
        (text) =>
          text.includes("请切换到有题目的网页") ||
          text.includes("无法连接到页面") ||
          text.includes("无法获取当前标签页") ||
          text.includes("连接失败"),
      ),
      `面板日志里说明了扫描失败的原因（实际：${JSON.stringify(logs)}）`,
    );
  } finally {
    await teardown();
  }
});
