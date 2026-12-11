// 审查修复的用例：R3 面板只认自己的标签页、R6 只有旧格式配置时的回落、R9 统计上报、R10 存储写入失败。
// 用到的辅助函数都写在本文件里：import 别的 spec 会把那边的用例重复登记一遍。
// 手写的「模型分析结果」和 multi.html 的 4 道题对得上：选项 selector 直接指向输入框的 id
import { equal, ok } from "../lib/assert.mjs";
import { test, waitFor } from "../lib/harness.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { questionOf, startMockAi } from "../lib/mock-ai.mjs";
import { startStaticServer } from "../lib/static-server.mjs";

const IS_MAC = process.platform === "darwin";
const SCAN_KEY = "Alt+KeyS";
const TOGGLE_KEY = "Alt+KeyA";
// 默认的三个快捷键在面板上显示成什么样（AppSettings.comboToDisplay）
const DEFAULT_SCAN_LABEL = IS_MAC ? "⌥S" : "Alt+S";
const DEFAULT_TOGGLE_LABEL = IS_MAC ? "⌥A" : "Alt+A";
const DEFAULT_SINGLE_LABEL = IS_MAC ? "⌥Q" : "Alt+Q";
// 一个带 Alt 的组合，这里拿来做一次会写失败的录制
const RECORDED_SCAN_KEY = "Alt+Shift+KeyK";

const MODEL_NAME = "审查修复模型";
const API_KEY = "test-rvw-k7pd";
const MODEL_ID = "review-model-5";
// 统计上报的地址（background.js 的 sendStats）。内置模型的接口也是这个域名，所以按主机名过滤
const STATS_HOST = "d.yikfun.de5.net";
const STATS_URL = `https://${STATS_HOST}/`;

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

const QUESTION_TEXTS = [
  "法国的首都是哪里？",
  "下列哪些是编程语言？（多选）",
  "法国的首都是哪座城市？（填空）",
  "塞纳河流经哪座城市？（多行填空）",
];

// 手写的「模型答案」，按答题请求的先后依次返回
const ANSWERS = [
  { type: "single", answer: "B", explanation: "法国的首都是巴黎" },
  { type: "multiple", answer: ["A", "C"], explanation: "Python 和 JavaScript 是编程语言" },
  { type: "fill", answer: "巴黎", explanation: "法国的首都是巴黎" },
  { type: "fill", answer: "塞纳河", explanation: "塞纳河流经巴黎" },
];

const OPTION_IDS = ["q1-a", "q1-b", "q1-c", "q1-d", "q2-a", "q2-b", "q2-c", "q2-d"];
// 页面上的真实作答状态（手工核对的期望）
const STATE_ALL_ANSWERED = {
  checked: [
    ["q1-a", false],
    ["q1-b", true],
    ["q1-c", false],
    ["q1-d", false],
    ["q2-a", true],
    ["q2-b", false],
    ["q2-c", true],
    ["q2-d", false],
  ],
  q3: "巴黎",
  q4: "塞纳河",
};
const STATE_NOTHING_ANSWERED = { checked: OPTION_IDS.map((id) => [id, false]), q3: "", q4: "" };
// 前两题答完、后两题还没动
const STATE_FIRST_TWO_ANSWERED = { checked: STATE_ALL_ANSWERED.checked, q3: "", q4: "" };

// 扫描一次、四道题各答一次
const SCAN_THEN_ANSWER = ["analyze", "answer", "answer", "answer", "answer"];

// 面板刚打开、它对应的标签页还没扫描过
const PANEL_NEVER_SCANNED = { questionCount: "0", answeredCount: "0", startButtonText: "开始自动答题", statusText: "等待开始" };

const kinds = (requests) => requests.map((request) => request.kind);
const answerRequests = (ai) => ai.requests.filter((request) => request.kind === "answer");

/** 扩展的 service worker：面板没开、或者要绕过面板直接和存储、测试页打交道时用它 */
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
  return worker.evaluate((tabId) => chrome.tabs.sendMessage(tabId, { action: "getStatus" }), tabId);
}

/** 等某个标签页整轮答题收尾：已答数到了，并且不再处于答题中 */
async function waitAnsweringDone(ext, tabId, answered) {
  await waitFor(
    async () => {
      const status = await contentStatus(ext, tabId);
      return status.answeredCount === answered && !status.isRunning;
    },
    { timeout: 30000, label: `${answered} 道题答完并且不在答题中` },
  );
}

async function readPageState(page) {
  return page.evaluate((ids) => ({
    checked: ids.map((id) => [id, document.getElementById(id).checked]),
    q3: document.getElementById("q3").value,
    q4: document.getElementById("q4").value,
  }), OPTION_IDS);
}

async function readPanel(panel) {
  return panel.evaluate(() => ({
    questionCount: document.getElementById("questionCount").textContent.trim(),
    answeredCount: document.getElementById("answeredCount").textContent.trim(),
    startButtonText: document.getElementById("startBtnText").textContent.trim(),
    statusText: document.getElementById("statusText").textContent.trim(),
  }));
}

/** 等面板变成期望的样子，到了再读一遍核对 */
async function waitPanel(panel, expected, label) {
  await waitFor(
    async () => {
      const state = await readPanel(panel);
      return Object.keys(expected).every((key) => state[key] === expected[key]);
    },
    { timeout: 45000, label },
  );
  equal(await readPanel(panel), expected, label);
}

/** 等整轮答题收尾：已答数到了，并且面板收到「完成」把按钮复原 */
async function waitPanelFinished(panel, answered) {
  await panel.waitForFunction(
    (expected) =>
      document.getElementById("answeredCount").textContent.trim() === expected &&
      document.getElementById("startBtnText").textContent.trim() === "开始自动答题",
    answered,
    { timeout: 45000 },
  );
}

/** 面板日志里每一条的文字 */
async function readPanelLog(panel) {
  return panel.evaluate(() => Array.from(document.querySelectorAll("#logContent .log-msg"), (item) => item.textContent.trim()));
}

/** 面板日志里「扫描完成: N 题」的条数 */
async function countPanelScans(panel) {
  return (await readPanelLog(panel)).filter((text) => /^扫描完成: \d+ 题$/.test(text)).length;
}

/** 在面板上点「扫描」：只识别，不答题。等这次扫描收尾了才返回，之后才轮到点「开始自动答题」。
 *  收尾的信号是面板日志里多出一条「扫描完成: N 题」：它是面板收到内容脚本的回话之后才写的，
 *  题数、「开始自动答题」按钮也是那一段里才更新。 */
async function scanFromPanel(panel) {
  const scansBefore = await countPanelScans(panel);
  await panel.click("#scanBtn");
  await waitFor(async () => (await countPanelScans(panel)) > scansBefore, {
    timeout: 45000,
    label: "面板这次扫描收尾（日志里多了一条「扫描完成」）",
  });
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

/** 起一套：静态服务器 + 模拟 AI + 浏览器 + 一个测试页 + 面板（已把当前模型指向模拟 AI） */
async function setup() {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  const page = await openFixturePage(ext.context, `${server.url}/multi.html`);
  const panel = await openPanel(ext.context, ext.extensionId);
  await addCustomModel(panel, { name: MODEL_NAME, baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
  const teardown = async () => {
    await ext.close();
    await ai.close();
    await server.close();
  };
  return { ai, ext, page, panel, teardown };
}

/** 记下发往某个主机的每一条请求：方法、地址、请求体 */
function watchRequestsTo(context, host) {
  const seen = new Map();
  const record = (request) => {
    if (new URL(request.url()).host !== host) return;
    if (!seen.has(request)) seen.set(request, { method: request.method(), url: request.url(), body: request.postData() });
  };
  // 请求体偶尔要到请求结束（这里是失败）时才读得到，两个时机都记一笔，同一个请求只算一条
  context.on("request", record);
  context.on("requestfailed", record);
  return () => [...seen.values()];
}

// R3 面板只认自己对应的标签页。
// 会让它失败的生产代码改动：
//   - popup.js 的 onMessage 监听不看 sender.tab，或者面板没有在解析「当前标签页」的地方把标签页 id 记下来：
//     A 在后台答题的 stateChange 让 B 的面板翻成「暂停答题」，日志也混进来；
//   - 过滤的时候把没有 sender.tab 的消息也一起扔了：扩展自己的页面发来的消息不再进面板日志。
test("R3 面板只认自己那个标签页：A 在后台用快捷键答题，B 的面板按钮和数字不动；B 自己扫描、答题、暂停照常", async () => {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  try {
    // 先开 B 再开 A：面板找「当前标签页」时拿到的第一个网页标签页是 B，所以这个面板是给 B 的。
    // 两个页面的网址用查询串区分开（静态服务器不看查询串），按网址就能查到各自的标签 id
    const pageB = await openFixturePage(ext.context, `${server.url}/multi.html?tab=b`);
    const pageA = await openFixturePage(ext.context, `${server.url}/multi.html?tab=a`);
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, { name: MODEL_NAME, baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
    const tabB = await tabReady(ext, "?tab=b");
    const tabA = await tabReady(ext, "?tab=a");
    ok(tabA !== tabB, "A、B 是两个不同的标签页");

    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);

    // A 在后台用快捷键答题：先按扫描键（只识别），再按开始 / 暂停键
    await pageA.bringToFront();
    await scanWithHotkey(pageA);
    await pageA.keyboard.press(TOGGLE_KEY);
    await waitFor(async () => (await contentStatus(ext, tabA)).answeredCount >= 1, { label: "A 答完第 1 题（状态已经推给各个面板了）" });
    // 留出消息送到面板的时间，再核对面板确实一动没动
    await pageA.waitForTimeout(500);
    await waitPanel(panel, PANEL_NEVER_SCANNED, "A 在后台答题时，B 的面板：按钮没翻成「暂停答题」，数字没动");
    equal(await readPanelLog(panel), ["准备就绪，请先扫描题目"], "A 的答题日志没有混进 B 的面板");
    equal(await readPageState(pageB), STATE_NOTHING_ANSWERED, "B 的页面没被碰");

    // 等 A 答完：它的「完成」同样不该让 B 的面板变样
    await waitAnsweringDone(ext, tabA, 4);
    await pageA.waitForTimeout(500);
    await waitPanel(panel, PANEL_NEVER_SCANNED, "A 答完以后，B 的面板还是没动");
    equal(await readPanelLog(panel), ["准备就绪，请先扫描题目"], "A 答完以后，B 的面板日志里仍然只有它自己的那一行");
    equal(await readPageState(pageA), STATE_ALL_ANSWERED, "A 自己的页面：4 道题全答对");

    // B 自己：在它的面板上点「扫描」（只识别），再点「开始自动答题」；第 2 题慢，趁它在途点「暂停答题」
    ai.setAnswers([ANSWERS[0], { ...ANSWERS[1], delayMs: 2500 }, ...ANSWERS.slice(2)]);
    await panel.bringToFront();
    await scanFromPanel(panel);
    await panel.click("#startBtn");
    await waitFor(() => answerRequests(ai).length === 6, { label: "B 的第 2 题答题请求已经发出" });
    await waitPanel(panel, { questionCount: "4", answeredCount: "1", startButtonText: "暂停答题", statusText: "答题中..." }, "B 在答题：它的面板跟着 B 变");
    equal(answerRequests(ai).slice(4).map(questionOf), QUESTION_TEXTS.slice(0, 2), "暂停之前 B 问的是第 1、2 题");

    await panel.click("#startBtn");
    await waitAnsweringDone(ext, tabB, 2);
    await panel.waitForTimeout(2000);
    equal(answerRequests(ai).length, 6, "暂停以后 B 没有再发答题请求");
    await waitPanel(panel, { questionCount: "4", answeredCount: "2", startButtonText: "开始自动答题", statusText: "就绪" }, "B 的面板同步成暂停");
    equal(await readPageState(pageB), STATE_FIRST_TWO_ANSWERED, "B 的页面：在途的第 2 题做完，后两题没动");
    ok((await readPanelLog(panel)).includes("已暂停答题"), "面板日志里记了这次暂停");

    // 没有 sender.tab 的消息（扩展自己的页面发来的）照旧处理
    const worker = await serviceWorker(ext);
    await worker.evaluate(
      (text) =>
        new Promise((resolve) => {
          chrome.runtime.sendMessage({ type: "log", level: "info", text }, () => {
            void chrome.runtime.lastError;
            resolve();
          });
        }),
      "审查用例：不带标签页的消息",
    );
    await waitFor(async () => (await readPanelLog(panel)).includes("审查用例：不带标签页的消息"), { label: "不带标签页的消息进了面板日志" });
  } finally {
    await ext.close();
    await ai.close();
    await server.close();
  }
});

// R6 存储里只有旧格式配置（顶层的 apiKey / baseUrl / model，没有模型列表）时的回落。
// 会让它失败的生产代码改动：
//   - modules/app-settings.js 的 getActiveModel() 只按 activeModelId 找、找不到就用内置模型（改动前的样子）：
//     请求全发往内置模型的地址，模拟 AI 一条都收不到；
//   - 回落时把旧字段抄错（地址、密钥、模型名），或者顺手往存储里写了东西。
test("R6 存储里只有旧格式配置、面板从没打开过：网页里按扫描键、再按开始 / 暂停键，分析和答题请求都发给旧配置的接口，带旧配置的模型和密钥", async () => {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  try {
    const LEGACY = { apiKey: "legacy-r6-key-3c9t", baseUrl: ai.url, model: "legacy-model-r6" };
    // 从扩展后台往存储里写：不打开面板，面板一打开就会把旧配置迁移掉
    let worker = await serviceWorker(ext);
    await worker.evaluate((config) => chrome.storage.sync.set(config), LEGACY);
    const page = await openFixturePage(ext.context, `${server.url}/multi.html`);
    const tabId = await tabReady(ext, "/multi.html");

    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    await scanWithHotkey(page);
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(() => answerRequests(ai).length === 4, { label: "模拟 AI 收到 4 个答题请求" });
    await waitAnsweringDone(ext, tabId, 4);

    equal(await readPageState(page), STATE_ALL_ANSWERED, "4 道题全部答对");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "模拟 AI 收到的请求：一次分析、四道题各答一次");
    for (const [index, request] of ai.requests.entries()) {
      equal({ model: request.model, auth: request.auth }, { model: LEGACY.model, auth: `Bearer ${LEGACY.apiKey}` }, `第 ${index + 1} 个请求（${request.kind}）带的模型和密钥`);
    }

    // 只读：旧配置原样还在，也没有被顺手迁移成新格式
    worker = await serviceWorker(ext);
    const stored = await worker.evaluate(() => chrome.storage.sync.get(null));
    equal({ apiKey: stored.apiKey, baseUrl: stored.baseUrl, model: stored.model }, LEGACY, "旧格式的三项原样还在");
    ok(!("aiModels" in stored) && !("activeModelId" in stored), "按快捷键的过程中存储没有被改写成新格式");
  } finally {
    await ext.close();
    await ai.close();
    await server.close();
  }
});

// R6 面板打开时把旧格式配置迁移成模型列表。迁移和内容脚本在面板没开时的回落用的是同一个函数
// （AppSettings.modelFromLegacy），这条盯住迁移出来的字段。
// 会让它失败的生产代码改动：popup.js 的 initModels 不再用 AppSettings.modelFromLegacy，或者这个函数把旧字段抄错。
test("R6 面板打开时迁移旧格式配置：迁移出来的自定义模型字段和旧配置一一对应，并且成为当前模型", async () => {
  const ext = await launchExtension();
  try {
    const LEGACY = { apiKey: "legacy-r6b-key-2mxe", baseUrl: "http://127.0.0.1:1/v1", model: "legacy-model-r6b" };
    const worker = await serviceWorker(ext);
    await worker.evaluate((config) => chrome.storage.sync.set(config), LEGACY);
    await openPanel(ext.context, ext.extensionId);

    const stored = await waitFor(
      () =>
        worker.evaluate(() => chrome.storage.sync.get(["aiModels", "activeModelId"])).then((data) => (data.aiModels ? data : false)),
      { label: "面板打开后存储里出现了模型列表" },
    );
    equal(stored.aiModels.length, 1, "迁移出一个模型");
    const [model] = stored.aiModels;
    ok(typeof model.id === "string" && model.id.startsWith("custom-"), "迁移出来的模型是自定义模型");
    equal(
      { name: model.name, baseUrl: model.baseUrl, apiKey: model.apiKey, model: model.model, builtin: model.builtin },
      { name: "自定义模型", baseUrl: LEGACY.baseUrl, apiKey: LEGACY.apiKey, model: LEGACY.model, builtin: false },
      "迁移出来的模型的字段",
    );
    equal(stored.activeModelId, model.id, "当前模型指向它");
    const legacy = await worker.evaluate(() => chrome.storage.sync.get(["apiKey", "baseUrl", "model"]));
    equal(legacy, LEGACY, "旧的三个顶层字段没有被删");
  } finally {
    await ext.close();
  }
});

// R9 统计上报。发请求的是 background.js 的 sendStats，触发点在 content.js 每答完一题。
// 会让它失败的生产代码改动：
//   - content.js 少发、多发 trackStats，或者把题目文字塞进事件里；
//   - background.js 的 sendStats 改了地址、方法，或者往请求体里加了别的字段。
test("R9 统计上报：答完 4 道题，只往统计地址发 4 条 POST，每条的请求体里只有事件名", async () => {
  const { ai, ext, panel, teardown } = await setup();
  try {
    const statsRequests = watchRequestsTo(ext.context, STATS_HOST);
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);

    await scanFromPanel(panel);
    await panel.click("#startBtn");
    await waitPanelFinished(panel, "4");
    // 最后一条上报是在扩展后台里发出的，可能比面板收到「完成」晚一点
    await waitFor(() => statsRequests().length >= 4, { label: "4 条统计上报都发出来了" });
    // 再留一段时间，确认没有第 5 条
    await panel.waitForTimeout(1000);

    const requests = statsRequests();
    equal(requests.map((request) => `${request.method} ${request.url}`), Array(4).fill(`POST ${STATS_URL}`), `发往 ${STATS_HOST} 的请求：条数、方法、地址`);
    for (const [index, request] of requests.entries()) {
      equal(JSON.parse(request.body), { event: "question_answered" }, `第 ${index + 1} 条上报的请求体`);
    }
    for (const text of QUESTION_TEXTS) {
      ok(requests.every((request) => !request.body.includes(text)), `请求体里没有题目文字「${text}」`);
    }
  } finally {
    await teardown();
  }
});

// R10 存储写入失败没人接。
// 会让它失败的生产代码改动：
//   - popup.js 里页面标记的 change 监听、writeHotkey 里的 chrome.storage.sync.set 去掉 try / catch：
//     写失败时变成未捕获的错误，勾选框停在新状态，快捷键的提示和按钮上的字也不对；
//   - catch 里忘了把界面退回去，或者忘了在面板日志里写一句。
test("R10 存储写入失败：切换页面标记、清除和录制快捷键都写不进去时，界面退回原样、面板日志里有失败提示，没有未捕获的错误", async () => {
  const ext = await launchExtension();
  const panel = await openPanel(ext.context, ext.extensionId);
  try {
    // 未捕获的错误有三个去处，都记下来：页面上的 unhandledrejection / error 事件，playwright 的 pageerror
    const pageErrors = [];
    panel.on("pageerror", (error) => pageErrors.push(error.message));
    // 先等面板自己的初始化做完（第一次打开会把模型列表写进存储、把页面标记的勾选框画好），再换掉写入
    let worker = await serviceWorker(ext);
    await waitFor(() => worker.evaluate(async () => (await chrome.storage.sync.get("aiModels")).aiModels !== undefined), { label: "面板初始化时把模型列表写进了存储" });
    await panel.waitForFunction(() => document.getElementById("pageMarksToggle").checked, null, { timeout: 10000 });
    await panel.evaluate(() => {
      window.__uncaught = [];
      addEventListener("unhandledrejection", (event) => {
        window.__uncaught.push(`unhandledrejection：${event.reason && event.reason.message ? event.reason.message : event.reason}`);
      });
      addEventListener("error", (event) => window.__uncaught.push(`error：${event.message}`));
      chrome.storage.sync.set = async () => {
        throw new Error("用例让存储写入失败");
      };
    });

    // 页面标记：默认开着。关掉 → 写不进去 → 勾选框回到「开」
    const toggle = panel.locator("#pageMarksToggle");
    ok(await toggle.isChecked(), "页面标记一开始是开着的");
    await toggle.click();
    await waitFor(async () => (await readPanelLog(panel)).some((text) => text.includes("页面标记没有保存成功")), { label: "面板日志里有页面标记没保存成功的提示" });
    ok(await toggle.isChecked(), "写失败后勾选框退回「开」");

    // 快捷键：设置里清除扫描键 → 写不进去 → 按钮上还是原来的键
    const scanRecord = panel.locator('[data-hotkey="scan"] .hotkey-record');
    const failureLogs = async () => (await readPanelLog(panel)).filter((text) => text.includes("快捷键没有保存成功")).length;
    await panel.click("#openSettingsBtn");
    await panel.click('[data-hotkey="scan"] .hotkey-clear');
    await waitFor(async () => (await failureLogs()) === 1, { label: "面板日志里有快捷键没保存成功的提示" });
    equal(await scanRecord.textContent(), DEFAULT_SCAN_LABEL, "清除失败：按钮上还是原来的扫描键");

    // 录制：录一个新键 → 写不进去 → 还是原来的键，录制状态已经结束
    await scanRecord.click();
    await panel.keyboard.press(RECORDED_SCAN_KEY);
    await waitFor(async () => (await failureLogs()) === 2, { label: "面板日志里有第二条快捷键没保存成功的提示" });
    equal(await scanRecord.textContent(), DEFAULT_SCAN_LABEL, "录制失败：按钮上还是原来的扫描键，不在录制中");
    equal(
      await panel.locator("#hotkeyText").textContent(),
      `快捷键：${DEFAULT_SCAN_LABEL} 扫描 · ${DEFAULT_TOGGLE_LABEL} 开始 / 暂停 · ${DEFAULT_SINGLE_LABEL} 答一题`,
      "面板上的快捷键小字",
    );

    // 存储里确实什么都没写进去
    worker = await serviceWorker(ext);
    equal(await worker.evaluate(() => chrome.storage.sync.get(["pageMarks", "hotkeys"])), {}, "存储里既没有 pageMarks 也没有 hotkeys");
    equal(await panel.evaluate(() => window.__uncaught), [], "页面上没有未捕获的错误");
    equal(pageErrors, [], "playwright 没有捕捉到页面报错");
  } finally {
    await ext.close();
  }
});

// R10 「页面标记」跟着存储走：别的面板实例（或者同步过来的改动）改了存储，这边的勾选框立刻跟着变。
// 会让它失败的生产代码改动：popup.js 没有跟着 storage.onChanged 里的 pageMarks 改勾选框。
test("R10 页面标记跟着存储走：存储在别处被改了，面板上的勾选框立刻跟着变", async () => {
  const ext = await launchExtension();
  const panel = await openPanel(ext.context, ext.extensionId);
  try {
    const worker = await serviceWorker(ext);
    const checked = () => panel.locator("#pageMarksToggle").isChecked();
    await waitFor(() => checked(), { label: "面板读完存储：没存过，页面标记默认开着" });

    await worker.evaluate(() => chrome.storage.sync.set({ pageMarks: false }));
    await waitFor(async () => (await checked()) === false, { label: "存储里关掉以后勾选框跟着不勾" });

    await worker.evaluate(() => chrome.storage.sync.set({ pageMarks: true }));
    await waitFor(() => checked(), { label: "存储里打开以后勾选框跟着勾上" });

    await worker.evaluate(() => chrome.storage.sync.remove("pageMarks"));
    await waitFor(() => checked(), { label: "存储里的这一项被删掉：按默认（开）显示" });
  } finally {
    await ext.close();
  }
});
