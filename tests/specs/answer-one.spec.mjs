// 「答一题」的用例（设计 §2.6）：快捷键 ⌥Q 只处理一道题，答上就停；面板上有「答一题」按钮；设置里多一行录制。
// 用例名用 Q 开头编号：Q3–Q10、Q12 盯内容脚本和面板按钮，Q11 盯设置里「答一题」那一行。
import fsp from "node:fs/promises";
import path from "node:path";
import { equal, ok } from "../lib/assert.mjs";
import { test, waitFor } from "../lib/harness.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { questionOf, startMockAi } from "../lib/mock-ai.mjs";
import { FIXTURES_DIR, startStaticServer } from "../lib/static-server.mjs";

// 显示跟平台有关：Mac 用符号，其它平台用 Ctrl+ 这种写法。这里写死两套字面量，不在测试里调 comboToDisplay。
const IS_MAC = process.platform === "darwin";
const DEFAULT_KEYS = IS_MAC ? { scan: "⌥S", toggle: "⌥A", single: "⌥Q" } : { scan: "Alt+S", toggle: "Alt+A", single: "Alt+Q" };
const RECORDED_KEYS = IS_MAC
  ? { scan: "⌥⇧K", toggle: "⌥⇧J", single: "⌥⇧L" }
  : { scan: "Alt+Shift+K", toggle: "Alt+Shift+J", single: "Alt+Shift+L" };

// 设置里三行录制的按钮和行内提示
const SCAN_RECORD = '[data-hotkey="scan"] .hotkey-record';
const SCAN_HINT = '[data-hotkey="scan"] .hotkey-hint';
const SINGLE_ITEM = '[data-hotkey="single"]';
const SINGLE_NAME = `${SINGLE_ITEM} .hotkey-name`;
const SINGLE_RECORD = `${SINGLE_ITEM} .hotkey-record`;
const SINGLE_CLEAR = `${SINGLE_ITEM} .hotkey-clear`;
const SINGLE_HINT = `${SINGLE_ITEM} .hotkey-hint`;

const RECORDING_TEXT = "请按下组合键…";
const HINT_DUPLICATE_SCAN = "和「扫描题目」重复了，请换一个组合键";
const HINT_DUPLICATE_TOGGLE = "和「开始 / 暂停」重复了，请换一个组合键";
const HINT_DUPLICATE_SINGLE = "和「答一题」重复了，请换一个组合键";

// 面板上那一行小字：三个键各跟着自己的叫法
const hotkeyLine = (scan, toggle, single) => `快捷键：${scan} 扫描 · ${toggle} 开始 / 暂停 · ${single} 答一题`;

/** 等某个元素的文字变成期望值（界面是从存储异步读回来再画的），到了再读一遍核对 */
async function waitText(panel, selector, expected) {
  try {
    await panel.waitForFunction(
      ([selector, expected]) => document.querySelector(selector)?.textContent === expected,
      [selector, expected],
      { timeout: 5000 },
    );
  } catch {
    const actual = await panel.locator(selector).textContent().catch(() => "（没有这个元素）");
    throw new Error(`等了 5 秒，「${selector}」的文字还没变成「${expected}」（现在是「${actual}」）`);
  }
  equal(await panel.locator(selector).textContent(), expected, `「${selector}」的文字`);
}

async function readStoredHotkeys(panel) {
  return panel.evaluate(() => chrome.storage.sync.get("hotkeys").then((data) => data.hotkeys));
}

/** 等存储里的 hotkeys 里列出来的每一项都变成期望值，再读回来核对（要求整个对象相等，没有多余的键） */
async function waitStoredHotkeys(panel, expected, label) {
  try {
    await panel.waitForFunction(
      (expected) =>
        chrome.storage.sync
          .get("hotkeys")
          .then((data) => data.hotkeys && Object.keys(expected).every((key) => data.hotkeys[key] === expected[key])),
      expected,
      { timeout: 5000 },
    );
  } catch {
    const actual = await readStoredHotkeys(panel);
    throw new Error(`等了 5 秒，存储里的 hotkeys 还不是 ${JSON.stringify(expected)}（现在是 ${JSON.stringify(actual)}）`);
  }
  equal(await readStoredHotkeys(panel), expected, label);
}

// 面板上那一行小字（「答一题」没另外说就是默认键 ⌥Q）
async function waitPanelLine(panel, scan, toggle, single = DEFAULT_KEYS.single) {
  await waitText(panel, "#hotkeyText", hotkeyLine(scan, toggle, single));
}

// ---- Q3–Q10、Q12：网页里的 ⌥Q 和面板上的「答一题」----

// 默认快捷键（AppSettings.DEFAULT_HOTKEYS）
const SCAN_KEY = "Alt+KeyS";
const TOGGLE_KEY = "Alt+KeyA";
const SINGLE_KEY = "Alt+KeyQ";

const MODEL_NAME = "答一题测试模型";
const API_KEY = "test-qlw-83fs";
const MODEL_ID = "answer-one-model-7";

// multi.html 的手写「模型分析结果」和答案：4 道题（单选、多选、两个填空）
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
const QUESTION_TEXTS = ANALYZE_RESULT.questions.map((question) => question.text);

const OPTION_IDS = ["q1-a", "q1-b", "q1-c", "q1-d", "q2-a", "q2-b", "q2-c", "q2-d"];
/** multi.html 的样子（手工核对的期望）：哪些选项勾上了、两个填空填了什么 */
function multiState(checked, q3 = "", q4 = "") {
  return { checked: OPTION_IDS.map((id) => [id, Boolean(checked[id])]), q3, q4 };
}
const NOTHING_ANSWERED = multiState({});
const Q1_ANSWERED = multiState({ "q1-b": true });
const Q1_Q2_ANSWERED = multiState({ "q1-b": true, "q2-a": true, "q2-c": true });
const ALL_ANSWERED = multiState({ "q1-b": true, "q2-a": true, "q2-c": true }, "巴黎", "塞纳河");

// 扫描键（只识别）的小提示：「发现 N 道题」
const SCAN_FOUND = /^发现 \d+ 道题$/;

const kinds = (requests) => requests.map((request) => request.kind);
/** 每个答题请求问的是哪道题 */
const askedQuestions = (requests) => requests.filter((request) => request.kind === "answer").map(questionOf);

/** 面板页里按网址找标签页（脚手架把面板页的 chrome.tabs.query 换成了只返回 http(s) 标签页的版本） */
function findTabId(panel, urlPart) {
  return panel.evaluate(async (part) => {
    const tab = (await chrome.tabs.query({})).find((item) => (item.url || "").includes(part));
    return tab ? tab.id : null;
  }, urlPart);
}

/** 这个标签页里的内容脚本能不能应答 getStatus */
function hasContentScript(panel, tabId) {
  return panel.evaluate(
    (tabId) => chrome.tabs.sendMessage(tabId, { action: "getStatus" }).then(() => true, () => false),
    tabId,
  );
}

/** 等这个标签页里的内容脚本就位 */
async function waitContentReady(panel, tabId) {
  await waitFor(() => hasContentScript(panel, tabId), { timeout: 45000, label: "测试页的内容脚本就位" });
}

/** 问这个标签页里的内容脚本现在的状态 */
function readContentStatus(panel, tabId) {
  return panel.evaluate((tabId) => chrome.tabs.sendMessage(tabId, { action: "getStatus" }), tabId);
}

/** 等整轮收尾：已答数到了，并且内容脚本不再处于答题中 */
async function waitAnsweringDone(panel, tabId, answered) {
  await waitFor(
    async () => {
      const status = await readContentStatus(panel, tabId);
      return status.answeredCount === answered && !status.isRunning;
    },
    { timeout: 30000, label: `${answered} 道题答完并且不在答题中` },
  );
}

function readMultiState(page) {
  return page.evaluate((ids) => ({
    checked: ids.map((id) => [id, document.getElementById(id).checked]),
    q3: document.getElementById("q3").value,
    q4: document.getElementById("q4").value,
  }), OPTION_IDS);
}

function readPanel(panel) {
  return panel.evaluate(() => ({
    questionCount: document.getElementById("questionCount").textContent.trim(),
    answeredCount: document.getElementById("answeredCount").textContent.trim(),
    startButtonText: document.getElementById("startBtnText").textContent.trim(),
  }));
}

/** 等面板上的数字和按钮文字变成期望的样子，到了再读一遍核对 */
async function waitPanel(panel, expected, label) {
  await waitFor(
    async () => {
      const state = await readPanel(panel);
      return Object.keys(expected).every((key) => state[key] === expected[key]);
    },
    { timeout: 30000, label },
  );
  equal(await readPanel(panel), expected, label);
}

/** 面板日志里的各行 */
function readPanelLog(panel) {
  return panel.evaluate(() =>
    Array.from(document.querySelectorAll("#logContent .log-item")).map((item) => item.innerText.replace(/\s+/g, " ").trim()),
  );
}

/** 面板日志里含这段文字的那一行，等到它出现；一直没有就带着全部日志报错 */
async function waitPanelLog(panel, text, label) {
  const line = await waitFor(
    async () => (await readPanelLog(panel)).find((item) => item.includes(text)) || false,
    { timeout: 30000, label },
  );
  ok(line, `${label}（面板日志：${(await readPanelLog(panel)).join(" | ")}）`);
  return line;
}

/**
 * 把 AI 请求拖慢 ms 毫秒，看得清「进行中」（模拟 AI 的分析请求是立刻回的，不定时的话扫描一闪就完）。
 * 包在 service worker 的 fetch 上：内容脚本的 AI 请求都经 background 转发。统计地址不拖慢；
 * 再调一次换成新的毫秒数（0 = 不拖慢）
 */
async function slowDownAi(ext, ms) {
  const worker = ext.context.serviceWorkers()[0] || (await ext.context.waitForEvent("serviceworker", { timeout: 45000 }));
  await worker.evaluate((ms) => {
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
    self.__aiDelayMs = ms;
  }, ms);
}

// ---- 页面小提示 ----
// 小提示 2 秒就消失、2 秒内再来一条会原地换字：在页面里盯着节点，加上、换文字、拿掉各记一笔

function watchPageToast(page) {
  return page.evaluate(() => {
    const log = [];
    const note = (type, node) => log.push({ type, text: node.textContent, at: Math.round(performance.now()) });
    new MutationObserver((records) => {
      for (const record of records) {
        for (const node of record.addedNodes) {
          if (node.id === "ai-answer-page-toast") note("added", node);
        }
        for (const node of record.removedNodes) {
          if (node.id === "ai-answer-page-toast") note("removed", node);
        }
        if (record.type === "childList" && record.target.id === "ai-answer-page-toast") {
          note("text", record.target);
        }
        if (record.type === "characterData" && record.target.parentElement?.id === "ai-answer-page-toast") {
          note("text", record.target.parentElement);
        }
      }
    }).observe(document, { childList: true, subtree: true, characterData: true });
    window.__toastLog = log;
  });
}

const readToastLog = (page) => page.evaluate(() => window.__toastLog);

/** 小提示日志现在有几条：在这之后出现的提示才算「这次按键」的 */
const toastMark = (page) => readToastLog(page).then((log) => log.length);

/** 从 mark 之后，页面小提示依次出现过哪些文字（同一条提示的「加上」「换字」不重复算） */
async function toastTextsSince(page, mark) {
  const texts = [];
  for (const entry of (await readToastLog(page)).slice(mark)) {
    if ((entry.type === "added" || entry.type === "text") && texts.at(-1) !== entry.text) texts.push(entry.text);
  }
  return texts;
}

/** 等页面小提示出现这段文字（从 mark 之后找） */
async function waitToast(page, text, label, mark = 0) {
  await waitFor(async () => (await toastTextsSince(page, mark)).includes(text), { label: `${label}（出现过的提示：${(await toastTextsSince(page, mark)).join(" → ")}）` });
}

/** 页面小提示现在的样子 */
async function readPageToast(page) {
  return page.evaluate(() => {
    const toast = document.getElementById("ai-answer-page-toast");
    if (!toast) return { present: false };
    return { present: true, text: toast.textContent };
  });
}

/** 按扫描键之前先等：上一条页面小提示已经撤掉，免得把旧提示当成这次「扫描结束」的信号 */
async function waitNoPageToast(page) {
  await waitFor(async () => !(await readPageToast(page)).present, { timeout: 8000, label: "上一条页面小提示已经撤掉" });
}

/** 按完扫描键，等扫描真的结束：页面小提示的文字是「发现 N 道题」才返回 */
function waitScanToast(page, label) {
  return waitFor(
    async () => {
      const toast = await readPageToast(page);
      return toast.present && SCAN_FOUND.test(toast.text) ? toast : false;
    },
    { label },
  );
}

/** 同一拍里连按两下（比手快）：组合键（如 Alt+KeyQ）的两个 keydown 在同一个同步块里派发到 window */
function pressTwiceAtOnce(page, combo) {
  const [modifier, code] = combo.split("+");
  return page.evaluate(
    ([modifier, code]) => {
      for (const _ of [0, 1]) {
        window.dispatchEvent(
          new KeyboardEvent("keydown", { code, [`${modifier.toLowerCase()}Key`]: true, bubbles: true, cancelable: true }),
        );
      }
    },
    [modifier, code],
  );
}

// ---- 起一套 ----

/** 起一套，只开面板（当前模型指向模拟 AI）；测试页由用例自己开 */
async function setupPanel() {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  const panel = await openPanel(ext.context, ext.extensionId);
  await addCustomModel(panel, { name: MODEL_NAME, baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
  const teardown = async () => {
    await ext.close();
    await ai.close();
    await server.close();
  };
  return { ai, ext, server, panel, teardown };
}

/** 起一套并打开 multi.html（4 道题），页面小提示开始记日志 */
async function setupMulti() {
  const env = await setupPanel();
  const page = await openFixturePage(env.ext.context, `${env.server.url}/multi.html`);
  const tabId = await findTabId(env.panel, "multi.html");
  ok(Number.isInteger(tabId), "前提：找到了测试页的标签页 id");
  await waitContentReady(env.panel, tabId);
  await watchPageToast(page);
  return { ...env, page, tabId };
}

/** 同一个标签页重新打开一页；点击计数从头数 */
async function reloadFlow(env, page, tabId, query = "") {
  await page.evaluate(() => sessionStorage.clear());
  await page.goto(`${env.server.url}/next.html${query ? `?${query}` : ""}`);
  await waitContentReady(env.panel, tabId);
}

// ---- 自动翻页测试页（next.html）----

// 手写的「模型分析结果」：选项 selector 直接指向输入框的 id，每一页都一样
const NEXT_ANALYZE_RESULT = {
  success: true,
  questions: [
    {
      index: 1,
      type: "single",
      text: "一页一题的测试题",
      options: [
        { label: "A", text: "1", selector: "#q-a" },
        { label: "B", text: "2", selector: "#q-b" },
        { label: "C", text: "3", selector: "#q-c" },
        { label: "D", text: "4", selector: "#q-d" },
      ],
    },
  ],
};
// 第 1 页的题是「1 + 1 等于几？」，答案是 2（B）；第 2 页是 3（C）；第 3 页是 4（D）
const ANSWER_PAGE_1 = { type: "single", answer: "B", explanation: "1 + 1 = 2" };
const ANSWER_PAGE_2 = { type: "single", answer: "C", explanation: "1 + 2 = 3" };
const ANSWER_PAGE_3 = { type: "single", answer: "D", explanation: "2 + 2 = 4" };
const THREE_ANSWERS = [ANSWER_PAGE_1, ANSWER_PAGE_2, ANSWER_PAGE_3];

const NOTHING_CLICKED = { next: 0, next2: 0, prev: 0, submit: 0 };
const NEXT_CLICKED_ONCE = { next: 1, next2: 0, prev: 0, submit: 0 };
// 只答完第 1 题（B），停在第 1 题
const PAGE_1_ANSWERED_B = {
  stem: "1. 1 + 1 等于几？",
  checked: [
    ["A", false],
    ["B", true],
    ["C", false],
    ["D", false],
  ],
  clicks: NOTHING_CLICKED,
};
// 停在第 2 题，答的是 C
const PAGE_2_ANSWERED_C = {
  stem: "2. 1 + 2 等于几？",
  checked: [
    ["A", false],
    ["B", false],
    ["C", true],
    ["D", false],
  ],
  clicks: NEXT_CLICKED_ONCE,
};
// 三题答完，停在第 3 题（D）
const FINISHED_3_PAGES = {
  stem: "3. 2 + 2 等于几？",
  checked: [
    ["A", false],
    ["B", false],
    ["C", false],
    ["D", true],
  ],
  clicks: { next: 2, next2: 0, prev: 0, submit: 0 },
};
const SUMMARY_ALL_ANSWERED = "自动翻页结束：共 3 页，答上 3 题，未答 0 题";

/** 自动翻页测试页现在的样子：停在哪道题、四个选项勾没勾、各按钮点了几次 */
async function readFlow(page) {
  return page.evaluate(() => {
    const section = document.querySelector("section.question.show") || document.querySelector("section.question");
    return {
      stem: section.querySelector(".stem").textContent,
      checked: ["A", "B", "C", "D"].map((letter) => [letter, section.querySelector(`input[value="${letter}"]`).checked]),
      clicks: { ...window.__clicks },
    };
  });
}

/** 开一页自动翻页测试页（query 是地址栏参数），等它的内容脚本就位，页面小提示开始记日志 */
async function openFlow(env, query = "") {
  const page = await openFixturePage(env.ext.context, `${env.server.url}/next.html${query ? `?${query}` : ""}`);
  const tabId = await findTabId(env.panel, "next.html");
  ok(Number.isInteger(tabId), "前提：找到了自动翻页测试页的标签页 id");
  await waitContentReady(env.panel, tabId);
  await watchPageToast(page);
  return { page, tabId };
}

/** 等这一轮跑完：先等到运行中，再等到不在运行 */
async function waitRunEnded(panel, tabId, label) {
  await waitFor(async () => (await readContentStatus(panel, tabId)).isRunning, { timeout: 45000, label: `${label}：进入答题中` });
  await waitFor(async () => !(await readContentStatus(panel, tabId)).isRunning, { timeout: 45000, label: `${label}：这一轮结束` });
}

/**
 * 网页里按扫描键，再按开始 / 暂停键。扫描键只识别不答题，要再按开始键才开答；
 * 「扫描结束」拿页面小提示当信号：它和 isScanning 复位是同一个同步块里的事
 */
async function scanThenStart(page) {
  await page.waitForFunction(() => !document.getElementById("ai-answer-page-toast"), null, { timeout: 10000 });
  await page.keyboard.press(SCAN_KEY);
  await waitScanToast(page, "扫描结束");
  await page.keyboard.press(TOGGLE_KEY);
}

// ---- 考试宝同构页 ----
// 要当成这个地址打开，内置模板才认得（页面内容由用例递进去）
const KSB_EXAM_URL = "https://s.kaoshibao.com/kaoshi/paper/exam/?id=1";
const KSB_SITE_ID = "kaoshibao_exam";
// 三道题的答案：木星（B）、夏天（B）、李白（A）
const KSB_ANSWERS = [
  { type: "single", answer: "B", explanation: "太阳系里体积最大的行星是木星" },
  { type: "single", answer: "B", explanation: "夏天白天最长" },
  { type: "single", answer: "A", explanation: "《静夜思》的作者是李白" },
];
const KSB_BASE = { prevClicks: 0, submitClicks: 0 };
// 只答了第 1 题：「下一题」「交卷」都没点
const KSB_Q1_ANSWERED = { ...KSB_BASE, page: 1, selected: ["B"], nextClicks: 0, optionClicks: [{ page: 1, letter: "B" }] };
// 用户自己点了「下一题」，答一题又答了第 2 题
const KSB_Q2_ANSWERED = { ...KSB_BASE, page: 2, selected: ["B"], nextClicks: 1, optionClicks: [{ page: 1, letter: "B" }, { page: 2, letter: "B" }] };

/** 把考试宝同构的翻页页递给浏览器 */
async function serveKsbExam(context) {
  const html = await fsp.readFile(path.join(FIXTURES_DIR, "kaoshibao-exam.html"), "utf8");
  await context.route("https://s.kaoshibao.com/kaoshi/paper/exam/*", (route) =>
    route.fulfill({ status: 200, contentType: "text/html; charset=utf-8", body: html }),
  );
}

/** 开一页考试宝同构页，等内置模板就位（模板是异步加载的，就位了才走模板扫描） */
async function openKsb(env) {
  const page = await openFixturePage(env.ext.context, KSB_EXAM_URL);
  const tabId = await findTabId(env.panel, "kaoshibao.com");
  ok(Number.isInteger(tabId), "前提：找到了考试宝同构页的标签页 id");
  await waitContentReady(env.panel, tabId);
  await watchPageToast(page);
  // page.evaluate 跑在页面自己的环境里，看不到内容脚本那边的变量：借面板页的 chrome.scripting 进去看
  await waitFor(
    () =>
      env.panel.evaluate(
        async ({ tabId, siteId }) => {
          const [{ result }] = await chrome.scripting.executeScript({
            target: { tabId },
            world: "ISOLATED",
            func: (siteId) => Boolean(window.siteMatcher && window.siteMatcher.getTemplate(siteId)),
            args: [siteId],
          });
          return result === true;
        },
        { tabId, siteId: KSB_SITE_ID },
      ),
    { timeout: 20000, label: "内置模板就位" },
  );
  return { page, tabId };
}

/** 考试宝同构页自己记的状态（深拷贝成普通数据） */
function readKsb(page) {
  return page.evaluate(() => JSON.parse(JSON.stringify(window.__state)));
}

// ---- Q11：设置里「答一题」那一行 ----

// 会让它失败的生产代码改动：
//   - popup.html 不加那一行小字的第三项、或者 popup.js 的 HOTKEY_ACTIONS 里没有「答一题」（设置里只有两行，小字只有两项）；
//   - 录到的组合不写 chrome.storage.sync 的 hotkeys，或者界面不从存储读（按钮上的字、小字不变，重开面板不恢复）；
//   - 「清除」没把那一项写成空串。
test("Q11 设置里「答一题」这一行：录到的组合写进存储并立刻显示、面板小字跟着变，重开面板能恢复；清除后那一项是空串、显示未设置", async () => {
  const ext = await launchExtension();
  const panel = await openPanel(ext.context, ext.extensionId);
  try {
    // 面板上：操作按钮下面那一行小字带三个键
    await waitPanelLine(panel, DEFAULT_KEYS.scan, DEFAULT_KEYS.toggle);

    // 设置弹窗：第三行叫「答一题」，初始显示默认键
    await panel.click("#openSettingsBtn");
    await waitText(panel, SINGLE_RECORD, DEFAULT_KEYS.single);
    equal(await panel.locator(SINGLE_NAME).textContent(), "答一题", "设置里第三行的叫法");
    equal(
      await panel.locator("#hotkeyList .hotkey-item").evaluateAll((items) => items.map((item) => item.dataset.hotkey)),
      ["scan", "toggle", "single"],
      "设置里的快捷键一共三行，「答一题」排在最后",
    );

    // 录制：故意先按 Shift 再按 Alt，存进去的修饰键顺序是固定的 Alt、Shift；另外两行还是默认值
    await panel.click(SINGLE_RECORD);
    await waitText(panel, SINGLE_RECORD, RECORDING_TEXT);
    await panel.keyboard.press("Shift+Alt+KeyL");
    await waitStoredHotkeys(panel, { scan: "Alt+KeyS", toggle: "Alt+KeyA", single: "Alt+Shift+KeyL" }, "第三行录到的组合写进了存储（另外两行还是默认值）");
    await waitText(panel, SINGLE_RECORD, RECORDED_KEYS.single);
    equal(await panel.locator(SINGLE_HINT).textContent(), "", "录完以后行内没有提示");
    await waitPanelLine(panel, DEFAULT_KEYS.scan, DEFAULT_KEYS.toggle, RECORDED_KEYS.single);

    // 重开面板：小字和设置里的第三行都从存储恢复，前两行没被带动
    await panel.close();
    const reopened = await openPanel(ext.context, ext.extensionId);
    await waitPanelLine(reopened, DEFAULT_KEYS.scan, DEFAULT_KEYS.toggle, RECORDED_KEYS.single);
    await reopened.click("#openSettingsBtn");
    await waitText(reopened, SINGLE_RECORD, RECORDED_KEYS.single);
    equal(await reopened.locator(SCAN_RECORD).textContent(), DEFAULT_KEYS.scan, "重开面板后「扫描题目」那一行还是默认键");

    // 清除：那一项写成空串，按钮显示「未设置」，面板上那一行小字跟着变
    await reopened.click(SINGLE_CLEAR);
    await waitStoredHotkeys(reopened, { scan: "Alt+KeyS", toggle: "Alt+KeyA", single: "" }, "点「清除」后那一项写成空串（另外两行不动）");
    await waitText(reopened, SINGLE_RECORD, "未设置");
    await waitPanelLine(reopened, DEFAULT_KEYS.scan, DEFAULT_KEYS.toggle, "未设置");
  } finally {
    await ext.close();
  }
});

// 会让它失败的生产代码改动：
//   - popup.js 录制时的重复检查只看「另一行」（HOTKEY_ACTIONS 里第一个不是自己的）：在「扫描题目」那一行录 ⌥Q 会被收下，
//     「答一题」那一行录到开始 / 暂停键也不拦；
//   - 取消录制、换一行录的时候只清前两行的提示，「答一题」那一行的提示留着。
test("Q11 三行之间互相查重：在「扫描题目」那一行录「答一题」的键不收，「答一题」那一行录扫描键或开始 / 暂停键也不收，都停在录制、存储不变；取消后提示清掉", async () => {
  const ext = await launchExtension();
  const panel = await openPanel(ext.context, ext.extensionId);
  try {
    await panel.click("#openSettingsBtn");
    await waitText(panel, SCAN_RECORD, DEFAULT_KEYS.scan);
    await waitText(panel, SINGLE_RECORD, DEFAULT_KEYS.single);

    // 「答一题」还是默认的 ⌥Q：在「扫描题目」那一行录 ⌥Q → 重复，不收
    await panel.click(SCAN_RECORD);
    await waitText(panel, SCAN_RECORD, RECORDING_TEXT);
    await panel.keyboard.press("Alt+KeyQ");
    await waitText(panel, SCAN_HINT, HINT_DUPLICATE_SINGLE);
    equal(await panel.locator(SCAN_RECORD).textContent(), RECORDING_TEXT, "在「扫描题目」那一行录「答一题」的键：还停在录制状态");
    equal(await readStoredHotkeys(panel), undefined, "重复的组合没有写进存储（还没存过）");
    await panel.keyboard.press("Escape");
    await waitText(panel, SCAN_RECORD, DEFAULT_KEYS.scan);
    equal(await panel.locator(SCAN_HINT).textContent(), "", "取消录制后「扫描题目」那一行的提示清掉了");

    // 「答一题」那一行：录到扫描键、开始 / 暂停键，各提示和谁重复
    await panel.click(SINGLE_RECORD);
    await waitText(panel, SINGLE_RECORD, RECORDING_TEXT);
    await panel.keyboard.press("Alt+KeyS");
    await waitText(panel, SINGLE_HINT, HINT_DUPLICATE_SCAN);
    await panel.keyboard.press("Alt+KeyA");
    await waitText(panel, SINGLE_HINT, HINT_DUPLICATE_TOGGLE);
    equal(await panel.locator(SINGLE_RECORD).textContent(), RECORDING_TEXT, "在「答一题」那一行录别的行已经绑定的键：还停在录制状态");
    equal(await readStoredHotkeys(panel), undefined, "三行都是默认值，存储没被写过");
    await panel.keyboard.press("Escape");
    await waitText(panel, SINGLE_RECORD, DEFAULT_KEYS.single);
    equal(await panel.locator(SINGLE_HINT).textContent(), "", "取消录制后「答一题」那一行的提示清掉了");

    // 「答一题」那一行出过提示以后换去录「扫描题目」：旧提示也要清掉，不能留在页面上
    await panel.click(SINGLE_RECORD);
    await panel.keyboard.press("Alt+KeyS");
    await waitText(panel, SINGLE_HINT, HINT_DUPLICATE_SCAN);
    await panel.click(SCAN_RECORD);
    await waitText(panel, SCAN_RECORD, RECORDING_TEXT);
    equal(await panel.locator(SINGLE_RECORD).textContent(), DEFAULT_KEYS.single, "换到别的行去录：这一行退出录制");
    equal(await panel.locator(SINGLE_HINT).textContent(), "", "换到别的行去录：这一行的提示清掉了");
  } finally {
    await ext.close();
  }
});

// 会让它失败的生产代码改动：
//   - popup.js 录制「答一题」时重新加回 AppSettings.recorderRejection 这类检查（Ctrl+KeyP 被拒）；
//   - modules/app-settings.js 的 getHotkeys 缺 single 时不补默认值（旧存储升级上来这一行显示「未设置」），
//     或者把补出来的默认值写回了存储。
test("Q11 「答一题」这一行不限制修饰键：Ctrl+KeyP 能录、写进存储并显示；旧存储里没有 single 时这一行显示默认的 ⌥Q，也不往存储里补写", async () => {
  const ext = await launchExtension();
  const panel = await openPanel(ext.context, ext.extensionId);
  try {
    // 旧版本留下的存储：只有 scan、toggle 两项
    const oldStorage = { scan: "Alt+Shift+KeyK", toggle: "Alt+Shift+KeyJ" };
    await panel.evaluate((hotkeys) => chrome.storage.sync.set({ hotkeys }), oldStorage);
    await waitPanelLine(panel, RECORDED_KEYS.scan, RECORDED_KEYS.toggle, DEFAULT_KEYS.single);
    await panel.click("#openSettingsBtn");
    await waitText(panel, SINGLE_RECORD, DEFAULT_KEYS.single);
    equal(await readStoredHotkeys(panel), oldStorage, "显示的是默认值，存储里没有多出 single 这一项");

    // Ctrl+KeyP：现在照收，写进存储并立刻显示
    await panel.click(SINGLE_RECORD);
    await waitText(panel, SINGLE_RECORD, RECORDING_TEXT);
    await panel.keyboard.press("Control+KeyP");
    await waitStoredHotkeys(
      panel,
      { ...oldStorage, single: "Ctrl+KeyP" },
      "按 Ctrl+KeyP：写进了存储（另外两项不动）",
    );
    await waitText(panel, SINGLE_RECORD, IS_MAC ? "⌃P" : "Ctrl+P");
    equal(await panel.locator(SINGLE_HINT).textContent(), "", "录下以后行内没有提示");
  } finally {
    await ext.close();
  }
});

// ---- Q3–Q7、Q10：multi.html 上的 ⌥Q ----

/** 重新打开 multi.html：内容脚本从头开始（没扫过、没答过） */
async function reloadMulti(env, page, tabId) {
  await page.reload();
  await waitContentReady(env.panel, tabId);
  await watchPageToast(page);
}

// 会让它失败的生产代码改动：
//   - content.js 的 onHotkey 不认 hotkeys.single（按 ⌥Q 没反应），或者认了却去走自动答题（答完整页、翻页）；
//   - answerLoop 的 maxAnswers 不生效（答完一道接着答第二道），或者答一题答完去点「下一题」（走了自动翻页的流程）；
//   - 连按两下时第二轮没在第一次 await 之前被挡住：同一道题答了两遍、多发了答题请求；
//   - 小提示的文字不对，或者答完以后发「完成」（面板日志里出现「全部完成」）。
test("Q3 ⌥Q 答第一道没答的：只答 1 道、不点「下一题」、提示「已答第 1 题」；再按答第 2 道；快速连按两下只答一道；都答完提示「本页的题都答完了」", async () => {
  const { ai, page, panel, tabId, teardown } = await setupMulti();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    // 页面上放一个「下一题」按钮数点击次数：答一题不该去点它
    const readNextClicks = () => page.evaluate(() => window.__nextClicks);
    await page.evaluate(() => {
      const button = document.createElement("button");
      button.id = "next";
      button.type = "button";
      button.textContent = "下一题";
      window.__nextClicks = 0;
      button.addEventListener("click", () => {
        window.__nextClicks += 1;
      });
      document.body.appendChild(button);
    });

    // 先用扫描键识别出 4 道题
    await page.keyboard.press(SCAN_KEY);
    await waitScanToast(page, "按 ⌥S：出现「发现 4 道题」的小提示");
    await waitNoPageToast(page);

    // 按 ⌥Q：只答第一道没答的
    let mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "按 ⌥Q", mark);
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 1, isRunning: false }, "只答了 1 道，答完不在运行");
    equal(await readMultiState(page), Q1_ANSWERED, "第 1 题答的是 B，别的题没动");
    equal(await readNextClicks(), 0, "没有点「下一题」");
    equal(kinds(ai.requests), ["analyze", "answer"], "扫描一次、只答一道");
    equal(await toastTextsSince(page, mark), ["已答第 1 题"], "这一下只有「已答第 1 题」一条提示");
    await waitPanelLog(panel, "已答第 1 题", "面板日志里也有「已答第 1 题」");

    // 再按：答第 2 道（多选）。答案 1.5 秒后才回，进行中面板显示运行态
    ai.setAnswers([{ ...ANSWERS[1], delayMs: 1500 }, ...ANSWERS.slice(2)]);
    mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitPanel(panel, { questionCount: "4", answeredCount: "1", startButtonText: "暂停答题" }, "答一题进行中：面板显示运行态");
    await waitToast(page, "已答第 2 题", "再按 ⌥Q", mark);
    equal(await readMultiState(page), Q1_Q2_ANSWERED, "第 2 题答的是 A、C");
    await waitPanel(panel, { questionCount: "4", answeredCount: "2", startButtonText: "开始自动答题" }, "答完回到未运行");
    equal(await readNextClicks(), 0, "还是没有点「下一题」");
    equal(kinds(ai.requests), ["analyze", "answer", "answer"], "再按一次只多一次答题请求");

    // 快速连按两下：同一拍里两个 keydown，只答一道（第 3 题，填空）
    ai.setAnswers([{ ...ANSWERS[2], delayMs: 1500 }, ...ANSWERS.slice(3)]);
    mark = await toastMark(page);
    await pressTwiceAtOnce(page, SINGLE_KEY);
    await waitToast(page, "已答第 3 题", "快速连按两下", mark);
    await waitFor(async () => (await readContentStatus(panel, tabId)).isRunning === false, { label: "连按两下：这一轮结束" });
    equal(await askedQuestions(ai.requests), QUESTION_TEXTS.slice(0, 3), "连按两下：第 3 题只问了一次，第 4 题没问");
    equal(await readMultiState(page), { ...Q1_Q2_ANSWERED, q3: "巴黎" }, "第 3 题填上了，第 4 题没动");
    equal(await toastTextsSince(page, mark), ["已答第 3 题"], "连按两下只有一条结果提示");

    // 再按：答最后一道
    ai.setAnswers(ANSWERS.slice(3));
    mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 4 题", "答最后一道", mark);
    equal(await readMultiState(page), ALL_ANSWERED, "4 道题全部答上");
    equal(await readNextClicks(), 0, "「下一题」一下都没点");

    // 本页都答完了：再按不重新扫描、不发请求
    const before = ai.requests.length;
    mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "本页的题都答完了", "都答完以后再按", mark);
    await page.waitForTimeout(1500);
    equal(ai.requests.length, before, "都答完以后再按：不重新扫描、不发答题请求");
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 4, isRunning: false }, "还是 4 道题都答了、不在运行");
    equal(
      (await readPanelLog(panel)).filter((line) => line.includes("全部完成")),
      [],
      "答一题不发「完成」",
    );
  } finally {
    await teardown();
  }
});

// 会让它失败的生产代码改动：
//   - content.js 的 answerOne 在没扫过时不先扫描（直接说「都答完了」，或者拿着空的题目列表去答）；
//   - 先扫描的这一步走了「扫完接着自动答」（扫到题就把整页答完），或者把扫描键的「发现 N 道题」提示也弹了出来；
//   - 没扫到题时不提示「未发现题目」。
test("Q4 没扫过直接按 ⌥Q：先扫描（只扫不答）再答一道；没有题的页面提示「未发现题目」", async () => {
  const { ai, ext, server, page, panel, tabId, teardown } = await setupMulti();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    let mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "没扫过直接按 ⌥Q", mark);
    equal(kinds(ai.requests), ["analyze", "answer"], "先扫描一次，再答一道");
    equal(await toastTextsSince(page, mark), ["已答第 1 题"], "只有结果提示：扫描那一步不弹「发现 N 道题」");
    equal(await readMultiState(page), Q1_ANSWERED, "答的是第 1 题，别的题没动");
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 1, isRunning: false }, "答完不在运行");

    // 没有题的页面：提示「未发现题目」，没有答题请求
    await ext.context.route("**/nothing.html", (route) =>
      route.fulfill({
        status: 200,
        contentType: "text/html; charset=utf-8",
        body: "<!doctype html><html><head><title>没有题</title></head><body><p>这一页没有题</p></body></html>",
      }),
    );
    const blank = await openFixturePage(ext.context, `${server.url}/nothing.html`);
    const blankTabId = await findTabId(panel, "nothing.html");
    ok(Number.isInteger(blankTabId), "前提：找到了空白页的标签页 id");
    await waitContentReady(panel, blankTabId);
    await watchPageToast(blank);
    ai.setAnalyze({ success: false, questions: [] });
    const before = ai.requests.length;
    mark = await toastMark(blank);
    await blank.keyboard.press(SINGLE_KEY);
    await waitToast(blank, "未发现题目", "没有题的页面按 ⌥Q", mark);
    await blank.waitForTimeout(1000);
    equal(kinds(ai.requests).slice(before), ["analyze"], "扫描了一次，没有答题请求");
    equal(await readContentStatus(panel, blankTabId), { questionCount: 0, answeredCount: 0, isRunning: false }, "没扫到题：不在运行");
  } finally {
    await teardown();
  }
});

// 会让它失败的生产代码改动：
//   - content.js 的 answerOne 发现题目元素不在文档里了也不重新扫描（拿旧题目去点已经不在页面上的元素，还说「已答」）；
//   - 扫到过的题都答了、页面又换了题，再按 ⌥Q 只说「都答完了」不去重新扫描；
//   - 整页跳转过来的新页面上 answerOne 不先扫描；
//   - 答一题答完顺手点了「下一题」。
test("Q5 页内换了题再按 ⌥Q：重新扫描后答新题，不点「下一题」；整页跳转之后按 ⌥Q 同样", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(NEXT_ANALYZE_RESULT);
    ai.setAnswers(THREE_ANSWERS);
    const { page, tabId } = await openFlow(env);

    // 第 1 题：没扫过，先扫再答
    let mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "第 1 题按 ⌥Q", mark);
    equal(await readFlow(page), PAGE_1_ANSWERED_B, "答的是第 1 题（B），「下一题」没点");
    equal(kinds(ai.requests), ["analyze", "answer"], "先扫再答");

    // 用户自己点了「下一题」：页面原地换题，上次扫描到的元素已经不在文档里
    await page.click("#next");
    equal((await readFlow(page)).stem, "2. 1 + 2 等于几？", "前提：页面换到了第 2 题");
    mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "换题以后按 ⌥Q", mark);
    equal(await readFlow(page), PAGE_2_ANSWERED_C, "重新扫描后答的是新题（C）；「下一题」只有刚才自己点的那一下");
    equal(kinds(ai.requests), ["analyze", "answer", "analyze", "answer"], "换题以后重新扫描了一次再答");
    equal(await readContentStatus(panel, tabId), { questionCount: 1, answeredCount: 1, isRunning: false }, "答完不在运行");

    // 这一页的题答完了：再按不重新扫描
    const before = ai.requests.length;
    mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "本页的题都答完了", "答完以后再按", mark);
    await page.waitForTimeout(1000);
    equal(ai.requests.length, before, "没有重新扫描，也没有答题请求");

    // 整页跳转：新的文档里什么都没扫过，按 ⌥Q 先扫再答
    await reloadFlow(env, page, tabId, "mode=full");
    await watchPageToast(page);
    ai.setAnswers(THREE_ANSWERS);
    mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "整页跳转版的第 1 页按 ⌥Q", mark);
    equal(await readFlow(page), PAGE_1_ANSWERED_B, "第 1 页：答的是 B，「下一题」没点");

    await Promise.all([page.waitForURL(/mode=full&p=2/), page.click("#next")]);
    await waitContentReady(panel, tabId);
    await watchPageToast(page);
    equal((await readFlow(page)).stem, "2. 1 + 2 等于几？", "前提：整页跳到了第 2 页");
    mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "整页跳转版的第 2 页按 ⌥Q", mark);
    equal(await readFlow(page), PAGE_2_ANSWERED_C, "第 2 页：先扫再答，答的是 C");
    equal(
      kinds(ai.requests),
      ["analyze", "answer", "analyze", "answer", "analyze", "answer", "analyze", "answer"],
      "每换一次页面扫描一次、只答一道",
    );
  } finally {
    await teardown();
  }
});

// 会让它失败的生产代码改动：
//   - content.js 的 answerOne 不看 isRunning：自动答题运行中按 ⌥Q 又开一轮，同一道题多发了答题请求，或者把自动答题顶掉；
//   - answerOne 不看 isScanning：扫描进行中按 ⌥Q，等扫描完了接着答一道。
// 开头先确认平时按 ⌥Q 是好的：「忽略」和「按了没反应」看起来一样，不先答一道的话这条用例分不清两者。
test("Q6 自动答题运行中按 ⌥Q：忽略，不影响自动答题；扫描进行中也忽略", async () => {
  const env = await setupMulti();
  const { ai, ext, page, panel, tabId, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);

    // 前提：平时按 ⌥Q 是好的（答了第 1 题）
    await page.keyboard.press(SCAN_KEY);
    await waitScanToast(page, "按 ⌥S：出现「发现 4 道题」的小提示");
    await waitNoPageToast(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "平时按 ⌥Q");
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 1, isRunning: false }, "答了一道，不在运行");

    // 接着按开始 / 暂停键自动答剩下的 3 道。运行中按 ⌥Q（连按两下也一样）：忽略，自动答题照常答完
    ai.setAnswers([{ ...ANSWERS[1], delayMs: 2500 }, ...ANSWERS.slice(2)]);
    await waitNoPageToast(page);
    let mark = await toastMark(page);
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(() => kinds(ai.requests).filter((kind) => kind === "answer").length >= 2, { label: "自动答题的第 1 个答题请求已经发出" });
    await waitPanel(panel, { questionCount: "4", answeredCount: "1", startButtonText: "暂停答题" }, "自动答题进行中");
    await page.keyboard.press(SINGLE_KEY);
    await pressTwiceAtOnce(page, SINGLE_KEY);
    await waitAnsweringDone(panel, tabId, 4);
    equal(await readMultiState(page), ALL_ANSWERED, "自动答题照常答完 4 道题");
    equal(await askedQuestions(ai.requests), QUESTION_TEXTS, "每道题只问了一次，没有多出来的请求");
    equal(kinds(ai.requests), ["analyze", "answer", "answer", "answer", "answer"], "扫描一次、答四道，没有第二轮");
    equal(
      (await toastTextsSince(page, mark)).filter((text) => /已答第|没拿到答案|都答完了/.test(text)),
      [],
      "运行中按 ⌥Q 没有任何反应：没有答一题的提示",
    );

    // 扫描进行中按 ⌥Q：忽略。把 AI 请求拖慢到 1.5 秒，扫描进行中才按得进去
    await reloadMulti(env, page, tabId);
    await slowDownAi(ext, 1500);
    ai.setAnswers(ANSWERS);
    const before = ai.requests.length;
    await page.keyboard.press(SCAN_KEY);
    await page.keyboard.press(SINGLE_KEY);
    await waitScanToast(page, "扫描结束：出现「发现 4 道题」的小提示");
    await page.waitForTimeout(2500);
    equal(kinds(ai.requests).slice(before), ["analyze"], "扫描进行中按 ⌥Q：扫描照常结束，没有答题请求");
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 0, isRunning: false }, "扫完没在答题");
    equal(await readMultiState(page), NOTHING_ANSWERED, "一道都没答");
  } finally {
    await teardown();
  }
});

// 会让它失败的生产代码改动：
//   - content.js 答一题没拿到答案时提示「已答」（把没答上的也算答上），或者提示的文字不对；
//   - 再按一次不去重试同一道（跳到下一道），或者把没答上的那道记成「已答」。
test("Q7 没拿到答案：提示「第 1 题没拿到答案，可以再按一次重试」；再按一次重试的还是这一道", async () => {
  const { ai, page, panel, tabId, teardown } = await setupMulti();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    await page.keyboard.press(SCAN_KEY);
    await waitScanToast(page, "按 ⌥S：出现「发现 4 道题」的小提示");
    await waitNoPageToast(page);
    const RETRY_HINT = "第 1 题没拿到答案，可以再按一次重试";

    // 模型出错：没答上，页面没动
    ai.setAnswers([{ ...ANSWERS[0], fail: true }, ...ANSWERS.slice(1)]);
    let mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, RETRY_HINT, "模型出错", mark);
    equal(await readMultiState(page), NOTHING_ANSWERED, "页面一道都没动");
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 0, isRunning: false }, "没算答上，答完不在运行");
    equal(await askedQuestions(ai.requests), [QUESTION_TEXTS[0]], "问的是第 1 题");

    // 模型没给答案（正常返回，但答案是空的）：同样没答上
    ai.setAnswers([{ type: "single", explanation: "不确定" }, ...ANSWERS.slice(1)]);
    mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, RETRY_HINT, "模型没给答案", mark);
    equal(await readMultiState(page), NOTHING_ANSWERED, "页面还是没动");
    equal(await askedQuestions(ai.requests), [QUESTION_TEXTS[0], QUESTION_TEXTS[0]], "重试的还是第 1 题");

    // 第三次：答上了
    ai.setAnswers(ANSWERS);
    mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "第三次按 ⌥Q", mark);
    equal(await readMultiState(page), Q1_ANSWERED, "答的是第 1 题，别的题没动");
    equal(await askedQuestions(ai.requests), [QUESTION_TEXTS[0], QUESTION_TEXTS[0], QUESTION_TEXTS[0]], "三次问的都是第 1 题");
  } finally {
    await teardown();
  }
});

// 会让它失败的生产代码改动：
//   - content.js 的 answerOne 结束时自己发了「完成」，或者面板停在「暂停答题」不回来；
//   - 被打断的那一轮照样弹「已答第 N 题」；暂停后新一轮的 answerLoop 又去答下一道（多发了答题请求）。
test("Q10 答一题进行中按 ⌥A 暂停：在途那题做完后停住，之后没有新的请求，也不弹结果提示", async () => {
  const { ai, page, panel, tabId, teardown } = await setupMulti();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([{ ...ANSWERS[0], delayMs: 2500 }, ...ANSWERS.slice(1)]);
    await page.keyboard.press(SCAN_KEY);
    await waitScanToast(page, "按 ⌥S：出现「发现 4 道题」的小提示");
    await waitNoPageToast(page);

    // 答一题进行中（答案 2.5 秒后才回）按开始 / 暂停键：暂停
    let mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitFor(() => kinds(ai.requests).includes("answer"), { label: "第 1 题的答题请求已经发出" });
    await waitPanel(panel, { questionCount: "4", answeredCount: "0", startButtonText: "暂停答题" }, "答一题进行中");
    await page.keyboard.press(TOGGLE_KEY);
    await waitPanelLog(panel, "第 1 题已完成", "在途的那一题做完");
    await waitFor(async () => !(await readContentStatus(panel, tabId)).isRunning, { label: "暂停后不在运行" });

    // 停住以后没有新的请求（观察一阵，比一次答题的延迟还久）
    await page.waitForTimeout(3000);
    equal(await askedQuestions(ai.requests), [QUESTION_TEXTS[0]], "只有刚才在途的那一个答题请求");
    equal(await readMultiState(page), Q1_ANSWERED, "在途的答案回来了、填到了页面上；别的题没动");
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 1, isRunning: false }, "停住：不在运行");
    equal(await readPanel(panel), { questionCount: "4", answeredCount: "1", startButtonText: "开始自动答题" }, "面板回到未运行");
    equal(await toastTextsSince(page, mark), ["已暂停"], "被打断的那一轮不再弹结果提示");
  } finally {
    await teardown();
  }
});

// 会让它失败的生产代码改动：
//   - content.js 的 answerOne 开始新一轮时不等上一轮退完（activeRunPromise 没挂上）：上一轮在途的答案还没回来，
//     新一轮把第 1 题又答了一遍（第 1 题问了两次模型）；
//   - 等的时候没再看运行号（被暂停的那一轮复位时把新一轮的运行态也清了）。
test("Q10 暂停后马上再按 ⌥Q：新一轮等上一轮退完，接着答下一道，同一道题不答两遍", async () => {
  const { ai, page, panel, tabId, teardown } = await setupMulti();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([{ ...ANSWERS[0], delayMs: 2500 }, ...ANSWERS.slice(1)]);
    await page.keyboard.press(SCAN_KEY);
    await waitScanToast(page, "按 ⌥S：出现「发现 4 道题」的小提示");
    await waitNoPageToast(page);

    // 答一题进行中按开始 / 暂停键，紧接着再按 ⌥Q（上一轮的答案还在路上）
    const mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitFor(() => kinds(ai.requests).includes("answer"), { label: "第 1 题的答题请求已经发出" });
    await page.keyboard.press(TOGGLE_KEY);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 2 题", "暂停后马上再按 ⌥Q", mark);

    equal(await askedQuestions(ai.requests), QUESTION_TEXTS.slice(0, 2), "第 1 题是被打断的那一轮答完的，新一轮答的是第 2 题");
    equal(await readMultiState(page), Q1_Q2_ANSWERED, "第 1、2 题都答上了，第 3、4 题没动");
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 2, isRunning: false }, "答完不在运行");
    equal(await toastTextsSince(page, mark), ["已暂停", "已答第 2 题"], "被打断的那一轮不弹结果，只有新一轮的");
  } finally {
    await teardown();
  }
});

// ---- Q8：面板上的「答一题」按钮 ----

// 会让它失败的生产代码改动：
//   - popup.html 没有这个按钮，或者 popup.js 点了不发 answerOne 消息（content.js 里也没有对应的分支）；
//   - popup.js 的亮灰没收拢：没扫到题时能点，扫描中（扫到过题以后再扫）、答题中不置灰，或者答完以后一直灰着；
//   - 面板重开时的状态恢复漏了它，收到 stateChange 不跟着变；
//   - content.js 收到面板的 answerOne 消息时不读当前模型（用的是上一次扫描时的模型）。
test("Q8 面板「答一题」按钮：和 ⌥Q 一样只答一道；没扫到题、扫描中、答题中都置灰；用的是现在的模型", async () => {
  const { ai, ext, page, panel, tabId, teardown } = await setupMulti();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    const button = panel.locator("#answerOneBtn");
    equal((await button.textContent()).trim(), "答一题", "面板上有「答一题」按钮");
    ok(await button.isDisabled(), "还没扫到题：「答一题」置灰");

    // 扫到题以后才亮
    await panel.click("#scanBtn");
    await waitPanel(panel, { questionCount: "4", answeredCount: "0", startButtonText: "开始自动答题" }, "扫描只识别：一道没答");
    await waitFor(async () => !(await button.isDisabled()), { label: "扫到题以后「答一题」可点" });

    // 扫到过题以后再扫一次（把 AI 请求拖慢到 1.5 秒，看得清）：扫描进行中「答一题」跟着置灰，扫完恢复
    await slowDownAi(ext, 1500);
    await panel.click("#scanBtn");
    await waitFor(async () => (await button.isDisabled()) && (await panel.locator("#scanBtn").isDisabled()), {
      label: "扫描中：「答一题」和「扫描」都置灰",
    });
    await panel.waitForFunction(() => !document.getElementById("scanBtn").disabled, null, { timeout: 30000 });
    await waitFor(async () => !(await button.isDisabled()), { label: "扫完「答一题」恢复可点" });
    equal(await readPanel(panel), { questionCount: "4", answeredCount: "0", startButtonText: "开始自动答题" }, "再扫一次：还是 4 道题、一道没答");
    await slowDownAi(ext, 0);

    // 扫完以后换了当前模型：答一题用的是现在的模型（面板发的消息不带配置，内容脚本自己读）
    const SECOND_KEY = "test-oid-second";
    const SECOND_MODEL = "answer-one-model-8";
    await addCustomModel(panel, { name: "后来换的模型", baseUrl: ai.url, apiKey: SECOND_KEY, model: SECOND_MODEL });
    await waitNoPageToast(page);
    await button.click();
    await waitToast(page, "已答第 1 题", "点「答一题」");
    equal(await readMultiState(page), Q1_ANSWERED, "只答了第 1 题");
    equal(await askedQuestions(ai.requests), [QUESTION_TEXTS[0]], "只有一次答题请求");
    equal(
      { model: ai.requests.at(-1).model, auth: ai.requests.at(-1).auth },
      { model: SECOND_MODEL, auth: `Bearer ${SECOND_KEY}` },
      "答题请求带的是换过的模型和密钥",
    );
    await waitPanel(panel, { questionCount: "4", answeredCount: "1", startButtonText: "开始自动答题" }, "面板同步成答了一道");
    await waitPanelLog(panel, "已答第 1 题", "面板日志里有「已答第 1 题」");

    // 答一题进行中置灰；答完恢复
    ai.setAnswers([{ ...ANSWERS[1], delayMs: 2500 }, ...ANSWERS.slice(2)]);
    await waitNoPageToast(page);
    await button.click();
    await waitPanel(panel, { questionCount: "4", answeredCount: "1", startButtonText: "暂停答题" }, "答一题进行中：面板显示运行态");
    ok(await button.isDisabled(), "答一题进行中：「答一题」置灰");
    await waitToast(page, "已答第 2 题", "第二次点「答一题」");
    await waitFor(async () => !(await button.isDisabled()), { label: "答完以后「答一题」恢复可点" });
    equal(await readMultiState(page), Q1_Q2_ANSWERED, "再点一次答第 2 题");
    equal(await askedQuestions(ai.requests), QUESTION_TEXTS.slice(0, 2), "每点一次只多一次答题请求");

    // 自动答题运行中也置灰
    ai.setAnswers([{ ...ANSWERS[2], delayMs: 2500 }, ANSWERS[3]]);
    await waitNoPageToast(page);
    await page.keyboard.press(TOGGLE_KEY);
    await waitPanel(panel, { questionCount: "4", answeredCount: "2", startButtonText: "暂停答题" }, "自动答题进行中");
    ok(await button.isDisabled(), "自动答题运行中：「答一题」置灰");
    await waitAnsweringDone(panel, tabId, 4);
    await waitFor(async () => !(await button.isDisabled()), { label: "自动答题答完：「答一题」恢复可点" });
    equal(await readMultiState(page), ALL_ANSWERED, "自动答题照常答完 4 道题");

    // 重开面板：扫到过题、现在不在运行，「答一题」是可点的
    await panel.close();
    const reopened = await openPanel(ext.context, ext.extensionId);
    await reopened.waitForFunction(() => !document.getElementById("answerOneBtn").disabled, null, { timeout: 10000 });
    equal(await readPanel(reopened), { questionCount: "4", answeredCount: "4", startButtonText: "开始自动答题" }, "重开面板：数字恢复");
  } finally {
    await teardown();
  }
});

// 会让它失败的生产代码改动：
//   - popup.js 的 onPanelHotkey 不认「答一题」的键（焦点在面板上按 ⌥Q 没反应）；
//   - 没扫过时只扫描不接着答，或者没扫到题也去点灰着的按钮。
test("Q8 焦点在面板页上按 ⌥Q：和点「答一题」一样；没扫过时先扫再答一道", async () => {
  const { ai, page, panel, tabId, teardown } = await setupMulti();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    await panel.bringToFront();

    // 没扫过：先扫再答一道
    let mark = await toastMark(page);
    await panel.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "面板页上按 ⌥Q（没扫过）", mark);
    equal(kinds(ai.requests), ["analyze", "answer"], "先扫再答一道");
    equal(await readMultiState(page), Q1_ANSWERED, "答的是第 1 题");
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 1, isRunning: false }, "答完不在运行");

    // 扫过了：再按答下一道
    await waitNoPageToast(page);
    mark = await toastMark(page);
    await panel.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 2 题", "面板页上再按 ⌥Q", mark);
    equal(await readMultiState(page), Q1_Q2_ANSWERED, "答的是第 2 题");
    equal(await askedQuestions(ai.requests), QUESTION_TEXTS.slice(0, 2), "每按一次只答一道");
  } finally {
    await teardown();
  }
});

// ---- Q9：考试宝同构页 ----

// 会让它失败的生产代码改动：
//   - content.js 的 answerOne 在考试宝同构页上没走模板扫描（去问模型分析），或者选项没有 input 时点不中；
//   - 答一题答完去点「下一题」或「交卷」；
//   - 网站答完把题目重画了一遍（元素都换了），再按 ⌥Q 把它当成换了题：重新扫描、再问一次模型；
//   - 用户自己点了「下一题」换到新题以后，扫到的题都答过了就不重新扫描（只说「都答完了」）。
test("Q9 考试宝同构页（选项没有 input）：⌥Q 选中正确的选项，不点「下一题」，「交卷」不点；换到下一题再按 ⌥Q 答新题", async () => {
  const env = await setupPanel();
  const { ai, ext, panel, teardown } = env;
  try {
    await serveKsbExam(ext.context);
    ai.setAnswers(KSB_ANSWERS);
    const { page, tabId } = await openKsb(env);

    // 没扫过：走内置模板扫描（不问模型分析），点中第 1 题的 B
    let mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "考试宝同构页按 ⌥Q", mark);
    equal(await readKsb(page), KSB_Q1_ANSWERED, "第 1 题点中了 B；「下一题」「上一题」「交卷」都没点");
    equal(kinds(ai.requests), ["answer"], "走的是内置模板：模型只收到答题请求");
    equal(await readContentStatus(panel, tabId), { questionCount: 1, answeredCount: 1, isRunning: false }, "答完不在运行");

    // 这一页答完了（网站选中后把题目重画了一遍）：再按只提示，不再点选项、不问模型
    const before = ai.requests.length;
    mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "本页的题都答完了", "同一页再按 ⌥Q", mark);
    await page.waitForTimeout(1000);
    equal(await readKsb(page), KSB_Q1_ANSWERED, "选项没有被再点一遍");
    equal(ai.requests.length, before, "没有新的请求");

    // 用户自己点了「下一题」：页面原地换题，再按 ⌥Q 重新扫描、答第 2 题
    await page.getByRole("button", { name: "下一题" }).click();
    equal((await readKsb(page)).page, 2, "前提：页面换到了第 2 题");
    mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "换到第 2 题以后按 ⌥Q", mark);
    equal(await readKsb(page), KSB_Q2_ANSWERED, "第 2 题点中了 B；「下一题」只有自己点的那一下，「交卷」没点");
    equal(kinds(ai.requests), ["answer", "answer"], "重新走模板扫描，只多一次答题请求");
  } finally {
    await teardown();
  }
});

// ---- Q12：自动流程出错停住的时候 ----

// 会让它失败的生产代码改动：
//   - content.js 的 answerOne 答完把停住的流程清掉（autoFlow = null），或者 answerLoop 开头不重置 pageRun.hadError，
//     之后点「开始」从第 1 页重新数、或者又报一次「作答出错」；
//   - answerOne 答完顺手点了「下一题」、或者发「完成」；
//   - answerLoop 里 autoFlow.answered 不累加，结束汇报里的题数不对。
test("Q12 自动流程出错停住时按 ⌥Q：这一道答上、不点「下一题」，流程保留，之后点「开始」接着翻", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(NEXT_ANALYZE_RESULT);
    ai.setAnswers([{ ...ANSWER_PAGE_1, fail: true }]);
    const { page, tabId } = await openFlow(env);

    // 自动翻页：第 1 题模型出错，停在这一页
    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "出错停住");
    await waitPanelLog(panel, "作答出错，停在这一页", "出错停住的日志");
    equal(await readContentStatus(panel, tabId), { questionCount: 1, answeredCount: 0, isRunning: false }, "出错停住：不在运行，这一题没算答上");

    // 按 ⌥Q：只答这一道，停住的流程原样留着
    ai.setAnswers(THREE_ANSWERS);
    let mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "出错停住时按 ⌥Q", mark);
    equal(await readFlow(page), PAGE_1_ANSWERED_B, "这一题答上了（B），「下一题」「交卷」没点");
    equal(await readContentStatus(panel, tabId), { questionCount: 1, answeredCount: 1, isRunning: false }, "答完不在运行");
    equal(kinds(ai.requests), ["analyze", "answer", "answer"], "出错那次一次、⌥Q 一次，没有重新扫描、没有翻页");

    // 之后点面板上的「开始」：从这一页接着翻完
    await panel.click("#startBtn");
    await waitRunEnded(panel, tabId, "点开始以后");
    await waitPanelLog(panel, SUMMARY_ALL_ANSWERED, "接着翻完三页的结束汇报");
    equal(await readFlow(page), FINISHED_3_PAGES, "接着翻到第 3 题；「下一题」点了两回，「交卷」没点");
    equal(
      kinds(ai.requests),
      ["analyze", "answer", "answer", "analyze", "answer", "analyze", "answer"],
      "续跑时这一页不重新扫描，第 2、3 页各扫一次",
    );
    equal(
      (await readPanelLog(panel)).filter((line) => line.includes("作答出错")).length,
      1,
      "没有再报一次「作答出错」",
    );
  } finally {
    await teardown();
  }
});

// ---- Q13–Q15：答一题不说假话 ----

/** 面板日志里包含这段文字的那一条（带级别 class，用来核对 info / warning） */
function findPanelLogItem(panel, text) {
  return panel.evaluate((text) => {
    const item = Array.from(document.querySelectorAll("#logContent .log-item")).find((node) =>
      node.innerText.includes(text),
    );
    return item ? { text: item.innerText.replace(/\s+/g, " ").trim(), level: item.className } : null;
  }, text);
}

/** 在扩展的题库管理页里建一个题库并绑定到测试站点（同 question-bank.spec 的手法） */
async function bindLocalBank(env, questions) {
  const bankPage = await env.ext.context.newPage();
  await bankPage.goto(`chrome-extension://${env.ext.extensionId}/question-bank.html`);
  return bankPage.evaluate(async (questions) => {
    const bankId = await window.QuestionBankManager.importBank("仅题库用例.csv", questions, "multi_column");
    await window.QuestionBankManager.setBinding("127.0.0.1", "本地回归站点", [bankId]);
    return bankId;
  }, questions);
}

// 会让它失败的生产代码改动：
//   - content.js 的 answerLoop 在 applyAnswerDirectly 回来后无条件 question.answered = true：
//     模型回「B. 巴黎」时选项没点上，却提示「已答第 1 题」、已答数涨了；
//   - 答完不对照页面核对：模型回一个对不上任何选项的乱答案，也当成答上；
//   - 归一得太松：整个答案能精确对上选项时还去取开头的字母。
test("Q13 ⌥Q 核对答案真的落到了页面上：模型回「B. 巴黎」也点中 B 并留一句归一；对不上任何选项的乱答案不当成答上、已答数不涨，提示答案没填到页面上", async () => {
  const env = await setupMulti();
  const { ai, page, panel, tabId, teardown } = env;
  try {
    // 模型回「B. 巴黎」：先归一成 B，再点中选项 B
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([{ type: "single", answer: "B. 巴黎", explanation: "法国的首都是巴黎" }, ...ANSWERS.slice(1)]);
    let mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "模型回「B. 巴黎」", mark);
    equal(await readMultiState(page), Q1_ANSWERED, "选项 B 真的被选中了，别的题没动");
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 1, isRunning: false }, "只答了 1 道，答完不在运行");
    await waitPanelLog(panel, "已按开头的字母", "日志里留了归一的说明");

    // 换一页重新来：模型回一个对不上任何选项的乱答案
    await reloadMulti(env, page, tabId);
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([{ type: "single", answer: "不知道", explanation: "不确定" }, ...ANSWERS.slice(1)]);
    mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "第 1 题的答案没有填到页面上，可以再按一次重试", "乱答案", mark);
    equal(await readMultiState(page), NOTHING_ANSWERED, "选项一个都没点上，页面没动");
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 0, isRunning: false }, "没标已答，已答数没涨");
    await waitPanelLog(panel, "第 1 题的答案没有填到页面上", "面板日志也照实说");
    const texts = await toastTextsSince(page, mark);
    equal(
      texts.filter((text) => text.includes("已答第 1 题")),
      [],
      "没答上就不显示「已答第 1 题」",
    );
  } finally {
    await teardown();
  }
});

// 会让它失败的生产代码改动：
//   - content.js 的 answerOne 在 await 上一轮之后不再判一次题新不新：上一轮在途的答案答完、页面自己跳到下一题，
//     这一轮拿着旧题目的列表空转，答眼前的新题成了「本页的题都答完了」；
//   - answerLoop 在 handled === 0 时覆盖 pageRun.fingerprint：新题被误判成「和刚答完时一模一样」，
//     以后再按也一直说「本页的题都答完了」。
test("Q14 选完自动跳题的页面：自动答题进行中暂停、马上按 ⌥Q，答的是眼前的新题；再按一次也正常，不再出现「本页的题都答完了」", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(NEXT_ANALYZE_RESULT);
    ai.setAnswers([{ ...ANSWER_PAGE_1, delayMs: 2500 }, ANSWER_PAGE_2, ANSWER_PAGE_3]);
    const { page, tabId } = await openFlow(env, "auto=1");

    // 选中就自动跳到下一题：自动答题进行中按暂停，紧接着按 ⌥Q（上一轮的答案还在路上）
    await scanThenStart(page);
    await waitFor(() => kinds(ai.requests).includes("answer"), { label: "第 1 题的答题请求已经发出" });
    const mark = await toastMark(page);
    await page.keyboard.press(TOGGLE_KEY);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "暂停后马上按 ⌥Q", mark);

    // 上一轮在途的答案答完第 1 题、页面自己跳到第 2 题；⌥Q 重新扫描后答的是眼前这道（C），页面随即跳到第 3 题
    equal(
      kinds(ai.requests),
      ["analyze", "answer", "analyze", "answer"],
      "上一轮的答案答第 1 题；⌥Q 重新扫描一次、再答第 2 题",
    );
    equal(
      await readFlow(page),
      {
        stem: "3. 2 + 2 等于几？",
        checked: [
          ["A", false],
          ["B", false],
          ["C", false],
          ["D", false],
        ],
        clicks: NOTHING_CLICKED,
      },
      "第 2 题的 C 选完后页面自动跳到第 3 题（还没答）",
    );
    equal(await readContentStatus(panel, tabId), { questionCount: 1, answeredCount: 1, isRunning: false }, "答完不在运行");
    const firstTexts = await toastTextsSince(page, mark);
    equal(firstTexts.filter((text) => text.includes("本页的题都答完了")), [], "没有说「本页的题都答完了」");

    // 再按一次：重新扫描，答第 3 题（D）。这次是最后一题，选完停在原处
    await waitNoPageToast(page);
    const secondMark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 1 题", "再按一次 ⌥Q", secondMark);
    equal(
      await readFlow(page),
      {
        stem: "3. 2 + 2 等于几？",
        checked: [
          ["A", false],
          ["B", false],
          ["C", false],
          ["D", true],
        ],
        clicks: NOTHING_CLICKED,
      },
      "第 3 题答的是 D；「下一题」「交卷」都没点",
    );
    equal(
      kinds(ai.requests),
      ["analyze", "answer", "analyze", "answer", "analyze", "answer"],
      "每按一次都是先扫描再答一道，没有空转",
    );
    equal(
      (await toastTextsSince(page, secondMark)).filter((text) => text.includes("本页的题都答完了")),
      [],
      "再按一次也没有说「本页的题都答完了」",
    );
  } finally {
    await teardown();
  }
});

// 会让它失败的生产代码改动：
//   - content.js 的 answerLoop 在「仅题库」策略下先 handled += 1 再判匹配：没匹配的题也消耗掉 maxAnswers: 1，
//     答一题永远停在第一道题库里没有的题；
//   - 一道都没匹配上、循环走完时 answerOne 分不清「题都答完了」和「剩下的题都不在题库里」，
//     或者提示里带「重试」。
test("Q15 仅题库策略下按 ⌥Q：跳过本地没匹配的题去答下一道；剩下的题都不在题库里时照实说、不提重试、不调 AI", async () => {
  const env = await setupMulti();
  const { ai, page, panel, tabId, teardown } = env;
  try {
    // 题库里只有第 2 题（多选），第 1、3、4 题都不在题库里
    await bindLocalBank(env, [
      {
        type: "multiple",
        stem: "下列哪些是编程语言？（多选）",
        options: [
          { label: "A", text: "Python" },
          { label: "B", text: "HTML" },
          { label: "C", text: "JavaScript" },
          { label: "D", text: "CSS" },
        ],
        answer: ["A", "C"],
      },
    ]);
    await panel.selectOption("#answerStrategy", "local_only");
    ai.setAnalyze(ANALYZE_RESULT);
    // 仅题库策略下不该来要答案：真来了模拟 AI 会报错
    ai.setAnswers([]);

    // 第 1 题不在题库里：跳过，答第 2 题
    let mark = await toastMark(page);
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "已答第 2 题", "仅题库：第 1 题没匹配上，答第 2 题", mark);
    equal(await readMultiState(page), multiState({ "q2-a": true, "q2-c": true }), "第 1 题没动，第 2 题按题库答案勾上 A、C");
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 1, isRunning: false }, "只答了 1 道");
    equal(kinds(ai.requests), ["analyze"], "扫描一次，没有答题请求");
    await waitPanelLog(panel, "第 1 题本地未匹配，按策略跳过", "日志里说明跳过了第 1 题");

    // 剩下的题（第 1、3、4 题）都不在题库里：照实说，不提重试，不调 AI
    await waitNoPageToast(page);
    mark = await toastMark(page);
    const before = ai.requests.length;
    await page.keyboard.press(SINGLE_KEY);
    await waitToast(page, "剩下的题都不在题库里", "剩下的题都不在题库里", mark);
    await page.waitForTimeout(1000);
    equal(ai.requests.length, before, "没有新的扫描或答题请求");
    equal(await readContentStatus(panel, tabId), { questionCount: 4, answeredCount: 1, isRunning: false }, "已答数不变，不在运行");
    equal(await readMultiState(page), multiState({ "q2-a": true, "q2-c": true }), "页面没再动");
    const item = await waitFor(() => findPanelLogItem(panel, "剩下的题都不在题库里"), {
      label: "面板日志里有「剩下的题都不在题库里」",
    });
    ok(item.level.includes("log-info"), `提示是 info 级别（实际 class：${item.level}）`);
    const texts = await toastTextsSince(page, mark);
    equal(texts, ["剩下的题都不在题库里"], "这一下只有这一条提示");
    ok(!texts.some((text) => text.includes("重试")), "提示里不提「重试」");
  } finally {
    await teardown();
  }
});
