// K6 设置里的快捷键录制界面：三行录制按钮（扫描题目、开始 / 暂停、答一题），和面板操作按钮下面那一行小字。
// 第三行「答一题」的录制、清除、三行之间的重复检查由 answer-one.spec.mjs 的 Q11 盯，这里只看它跟着默认值走。
// 会让它失败的生产代码改动：
//   - popup.html 不加那一行小字、不加「快捷键」小节，或者 popup.js 不把三行画出来（找不到元素、文字是空的）；
//   - popup.js 录到组合键后不写 chrome.storage.sync 的 hotkeys，或者界面不从存储读（按钮和那一行小字不变、重开面板不恢复）；
//   - 录制时不拦 Esc、不拦裸的 Enter / 空格 / 方向键、不拦和另一行重复的组合（存储被改掉）；
//     反过来，单个字母键（KeyJ）现在应该能录、能写进存储；
//   - modules/app-settings.js 的 eventToCombo 不按固定顺序拼修饰键（先按 Shift 再按 Ctrl 会存成 Shift+Ctrl+KeyK），
//     或者 comboToDisplay 显示得不对；
//   - 「清除」没把那一项写成空串；录制时把空格 / 回车当成录制输入（焦点在录制按钮上按空格就点不了按钮）。
// K1–K5、K7–K9：快捷键真的能触发——网页上（面板没开、开着都有）和面板页上，全部用真实按键。
import fs from "node:fs";
import path from "node:path";
import { equal, ok } from "../lib/assert.mjs";
import { test, waitFor } from "../lib/harness.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { startMockAi } from "../lib/mock-ai.mjs";
import { FIXTURES_DIR, startStaticServer } from "../lib/static-server.mjs";

// 显示跟平台有关：Mac 用符号，其它平台用 Ctrl+ 这种写法。这里写死两套字面量，不在测试里调 comboToDisplay。
const IS_MAC = process.platform === "darwin";
const DEFAULT_KEYS = IS_MAC ? { scan: "⌥S", toggle: "⌥A", single: "⌥Q" } : { scan: "Alt+S", toggle: "Alt+A", single: "Alt+Q" };
const RECORDED_KEYS = IS_MAC ? { scan: "⌥⇧K", toggle: "⌥⇧J" } : { scan: "Alt+Shift+K", toggle: "Alt+Shift+J" };
const KEY_B_LABEL = IS_MAC ? "⌥B" : "Alt+B";

// 存储里的值（手工核对的期望）。没存过时存储里没有 hotkeys 这个键，默认值是读的时候补的。
// 这一段只录前两行，「答一题」一直是默认值 Alt+KeyQ
const STORED_AFTER_SCAN = { scan: "Alt+Shift+KeyK", toggle: "Alt+KeyA", single: "Alt+KeyQ" };
const STORED_RECORDED = { scan: "Alt+Shift+KeyK", toggle: "Alt+Shift+KeyJ", single: "Alt+KeyQ" };
const STORED_AFTER_CLEAR = { scan: "", toggle: "Alt+Shift+KeyJ", single: "Alt+KeyQ" };
const STORED_AFTER_ENTER = { scan: "Alt+KeyB", toggle: "Alt+Shift+KeyJ", single: "Alt+KeyQ" };

const SCAN_RECORD = '[data-hotkey="scan"] .hotkey-record';
const SCAN_CLEAR = '[data-hotkey="scan"] .hotkey-clear';
const SCAN_HINT = '[data-hotkey="scan"] .hotkey-hint';
const TOGGLE_RECORD = '[data-hotkey="toggle"] .hotkey-record';
const TOGGLE_HINT = '[data-hotkey="toggle"] .hotkey-hint';
const SINGLE_RECORD = '[data-hotkey="single"] .hotkey-record';

const RECORDING_TEXT = "请按下组合键…";
const HINT_BARE_KEY = "这个键不能单独录：请换字母、数字、F1–F12，或加上 Ctrl / Alt / Shift / ⌘ 一起按";
const HINT_DUPLICATE = "和「扫描题目」重复了，请换一个组合键";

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

// ---- 网页 / 面板上按快捷键触发的用例（K1–K5、K7–K9）和 K6 结尾的热更新部分共用 ----

// 默认快捷键（AppSettings.DEFAULT_HOTKEYS）
const SCAN_KEY = "Alt+KeyS";
const TOGGLE_KEY = "Alt+KeyA";

const MODEL_NAME = "快捷键测试模型";
const API_KEY = "test-kzh-7q2m";
const MODEL_ID = "shortcut-model-9";

// 手写的「模型分析结果」：选项 selector 直接指向输入框的 id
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

// 手写的「模型答案」，按答题请求的先后依次返回
const ANSWERS = [
  { type: "single", answer: "B", explanation: "法国的首都是巴黎" },
  { type: "multiple", answer: ["A", "C"], explanation: "Python 和 JavaScript 是编程语言" },
  { type: "fill", answer: "巴黎", explanation: "法国的首都是巴黎" },
  { type: "fill", answer: "塞纳河", explanation: "塞纳河流经巴黎" },
];

// 页面上的真实作答状态（手工核对的期望）
const OPTION_IDS = ["q1-a", "q1-b", "q1-c", "q1-d", "q2-a", "q2-b", "q2-c", "q2-d"];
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
// 一道题都没答
const STATE_NOTHING_ANSWERED = { checked: OPTION_IDS.map((id) => [id, false]), q3: "", q4: "" };

// 扫描一次、四道题各答一次
const SCAN_THEN_ANSWER = ["analyze", "answer", "answer", "answer", "answer"];

// 扫描键（只识别，不答题）的小提示：「发现 N 道题」。
// 它和扫描收尾在内容脚本的同一个同步块里出现，看到它 = 扫描已经结束，接着按开始 / 暂停键不会被 isScanning 吞掉
const SCAN_FOUND = /^发现 \d+ 道题$/;

const kinds = (requests) => requests.map((request) => request.kind);

/** 起一套：静态服务器 + 模拟 AI + 浏览器 + 测试页 + 面板（已把当前模型指向模拟 AI） */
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

/** 扩展的 service worker：面板没开时靠它去和测试页说话 */
async function serviceWorker(ext) {
  return ext.context.serviceWorkers()[0] || ext.context.waitForEvent("serviceworker", { timeout: 45000 });
}

/** 等测试页的内容脚本就位（能应答 getStatus），返回它的标签 id */
async function waitContentScript(ext, urlPart = "/multi.html") {
  const worker = await serviceWorker(ext);
  const tabId = await waitFor(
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
    { timeout: 45000, label: "测试页的内容脚本就位" },
  );
  return tabId;
}

/** 面板没开的时候，问测试页的内容脚本现在的状态 */
async function readContentStatus(ext, tabId) {
  const worker = await serviceWorker(ext);
  return worker.evaluate((tabId) => chrome.tabs.sendMessage(tabId, { action: "getStatus" }), tabId);
}

/** 等整轮答题收尾：已答数到了，并且内容脚本不再处于答题中 */
async function waitAnsweringDone(ext, tabId, answered) {
  await waitFor(
    async () => {
      const status = await readContentStatus(ext, tabId);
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
  }));
}

/** 等面板上的数字和按钮文字变成期望的样子，到了再读一遍核对 */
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

/** 面板上把「页面标记」拨到指定状态，等存储里真的是这个值再返回 */
async function setPageMarks(panel, enabled) {
  equal(await panel.locator("#pageMarksToggle").count(), 1, "面板上有「页面标记」开关");
  if ((await panel.locator("#pageMarksToggle").isChecked()) !== enabled) {
    await panel.locator("#pageMarksToggle").click();
  }
  await panel.waitForFunction(
    (expected) => chrome.storage.sync.get("pageMarks").then((data) => data.pageMarks === expected),
    enabled,
    { timeout: 5000 },
  );
}

/** 页面小提示现在的样子 */
async function readPageToast(page) {
  return page.evaluate(() => {
    const toast = document.getElementById("ai-answer-page-toast");
    if (!toast) return { present: false };
    const style = getComputedStyle(toast);
    const rect = toast.getBoundingClientRect();
    return {
      present: true,
      text: toast.textContent,
      visible:
        style.display !== "none" && style.visibility !== "hidden" && style.opacity !== "0" && rect.width > 0 && rect.height > 0,
      position: style.position,
      pointerEvents: style.pointerEvents,
      zIndex: style.zIndex,
      distanceToBottom: Math.round(window.innerHeight - rect.bottom),
      centerOffset: Math.round(Math.abs((rect.left + rect.right) / 2 - window.innerWidth / 2)),
      attributes: toast.getAttributeNames(),
      parent: toast.parentElement.tagName,
    };
  });
}

/** 在页面里盯着小提示节点：加上、换文字、拿掉，各记一笔页面里的时间戳 */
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

/** 按扫描键之前先等：上一条页面小提示已经撤掉，免得把旧提示当成这次「扫描结束」的信号 */
async function waitNoPageToast(page) {
  await waitFor(async () => !(await readPageToast(page)).present, { timeout: 5000, label: "上一条页面小提示已经撤掉" });
}

/** 按完扫描键，等扫描真的结束：页面小提示的文字是「发现 N 道题」才返回它当时的样子。
 *  只有页面标记开着时才有这个小提示可等；标记关着时用不上（那种情况看 getStatus 的题数，而且只有第一次扫描才会变） */
function waitScanToast(page, label) {
  return waitFor(async () => {
    const toast = await readPageToast(page);
    return toast.present && SCAN_FOUND.test(toast.text) ? toast : false;
  }, { label });
}

/** 页面上扩展可能留下的痕迹 */
function readPageTraces(page) {
  return page.evaluate(() => {
    const describe = (element) => `${element.tagName}#${element.id}`;
    return {
      styled: [...document.querySelectorAll("[style]")].map(describe),
      markedClasses: [...document.querySelectorAll('[class*="ai-answer"]')].map(describe),
      dataAttributes: [...document.querySelectorAll("*")].flatMap((element) =>
        element.getAttributeNames().filter((name) => name.startsWith("data-")).map((name) => `${describe(element)} ${name}`),
      ),
      styleTags: [...document.querySelectorAll("style")].map((element) => element.id || element.textContent.slice(0, 40)),
      toastCount: document.querySelectorAll("#ai-answer-page-toast").length,
    };
  });
}

/** 整个过程里有没有节点被加进来、有没有内联样式被改过 */
function watchPageMutations(page) {
  return page.evaluate(() => {
    window.__mutationLog = { addedToast: 0, addedIds: [], styleWrites: [] };
    new MutationObserver((records) => {
      for (const record of records) {
        for (const node of record.addedNodes) {
          if (node.nodeType !== 1) continue;
          if (node.id === "ai-answer-page-toast") window.__mutationLog.addedToast += 1;
          else window.__mutationLog.addedIds.push(`${node.tagName}#${node.id}`);
        }
        if (record.type === "attributes") {
          window.__mutationLog.styleWrites.push(`${record.target.tagName}#${record.target.id}`);
        }
      }
    }).observe(document, { childList: true, subtree: true, attributes: true, attributeFilter: ["style"] });
  });
}

/** 测试页正文 + 网站自己的键盘监听脚本（在页面加载完、内容脚本就位之后再绑） */
function sitePageHtml() {
  const fixture = fs.readFileSync(path.join(FIXTURES_DIR, "multi.html"), "utf8");
  return fixture.replace(
    "</body>",
    `<script>
      // 网站自己给键盘绑的监听：window 的捕获阶段、冒泡阶段各一个；按住 Alt 按的字母键都记一笔
      window.__siteAltKeys = [];
      window.__armSiteHotkeys = function () {
        window.addEventListener("keydown", function (event) {
          if (event.altKey && event.code.startsWith("Key")) window.__siteAltKeys.push(event.code + "-capture");
        }, true);
        window.addEventListener("keydown", function (event) {
          if (event.altKey && event.code.startsWith("Key")) window.__siteAltKeys.push(event.code + "-bubble");
        });
      };
    <\/script></body>`,
  );
}

test("K6 设置里录制快捷键：录到的组合写进存储并立刻显示，重开面板能恢复；Esc 取消录制，裸的导航键不收并在行内说明，单个字母键能录；和另一行重复的组合不收；清除后显示未设置", async () => {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  try {
    const panel = await openPanel(ext.context, ext.extensionId);
    // 结尾要在一张早就打开的测试页上按快捷键：趁现在还是默认键，先把它开出来
    const page = await openFixturePage(ext.context, `${server.url}/multi.html`);

    // 面板上：操作按钮下面那一行小字
    equal(await panel.locator("#hotkeyText").count(), 1, "面板上有显示快捷键的那一行小字");
    await waitPanelLine(panel, DEFAULT_KEYS.scan, DEFAULT_KEYS.toggle);
    equal(await panel.locator("#hotkeyNote").textContent(), "在设置里修改", "那一行后面跟的提示");
    equal(await panel.locator("#openSettingsBtn").getAttribute("title"), "设置", "齿轮按钮的 title");

    // 设置弹窗：初始三行显示默认键
    await panel.click("#openSettingsBtn");
    equal(await panel.locator("#settingsModal h3").textContent(), "设置", "设置弹窗的标题");
    await waitText(panel, SCAN_RECORD, DEFAULT_KEYS.scan);
    equal(await panel.locator(TOGGLE_RECORD).textContent(), DEFAULT_KEYS.toggle, "「开始 / 暂停」那一行初始显示默认键");
    equal(await panel.locator(SINGLE_RECORD).textContent(), DEFAULT_KEYS.single, "「答一题」那一行初始显示默认键");

    // 录「扫描题目」：故意先按 Shift 再按 Alt，存进去的修饰键顺序应该是固定的 Alt、Shift
    await panel.click(SCAN_RECORD);
    await waitText(panel, SCAN_RECORD, RECORDING_TEXT);
    await panel.keyboard.press("Shift+Alt+KeyK");
    await waitStoredHotkeys(panel, STORED_AFTER_SCAN, "录到的组合写进了 chrome.storage.sync 的 hotkeys（另一行还是默认值）");
    await waitText(panel, SCAN_RECORD, RECORDED_KEYS.scan);
    await waitPanelLine(panel, RECORDED_KEYS.scan, DEFAULT_KEYS.toggle);

    // 录「开始 / 暂停」：Option+Shift+J 在 Mac 上 event.key 是特殊字符，存的是 event.code
    await panel.click(TOGGLE_RECORD);
    await panel.keyboard.press("Shift+Alt+KeyJ");
    await waitStoredHotkeys(panel, STORED_RECORDED, "第二行录到的组合写进了存储");
    await waitText(panel, TOGGLE_RECORD, RECORDED_KEYS.toggle);
    await waitPanelLine(panel, RECORDED_KEYS.scan, RECORDED_KEYS.toggle);

    // 重开面板：那一行小字和设置里的三行都从存储恢复
    await panel.close();
    const reopened = await openPanel(ext.context, ext.extensionId);
    await waitPanelLine(reopened, RECORDED_KEYS.scan, RECORDED_KEYS.toggle);
    await reopened.click("#openSettingsBtn");
    await waitText(reopened, SCAN_RECORD, RECORDED_KEYS.scan);
    equal(await reopened.locator(TOGGLE_RECORD).textContent(), RECORDED_KEYS.toggle, "重开面板后「开始 / 暂停」那一行显示存储里的键");
    equal(await reopened.locator(SINGLE_RECORD).textContent(), DEFAULT_KEYS.single, "重开面板后「答一题」那一行显示存储里的键（还是默认值）");

    // Esc 取消录制：什么都不改
    await reopened.click(SCAN_RECORD);
    await waitText(reopened, SCAN_RECORD, RECORDING_TEXT);
    await reopened.keyboard.press("Escape");
    await waitText(reopened, SCAN_RECORD, RECORDED_KEYS.scan);
    equal(await readStoredHotkeys(reopened), STORED_RECORDED, "按 Esc 取消录制：存储不变");

    // 裸的导航键（Enter / 空格 / 方向键）不收：停在录制状态，行内说明。
    // 先把焦点从录制按钮上移开，否则空格 / 回车会被 isButtonActivation 当成点击
    await reopened.click(SCAN_RECORD);
    await waitText(reopened, SCAN_RECORD, RECORDING_TEXT);
    await reopened.evaluate(() => document.activeElement?.blur());
    for (const key of ["Enter", "Space", "ArrowLeft"]) {
      await reopened.keyboard.press(key);
      await waitText(reopened, SCAN_HINT, HINT_BARE_KEY);
      equal(await reopened.locator(SCAN_RECORD).textContent(), RECORDING_TEXT, `裸的 ${key}：还停在录制状态`);
      equal(await readStoredHotkeys(reopened), STORED_RECORDED, `裸的 ${key}：存储不变`);
    }

    // 单个字母键现在能录：写进存储、立刻显示成 J
    await reopened.keyboard.press("KeyJ");
    await waitStoredHotkeys(reopened, { scan: "KeyJ", toggle: "Alt+Shift+KeyJ", single: "Alt+KeyQ" }, "单个字母键 KeyJ 写进了存储");
    await waitText(reopened, SCAN_RECORD, "J");
    equal(await reopened.locator(SCAN_HINT).textContent(), "", "录下单个字母键以后行内的提示清掉了");

    // 录回原来的组合，后面的查重 / 清除沿用原来的存储
    await reopened.click(SCAN_RECORD);
    await waitText(reopened, SCAN_RECORD, RECORDING_TEXT);
    await reopened.keyboard.press("Shift+Alt+KeyK");
    await waitStoredHotkeys(reopened, STORED_RECORDED, "录回 Alt+Shift+KeyK");
    await waitText(reopened, SCAN_RECORD, RECORDED_KEYS.scan);

    // 和另一行相同的组合不收
    await reopened.click(TOGGLE_RECORD);
    await waitText(reopened, TOGGLE_RECORD, RECORDING_TEXT);
    await reopened.keyboard.press("Alt+Shift+KeyK");
    await waitText(reopened, TOGGLE_HINT, HINT_DUPLICATE);
    equal(await reopened.locator(TOGGLE_RECORD).textContent(), RECORDING_TEXT, "和另一行重复：还停在录制状态");
    equal(await readStoredHotkeys(reopened), STORED_RECORDED, "和另一行重复：存储不变");
    await reopened.keyboard.press("Escape");
    await waitText(reopened, TOGGLE_RECORD, RECORDED_KEYS.toggle);

    // 清除：那一项写成空串，按钮显示「未设置」，面板上那一行小字跟着变
    await reopened.click(SCAN_CLEAR);
    await waitStoredHotkeys(reopened, STORED_AFTER_CLEAR, "点「清除」后那一项写成空串（另一项不动）");
    await waitText(reopened, SCAN_RECORD, "未设置");
    await waitPanelLine(reopened, "未设置", RECORDED_KEYS.toggle);

    // 焦点在录制按钮上时按回车：就是点它一下（开始录制），回车自己不会被当成录制输入
    await reopened.focus(SCAN_RECORD);
    await reopened.keyboard.press("Enter");
    await waitText(reopened, SCAN_RECORD, RECORDING_TEXT);
    equal(await reopened.locator(SCAN_HINT).textContent(), "", "回车没有被当成一次录制（没有出提示）");
    await reopened.keyboard.press("Alt+KeyB");
    await waitStoredHotkeys(reopened, STORED_AFTER_ENTER, "回车开始录制后按的组合写进了存储");
    await waitText(reopened, SCAN_RECORD, KEY_B_LABEL);

    // 焦点在录制按钮上时按空格：同样是普通点击——按一下开始录制，再按一下把它关掉，存储不变
    await reopened.focus(TOGGLE_RECORD);
    await reopened.keyboard.press("Space");
    await waitText(reopened, TOGGLE_RECORD, RECORDING_TEXT);
    equal(await reopened.locator(TOGGLE_HINT).textContent(), "", "空格没有被当成一次录制（没有出提示）");
    await reopened.keyboard.press("Space");
    await waitText(reopened, TOGGLE_RECORD, RECORDED_KEYS.toggle);
    equal(await readStoredHotkeys(reopened), STORED_AFTER_ENTER, "按两次空格：存储不变");

    // 改完快捷键，已经打开的页面不用刷新就跟着变。会让它失败的生产代码改动：
    //   - content.js 只在启动时读一次快捷键（存储变了不跟着改：新键不触发）；
    //   - 快捷键触发扫描时不读当前模型配置（分析请求发往内置的默认地址，外网）；
    //   - 清除后把空串当成一个能匹配的组合。
    // 先配好模型（指向模拟 AI），请求不会出外网。设置浮层此刻是开着的，先关掉（添加模型的流程自己会打开它）
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    if (await reopened.locator("#settingsModal").evaluate((modal) => modal.classList.contains("open"))) {
      await reopened.click("#closeSettingsBtn");
    }
    await addCustomModel(reopened, { name: MODEL_NAME, baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
    const tabId = await waitContentScript(ext);

    // 旧的默认键 Alt+KeyS 早就不是扫描键了：不触发
    await page.keyboard.press("Alt+KeyS");
    await page.waitForTimeout(1500);
    equal(ai.requests.length, 0, "按旧的默认扫描键 Alt+KeyS：不触发");
    equal(await page.locator("#ai-answer-page-toast").count(), 0, "没有出现小提示");

    // 现在存着的扫描键（Alt+KeyB）在页面上立刻能用：只识别，再按开始 / 暂停键（这里录的是 Alt+Shift+KeyJ）接着答完
    await waitNoPageToast(page);
    await page.keyboard.press("Alt+KeyB");
    await waitScanToast(page, "按现在存的扫描键：出现「发现 N 道题」的小提示（扫描结束）");
    equal(kinds(ai.requests), ["analyze"], "按现在存的扫描键：只识别，只多了一次分析");
    await page.keyboard.press("Alt+Shift+KeyJ");
    await waitAnsweringDone(ext, tabId, 4);
    equal(await readPageState(page), STATE_ALL_ANSWERED, "按现在存的扫描键识别出题目、再按开始 / 暂停键：4 道题答完");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "扫描一次、答四道题");

    // 设置里再录一个新键：页面不刷新，旧键马上失效、新键马上生效
    await reopened.click("#openSettingsBtn");
    await reopened.click(SCAN_RECORD);
    await waitText(reopened, SCAN_RECORD, RECORDING_TEXT);
    await reopened.keyboard.press("Alt+KeyJ");
    await waitStoredHotkeys(reopened, { scan: "Alt+KeyJ", toggle: "Alt+Shift+KeyJ", single: "Alt+KeyQ" }, "录了新键（另外两行不动）");
    await waitText(reopened, SCAN_RECORD, IS_MAC ? "⌥J" : "Alt+J");

    await page.keyboard.press("Alt+KeyB");
    await page.waitForTimeout(1500);
    equal(ai.requests.length, SCAN_THEN_ANSWER.length, "录了新键之后，刚才那个键不再触发");

    await waitNoPageToast(page);
    await page.keyboard.press("Alt+KeyJ");
    await waitScanToast(page, "按新键：出现「发现 N 道题」的小提示（扫描结束）");
    equal(kinds(ai.requests), [...SCAN_THEN_ANSWER, "analyze"], "按新键：只识别，多了一次分析、没有答题");
    await page.keyboard.press("Alt+Shift+KeyJ");
    await waitFor(() => ai.requests.length === 10, { label: "按新键识别出题目后按开始 / 暂停键：又答四道题" });
    await waitFor(async () => (await readContentStatus(ext, tabId)).isRunning === false, { label: "第二遍答完" });
    equal(kinds(ai.requests), [...SCAN_THEN_ANSWER, ...SCAN_THEN_ANSWER], "新键立刻生效：又扫描一次、答四道题");

    // 清除：新旧键都不触发
    await reopened.click(SCAN_CLEAR);
    await waitStoredHotkeys(reopened, { scan: "", toggle: "Alt+Shift+KeyJ", single: "Alt+KeyQ" }, "清除后那一项写成空串（另外两行不动）");
    for (const key of ["Alt+KeyS", "Alt+KeyJ", "Alt+KeyB"]) {
      await page.keyboard.press(key);
    }
    await page.waitForTimeout(1500);
    equal(ai.requests.length, 10, "清除之后，新旧键都不触发");
  } finally {
    await ext.close();
    await ai.close();
    await server.close();
  }
});

// K1 面板没开，在网页里按默认扫描键：只识别不答题。页面底部出现 2 秒小提示「发现 4 道题」，一道题都不动；
//    再按开始 / 暂停键才答完。内容脚本被重复注入（面板会按文件补注入）也不会扫两遍、答两遍。
// 会让它失败的生产代码改动：
//   - content.js 不在 window 上挂捕获阶段的 keydown 监听，或者扫描键不去调 scanOnly；
//   - scanOnly() 扫到题又去调 startAnswering（按扫描键就自动开答：小提示撤掉以后就不该还有答题请求、页面也不该被动过）；
//   - 快捷键触发扫描时不读当前模型配置（config 还是空的，runScan 直接回「请先配置API」，不出「发现 4 道题」）；
//   - scanOnly 收尾不把 isScanning 复位（扫完以后开始 / 暂停键一直被当成「正在扫描」吞掉，答不了题）；
//   - 扫过之后按开始 / 暂停键不直接开答、又去扫一遍（分析请求多出一次）；
//   - showPageToast 不建节点、文字不对、没固定在页面底部居中、不挡鼠标、不自动消失；
//   - 去掉 R10 一次性加载守卫：重复注入后内容脚本有两份，面板那条「扫描」消息被处理两次，分析请求翻倍
//     （快捷键这条路因为有 stopImmediatePropagation 本来就不会翻倍，所以守卫用消息这条路来验）。
// 踩不到的：扫描进行中按开始 / 暂停键被 isScanning 挡掉。本地扫描几十毫秒就完，按键赶不到扫描结束之前；
// 这里是等「发现 4 道题」出现（它和扫描收尾在同一个同步块里）才按开始 / 暂停键的。
test("K1 面板没开，在网页里按默认扫描键：只识别不答题，页面出现 2 秒小提示「发现 4 道题」后自动消失、一道题都没动；再按开始 / 暂停键才答完 4 题；内容脚本被重复注入也不会扫两遍、答两遍", async () => {
  const { ai, ext, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    const tabId = await waitContentScript(ext);
    await panel.close();

    watchPageToast(page);
    await waitNoPageToast(page);
    await page.keyboard.press(SCAN_KEY);
    const toast = await waitScanToast(page, "按扫描键：出现「发现 N 道题」的小提示");
    equal(toast.text, "发现 4 道题", "按扫描键的小提示文字（只识别，不答题）");
    ok(toast.visible, "小提示看得见");
    equal(toast.position, "fixed", "小提示固定在视口上（不跟着页面滚动）");
    equal(toast.pointerEvents, "none", "小提示不挡鼠标");
    equal(toast.zIndex, "2147483647", "小提示盖在页面最上层");
    equal(toast.distanceToBottom, 24, "小提示离页面底边 24px");
    ok(toast.centerOffset <= 1, `小提示在页面水平居中（偏了 ${toast.centerOffset}px）`);
    equal([...toast.attributes].sort(), ["id", "style"], "小提示只有 id 和内联样式，没有 class、没有 data-*");
    equal(toast.parent, "BODY", "小提示挂在 body 上");

    // 2 秒后自动消失
    const log = await waitFor(async () => {
      const entries = await readToastLog(page);
      return entries.some((entry) => entry.type === "removed") ? entries : false;
    }, { label: "小提示自动消失" });
    equal(log.map((entry) => entry.type), ["added", "removed"], "小提示加上一次、拿掉一次");
    const shownFor = log[1].at - log[0].at;
    ok(shownFor >= 1900 && shownFor <= 2600, `小提示停留了 ${shownFor} 毫秒（应该在 2000 左右）`);
    equal(await readPageToast(page), { present: false }, "拿掉以后页面上没有这个节点了");

    // 只识别、没开答：小提示撤掉时离扫描结束已经 2 秒，真开答的话第 1 题早就发出请求、填上答案了
    equal(kinds(ai.requests), ["analyze"], "按扫描键：只分析一次，没有答题请求");
    equal(await readContentStatus(ext, tabId), { questionCount: 4, answeredCount: 0, isRunning: false }, "按扫描键：识别到 4 道题，一道没答、不在答题中");
    equal(await readPageState(page), STATE_NOTHING_ANSWERED, "按扫描键：页面上的题目一道都没动");

    // 再按开始 / 暂停键：手上有刚识别的题目，直接开答，4 道题全部答完
    await page.keyboard.press(TOGGLE_KEY);
    await waitAnsweringDone(ext, tabId, 4);
    equal(await readPageState(page), STATE_ALL_ANSWERED, "按开始 / 暂停键：4 道题全部答对");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "分析一次、答四道题");

    // 面板会按文件补注入内容脚本：再来一份 content.js，一轮「扫描键 + 开始 / 暂停键」也不会扫两遍、答两遍
    const worker = await serviceWorker(ext);
    await worker.evaluate(async (tabId) => {
      await chrome.scripting.executeScript({ target: { tabId }, files: ["content.js"] });
    }, tabId);
    await waitNoPageToast(page);
    await page.keyboard.press(SCAN_KEY);
    await waitScanToast(page, "重复注入后按扫描键：出现「发现 N 道题」的小提示");
    equal(kinds(ai.requests), [...SCAN_THEN_ANSWER, "analyze"], "重复注入后按扫描键：只多一次分析，没有答题");
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(() => ai.requests.length === 10, { label: "重复注入后再按开始 / 暂停键：还是答四道题" });
    await waitFor(async () => (await readContentStatus(ext, tabId)).isRunning === false, { label: "第二遍答完" });
    equal(kinds(ai.requests), [...SCAN_THEN_ANSWER, ...SCAN_THEN_ANSWER], "重复注入后按快捷键：请求没有翻倍");

    // 守卫真正管住的是消息这条路：没有守卫时两份内容脚本都会处理「扫描」消息，分析请求就翻倍
    await worker.evaluate(
      ({ tabId, config }) => chrome.tabs.sendMessage(tabId, { action: "scan", config }),
      { tabId, config: { baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID } },
    );
    equal(ai.requests.filter((request) => request.kind === "analyze").length, 3, "重复注入后再发「扫描」消息：只分析一次（加载守卫生效）");
  } finally {
    await teardown();
  }
});

// K2 答题中在网页按开始 / 暂停键：出现「已暂停」，在途那题做完就不再发请求，面板跟着同步；
//    再按一次出现「开始答题」，把剩下的题全部答完。
// 会让它失败的生产代码改动：
//   - content.js 的开始 / 暂停键不调 stopAnswering / startAnswering，或者暂停时不发 stateChange（面板的按钮不变）；
//   - 扫过之后按开始 / 暂停键不直接开答（下面开答那一下是紧跟在扫描键后面的）；
//   - runAutoAnswering 开头不把 isRunning 置回 true（循环第 1 题就停，第 2 题的答题请求都发不出去）；
//   - 循环里不检查 isRunning（暂停后继续把题答完）；
//   - 小提示的文字不对；2 秒内再次出现时没有原地换文字 / 没有重新计时。
// 流程：扫描键只识别（小提示「发现 4 道题」）→ 开始 / 暂停键开答（原地换成「开始答题」）→ 答题途中按一下暂停
//      （原地换成「已暂停」）→ 再按一下继续。特意不让它一步到位，为的是同一条小提示上连着换几次文字。
// 这里让第 2 题答得慢（2500ms）：按暂停时它正在路上，后面两道题还没开始。
// 踩不到的：运行代际号（content.js 里 4 处 runId !== currentRunId）。这里是等在途的第 2 题做完、再等 2 秒
// 才按「继续」，旧一轮早已完全停了——那 4 处全删，K2 照样通过。「暂停后马上再开始」的竞态由 K10 盯。
test("K2 答题中在网页按开始 / 暂停键：出现「已暂停」、在途那题做完后不再发请求、面板同步；再按一次出现「开始答题」并把剩下的题答完", async () => {
  const { ai, ext, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWERS[0], { ...ANSWERS[1], delayMs: 2500 }, ...ANSWERS.slice(2)]);
    const tabId = await waitContentScript(ext);
    watchPageToast(page);

    // 扫描键只识别：等「发现 4 道题」出现（= 扫描结束），再按开始 / 暂停键开答
    await waitNoPageToast(page);
    await page.keyboard.press(SCAN_KEY);
    await waitScanToast(page, "扫描结束：出现「发现 N 道题」的小提示");
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(() => kinds(ai.requests).filter((kind) => kind === "answer").length === 2, { label: "第 2 题的答题请求已经发出" });

    // 暂停
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(
      async () => {
        const toast = await readPageToast(page);
        return toast.present && toast.text === "已暂停" ? toast : false;
      },
      { label: "出现「已暂停」小提示" },
    );
    await waitFor(async () => (await readContentStatus(ext, tabId)).answeredCount === 2, { label: "在途的第 2 题做完" });
    // 再等一个正常答题间隔以上：后面两道题一道都不该发请求
    await page.waitForTimeout(2000);
    equal(kinds(ai.requests).filter((kind) => kind === "answer").length, 2, "暂停后没有再发新的答题请求");
    equal((await readContentStatus(ext, tabId)).isRunning, false, "内容脚本不在答题中");
    await waitPanel(panel, { questionCount: "4", answeredCount: "2", startButtonText: "开始自动答题" }, "面板同步成暂停：按钮变回「开始自动答题」");

    // 继续
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(
      async () => {
        const toast = await readPageToast(page);
        return toast.present && toast.text === "开始答题" ? toast : false;
      },
      { label: "出现「开始答题」小提示" },
    );
    await waitAnsweringDone(ext, tabId, 4);
    equal(await readPageState(page), STATE_ALL_ANSWERED, "继续以后剩下的题全部答完");
    await waitPanel(panel, { questionCount: "4", answeredCount: "4", startButtonText: "开始自动答题" }, "面板同步成答完");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "扫描一次、每道题只答一次");

    // 小提示的来龙去脉：扫描那句被「开始答题」原地替换，再被「已暂停」原地替换并重新计时；继续的「开始答题」是新的一次
    // （按暂停时开算才 1 秒多，「开始答题」那条还在，所以「已暂停」是原地换上去的）
    const log = await waitFor(async () => {
      const entries = await readToastLog(page);
      return entries.filter((entry) => entry.type === "removed").length === 2 ? entries : false;
    }, { label: "小提示都撤掉了" });
    equal(
      log.map((entry) => [entry.type, entry.text]),
      [
        ["added", "发现 4 道题"],
        ["text", "开始答题"],
        ["text", "已暂停"],
        ["removed", "已暂停"],
        ["added", "开始答题"],
        ["removed", "开始答题"],
      ],
      "小提示：扫描那句被「开始答题」原地替换、再被「已暂停」原地替换，之后新出现「开始答题」，都是 2 秒后撤掉",
    );
    const pausedShownFor = log[3].at - log[2].at;
    ok(pausedShownFor >= 1900 && pausedShownFor <= 2600, `换成「已暂停」之后重新计时（停留了 ${pausedShownFor} 毫秒）`);
  } finally {
    await teardown();
  }
});

// K3 还没扫描过时在网页按开始 / 暂停键：先扫描，再自动答完。
// 会让它失败的生产代码改动：
//   - content.js 的开始 / 暂停键在没题的时候直接 return（不扫描）；
//   - 先扫描再开答的流程里扫完不调用 startAnswering，或者没有把 config 换成当前模型。
test("K3 还没扫描过时在网页按开始 / 暂停键：先扫描再自动答完 4 题", async () => {
  const { ai, ext, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    const tabId = await waitContentScript(ext);
    await panel.close();
    equal(await readContentStatus(ext, tabId), { questionCount: 0, answeredCount: 0, isRunning: false }, "还没扫描过");

    await page.keyboard.press(TOGGLE_KEY);
    await waitAnsweringDone(ext, tabId, 4);
    equal(await readPageState(page), STATE_ALL_ANSWERED, "先扫描再答题：4 道题全部答对");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "先分析一次，再答四道题");
  } finally {
    await teardown();
  }
});

// K4 焦点在网页的单行输入框、多行输入框、可编辑区域里：扫描键和开始 / 暂停键都不触发，按键也不被吞掉。
// 会让它失败的生产代码改动：
//   - content.js 的 onHotkey 去掉 isIgnoredTarget 判断（焦点在输入框里也会触发，而且事件被拦下）；
//   - 还没确认命中就 preventDefault / stopPropagation。
// 长按重复（event.repeat）Playwright 的无头环境按不出来：按住 1.5 秒只收到一次 keydown、repeat 是 false，
// 所以这一条由 S2 覆盖 AppSettings.isIgnoredEvent({ repeat: true })，这里只实测输入框 / textarea / contenteditable。
test("K4 焦点在网页的单行输入框、多行输入框、可编辑区域里时，扫描键和开始 / 暂停键都不触发，按键也不被吞掉", async () => {
  const { ai, ext, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    const tabId = await waitContentScript(ext);
    await page.evaluate(() => {
      const editable = document.createElement("div");
      editable.id = "k4-editable";
      editable.contentEditable = "true";
      document.body.appendChild(editable);

      // 页面自己的记录器（比扩展的监听晚绑）：window 的捕获阶段、冒泡阶段各记一笔，看按键有没有被扩展拦下
      window.__k4Keys = { capture: [], bubble: [] };
      const shape = (event) => event.code + (event.altKey ? "+Alt" : "");
      window.addEventListener(
        "keydown",
        (event) => {
          window.__k4Keys.capture.push(shape(event) + (event.defaultPrevented ? "（被拦下）" : ""));
        },
        true,
      );
      window.addEventListener("keydown", (event) => window.__k4Keys.bubble.push(shape(event)));
    });

    for (const [selector, label] of [["#q3", "单行输入框"], ["#q4", "多行输入框"], ["#k4-editable", "可编辑区域"]]) {
      await page.focus(selector);
      equal(await page.evaluate(() => document.activeElement.id), selector.slice(1), `焦点落在${label}里`);
      await page.keyboard.press(SCAN_KEY);
      await page.keyboard.press(TOGGLE_KEY);
    }
    // 快捷键要是触发了，这时候分析请求早就到了
    await page.waitForTimeout(1000);
    equal(ai.requests.length, 0, "焦点在输入框里按扫描键、开始 / 暂停键：没有发出任何 AI 请求");
    equal(await page.locator("#ai-answer-page-toast").count(), 0, "没有出现小提示");
    equal(await readPageState(page), STATE_NOTHING_ANSWERED, "页面上的题目一道都没动");
    // 每次按键：先是 Alt 自己的 keydown（它带的 altKey 也是 true），再是主键；三处输入位置 × 两个键 = 12 个事件
    const KEYS_SEEN = [
      "AltLeft+Alt", "KeyS+Alt", "AltLeft+Alt", "KeyA+Alt",
      "AltLeft+Alt", "KeyS+Alt", "AltLeft+Alt", "KeyA+Alt",
      "AltLeft+Alt", "KeyS+Alt", "AltLeft+Alt", "KeyA+Alt",
    ];
    const keys = await page.evaluate(() => window.__k4Keys);
    equal(keys.capture, KEYS_SEEN, "按键原样到了页面在捕获阶段的监听器：没有被 preventDefault，也没有被 stopImmediatePropagation");
    equal(keys.bubble, KEYS_SEEN, "按键原样冒泡到了页面在冒泡阶段的监听器：没有被 stopPropagation");

    // 对照：焦点离开输入框，两个键都照常触发——扫描键只识别（等「发现 N 道题」= 扫描结束），开始 / 暂停键答完
    await page.evaluate(() => document.activeElement.blur());
    await page.keyboard.press(SCAN_KEY);
    await waitScanToast(page, "焦点不在输入框里：按扫描键出现「发现 N 道题」的小提示");
    await page.keyboard.press(TOGGLE_KEY);
    await waitAnsweringDone(ext, tabId, 4);
    equal(await readPageState(page), STATE_ALL_ANSWERED, "焦点不在输入框里：扫描键照常识别，开始 / 暂停键答完 4 题");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "对照这一下：分析一次、答四道题");
  } finally {
    await teardown();
  }
});

// K5 网站自己给扫描键绑了监听（window 的捕获阶段、冒泡阶段各一个）：扩展照常扫描答题，网站的监听一次都没被调用。
// 会让它失败的生产代码改动：
//   - content.js 的 onHotkey 不调 stopImmediatePropagation（网站后注册的 window 捕获监听照样被调用）；
//   - 不调 stopPropagation（网站的冒泡监听照样被调用）；
//   - 监听不挂在 window 的捕获阶段（挂在 document 或冒泡阶段：网站的 window 捕获监听先拿到事件）。
// 说明：内容脚本要到 document_idle 才注入。网站在那之前（比如内联脚本里）就绑好的 window 捕获监听排在扩展前面，
//       扩展拦不住——这是浏览器的事件派发顺序。所以这里是在内容脚本就位之后，才让网站去绑。
test("K5 网站自己给扫描键绑了 window 捕获和冒泡监听：扩展照常扫描答题，网站的监听一次都没被调用", async () => {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  const url = `${server.url}/site-hotkeys.html`;
  await ext.context.route(url, (route) =>
    route.fulfill({ status: 200, contentType: "text/html; charset=utf-8", body: sitePageHtml() }),
  );
  try {
    const page = await openFixturePage(ext.context, url);
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, { name: MODEL_NAME, baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    const tabId = await waitContentScript(ext, "/site-hotkeys.html");
    await page.evaluate(() => window.__armSiteHotkeys());
    await panel.close();

    // 对照：网站的两个监听是活的——按一个扩展没绑定的 Alt 组合（⌥Z），它们都能收到。
    // （⌥Q 是「答一题」的默认键，会被扩展拦下，不能拿来当对照）
    await page.keyboard.press("Alt+KeyZ");
    equal(await page.evaluate(() => window.__siteAltKeys), ["KeyZ-capture", "KeyZ-bubble"], "对照：别的 Alt 组合键，网站的捕获和冒泡监听都收到了");

    // 扫描键只识别：等「发现 4 道题」出现（= 扫描结束），再按开始 / 暂停键开答。两个键都不许漏给网站的监听
    await waitNoPageToast(page);
    await page.keyboard.press(SCAN_KEY);
    await waitScanToast(page, "按扫描键：出现「发现 N 道题」的小提示（扫描结束）");
    await page.keyboard.press(TOGGLE_KEY);
    await waitAnsweringDone(ext, tabId, 4);
    equal(await page.evaluate(() => window.__siteAltKeys), ["KeyZ-capture", "KeyZ-bubble"], "按扫描键和开始 / 暂停键：网站的捕获监听和冒泡监听都没被调用");
    equal(await readPageState(page), STATE_ALL_ANSWERED, "扩展照常扫描答题，4 道题全部答对");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "分析一次、答四道题");
  } finally {
    await ext.close();
    await ai.close();
    await server.close();
  }
});

// K7 焦点在面板页上按开始 / 暂停键：没扫过时先扫再开始答题；答题中按一下暂停，再按一下继续答完；
//    设置弹窗正在录制时，按另一行已经绑定的键不会误触发扫描 / 答题。
// 会让它失败的生产代码改动：
//   - popup.js 不在 document 上监听 keydown，或者开始 / 暂停键在「没扫过」（startBtn.disabled）时没有改点扫描；
//   - 面板没处理 stateChange（暂停以后按钮还停在「暂停答题」，再按一下就成了暂停而不是继续）；
//   - 录制监听把 recordingAction 清掉以后，同一次按键又漏给了快捷键监听（录完当场触发扫描）；
//   - 录制中不拦着快捷键监听（按另一行已绑定的键会误触发）。
test("K7 焦点在面板页上按开始 / 暂停键：没扫过时先扫再开始，答题中按一下暂停、再按一下继续答完；录制时按另一行已绑定的键不会误触发", async () => {
  const { ai, ext, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([{ ...ANSWERS[0], delayMs: 2500 }, ...ANSWERS.slice(1)]);
    const tabId = await waitContentScript(ext);
    await waitPanel(panel, { questionCount: "0", answeredCount: "0", startButtonText: "开始自动答题" }, "面板初始：还没扫描");

    // 没扫过：按开始 / 暂停键 = 面板先扫描，扫到题自动开始答题
    await panel.bringToFront();
    await panel.keyboard.press(TOGGLE_KEY);
    await waitFor(() => kinds(ai.requests).filter((kind) => kind === "answer").length === 1, { label: "面板扫完开始答题，第 1 题的答题请求已经发出" });
    await waitPanel(panel, { questionCount: "4", answeredCount: "0", startButtonText: "暂停答题" }, "面板：扫描到 4 题，正在答题");

    // 答题中按一下：暂停
    await panel.keyboard.press(TOGGLE_KEY);
    await waitFor(async () => (await readContentStatus(ext, tabId)).answeredCount === 1, { label: "暂停后在途的第 1 题做完" });
    await page.waitForTimeout(2000);
    equal(kinds(ai.requests).filter((kind) => kind === "answer").length, 1, "暂停后没有再发新的答题请求");
    await waitPanel(panel, { questionCount: "4", answeredCount: "1", startButtonText: "开始自动答题" }, "面板同步成暂停");

    // 再按一下：继续
    await panel.keyboard.press(TOGGLE_KEY);
    await waitAnsweringDone(ext, tabId, 4);
    equal(await readPageState(page), STATE_ALL_ANSWERED, "面板上按快捷键：4 道题全部答对");
    await waitPanel(panel, { questionCount: "4", answeredCount: "4", startButtonText: "开始自动答题" }, "面板同步成答完");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "扫描一次、每道题只答一次");

    // 设置弹窗正在录制：按另一行已经绑定的键（开始 / 暂停 = Alt+KeyA），只提示「重复了」，不触发扫描 / 答题
    await panel.click("#openSettingsBtn");
    await panel.click(SCAN_RECORD);
    await waitText(panel, SCAN_RECORD, RECORDING_TEXT);
    const before = ai.requests.length;
    await panel.keyboard.press(TOGGLE_KEY);
    await panel.waitForTimeout(800);
    equal(ai.requests.length, before, "录制中按另一行已绑定的键：没有触发扫描 / 答题");
    equal(await panel.locator(SCAN_RECORD).textContent(), RECORDING_TEXT, "还停在录制状态");

    // 录的就是扫描键自己现在的键：写回存储后录制已经结束，同一次按键也不能顺手触发扫描
    await panel.keyboard.press(SCAN_KEY);
    await waitStoredHotkeys(panel, { scan: SCAN_KEY, toggle: TOGGLE_KEY, single: "Alt+KeyQ" }, "录回原来的扫描键（另外两行不动）");
    await panel.waitForTimeout(800);
    equal(ai.requests.length, before, "录制时按下扫描键自己：也没有触发扫描 / 答题");
  } finally {
    await teardown();
  }
});

// K8 页面标记关着时在网页按快捷键（扫描键只识别，开始 / 暂停键答题）：题照常答对，全程不出现小提示，页面不留任何痕迹。
// 会让它失败的生产代码改动：
//   - showPageToast 不先看 pageMarksEnabled 就建节点；
//   - clearPageMarks 没把小提示一起清掉（关开关的时候它还留在页面上）。
// 标记关着没有小提示可等，「扫描结束」只能看 getStatus：这是第一次扫描，questionCount 从 0 变成题数就是扫描结束
// （题目列表填好到 scanOnly 收尾之间没有异步空档）。扫过的页面上旧列表还在、题数不会变，那个信号就不成立了。
test("K8 页面标记关着时在网页按快捷键：扫描、答题全程没有小提示、不留任何痕迹，4 题照常答对；关开关的那一刻小提示立刻消失", async () => {
  const { ai, ext, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    const tabId = await waitContentScript(ext);
    const pristine = await readPageTraces(page);
    await setPageMarks(panel, false);

    // 标记关着：扫描键只识别、开始 / 暂停键答题。全程没有节点被加进来（包括小提示）、没有内联样式被改过
    watchPageMutations(page);
    equal(await readContentStatus(ext, tabId), { questionCount: 0, answeredCount: 0, isRunning: false }, "还没扫描过（下面拿「题数变了」当扫描结束，只有第一次扫描才成立）");
    await page.keyboard.press(SCAN_KEY);
    await waitFor(async () => (await readContentStatus(ext, tabId)).questionCount === 4, { label: "按扫描键：识别到 4 道题（标记关着没有小提示，题数从 0 变成 4 就是扫描结束）" });
    await page.keyboard.press(TOGGLE_KEY);
    await waitAnsweringDone(ext, tabId, 4);
    equal(await readPageState(page), STATE_ALL_ANSWERED, "页面标记关着，4 道题照样全部答对");
    equal(
      await page.evaluate(() => window.__mutationLog),
      { addedToast: 0, addedIds: [], styleWrites: [] },
      "全程没有加过任何节点（包括小提示）、没有改过任何内联样式",
    );
    const after = await readPageTraces(page);
    equal(after, pristine, "答完以后页面上没有留下内联样式 / class / data-* / 注入的 style");
    equal(after.toastCount, 0, "全程和结束都没有 #ai-answer-page-toast");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "扫描一次、答四道题");

    // 对照：标记开着时同一个小提示会出现；这时关掉开关，它立刻消失
    await setPageMarks(panel, true);
    watchPageToast(page);
    await page.keyboard.press(SCAN_KEY);
    const addedAt = await waitFor(async () => (await readToastLog(page))[0]?.at, { label: "标记开着时出现小提示" });
    equal(await readPageToast(page).then((toast) => toast.present), true, "标记开着：小提示出现了");
    await setPageMarks(panel, false);
    const log = await waitFor(async () => {
      const entries = await readToastLog(page);
      return entries.some((entry) => entry.type === "removed") ? entries : false;
    }, { label: "关掉页面标记后小提示消失" });
    equal(log.map((entry) => entry.type), ["added", "removed"], "小提示加上一次、拿掉一次");
    const goneAfter = log[1].at - addedAt;
    ok(goneAfter < 1900, `关掉开关的那一刻小提示就撤掉了（只停留了 ${goneAfter} 毫秒，没等到 2 秒）`);
    equal(await readPageToast(page), { present: false }, "页面上没有这个节点了");

    // 第二遍：标记已经关掉，按开始 / 暂停键把刚识别出的 4 道题再过一遍，页面上还是不留痕迹。
    // 模拟 AI 的 4 个答案在第一遍已经用完，这一遍的答题请求都会被它拒掉（改之前按扫描键的第二遍也是这样），
    // 「4 道题答完」不会成立，所以和原来一样看请求数和「不在答题中」
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(() => ai.requests.length === 10, { label: "标记关着时按开始 / 暂停键：又发出四道题的答题请求" });
    await waitFor(async () => (await readContentStatus(ext, tabId)).isRunning === false, { label: "第二遍跑完" });
    equal(await readPageTraces(page), pristine, "第二遍答完，页面上还是没有留下任何痕迹");
    equal(kinds(ai.requests), [...SCAN_THEN_ANSWER, ...SCAN_THEN_ANSWER], "两遍都是扫描一次、答四道题");
  } finally {
    await teardown();
  }
});

// K9 配了自定义模型、面板没开时在网页按快捷键：扫描、答题、续答，每个请求带的都是自定义模型和密钥。
// 会让它失败的生产代码改动：
//   - content.js 快捷键触发扫描时写死用内置默认配置，或者没有先读 AppSettings.getActiveConfig()（config 是空的 / 上一次的）；
//   - 续答（没在运行时按开始 / 暂停键）没有重新读当前模型。
test("K9 配了自定义模型、面板没开时在网页按快捷键：扫描、答题、续答的每个请求带的都是自定义模型和密钥", async () => {
  const { ai, ext, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    // 第 4 题第一遍故意失败：它还空着，后面按开始 / 暂停键续答才会真的再发请求
    ai.setAnswers([...ANSWERS.slice(0, 3), { ...ANSWERS[3], fail: true }, ANSWERS[3]]);
    const tabId = await waitContentScript(ext);
    await panel.close();

    // 扫描键只识别：等「发现 4 道题」出现（= 扫描结束），再按开始 / 暂停键开答
    await waitNoPageToast(page);
    await page.keyboard.press(SCAN_KEY);
    await waitScanToast(page, "扫描结束：出现「发现 N 道题」的小提示");
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(
      async () => {
        const status = await readContentStatus(ext, tabId);
        return status.answeredCount === 3 && !status.isRunning;
      },
      { label: "第一遍：答完前 3 题（第 4 题失败）" },
    );
    equal(await readContentStatus(ext, tabId), { questionCount: 4, answeredCount: 3, isRunning: false }, "第一遍结束：答了 3 题");

    // 续答：剩下的第 4 题补上
    await page.keyboard.press(TOGGLE_KEY);
    await waitAnsweringDone(ext, tabId, 4);
    equal(await readPageState(page), STATE_ALL_ANSWERED, "续答以后 4 道题全部答对");
    equal(kinds(ai.requests), ["analyze", "answer", "answer", "answer", "answer", "answer"], "扫描一次、答题五次（第 4 题失败后补答一次）");

    for (const [index, request] of ai.requests.entries()) {
      equal({ model: request.model, auth: request.auth }, { model: MODEL_ID, auth: `Bearer ${API_KEY}` }, `第 ${index + 1} 个请求（${request.kind}）`);
    }
  } finally {
    await teardown();
  }
});

// K10 运行代际号（审查项 R8）：在途的请求还没回来时按了暂停，紧接着（300 毫秒后）又按开始。
//      被暂停顶替的那一轮醒来以后不再答题、不报「完成」，新一轮接着把剩下的题答完。
// K2、K7 都是等在途那一题做完、再等 2 秒才按「继续」：那时旧一轮早已完全停了，踩不到这个竞态。
// 会让它失败的生产代码改动（content.js 里 4 处 `runId !== currentRunId`，都实测过）：
//   - 4 处全删：旧一轮醒来接着把第 3、4 题答完并报「完成」，新一轮开始时已经没题可答，又报一次——
//     红在「全部完成」的条数（期望 1，实际 2）。「4 题答完、每题一次、面板完成」这三条这时仍是绿的；
//   - 只删 finishAutoFlow 开头那一处：旧一轮的收尾把运行状态清掉并报「完成」，新一轮第 1 题就停，停在 2 题。
// 盯不到的（单独删掉时本用例照过）：runAutoAnswering 等上一轮退完之后那一处（要「暂停 → 开始 → 暂停 → 开始」
// 才踩得到）、answerLoop 每题开头那一处（旧一轮替新一轮把题答完，结果一样）、autoFlowLoop 循环条件那一处
// （现在 goToNextPage 恒返回 false，走不到）。
test("K10 答题中暂停后马上再开始：4 题全部答完、每题只答一次，面板最后是「完成」且只报一次", async () => {
  const { ai, ext, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWERS[0], { ...ANSWERS[1], delayMs: 2500 }, ...ANSWERS.slice(2)]);
    const tabId = await waitContentScript(ext);

    // 扫描键只识别：等「发现 4 道题」出现（= 扫描结束），再按开始 / 暂停键开答
    await waitNoPageToast(page);
    await page.keyboard.press(SCAN_KEY);
    await waitScanToast(page, "扫描结束：出现「发现 N 道题」的小提示");
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(() => kinds(ai.requests).filter((kind) => kind === "answer").length === 2, { label: "第 2 题的答题请求已经发出（它要 2500 毫秒才回）" });

    // 暂停，300 毫秒后马上再开始：第 2 题还在路上，旧一轮的循环正卡在等它
    await page.keyboard.press(TOGGLE_KEY);
    equal(await readContentStatus(ext, tabId), { questionCount: 4, answeredCount: 1, isRunning: false }, "按了暂停：第 1 题已答，不在答题中");
    await page.waitForTimeout(300);
    equal(kinds(ai.requests).filter((kind) => kind === "answer").length, 2, "第 2 题还没回来，暂停后也没有新请求");
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(async () => (await readContentStatus(ext, tabId)).isRunning, { label: "再按一次开始：新一轮占住「运行中」" });
    equal(await readContentStatus(ext, tabId), { questionCount: 4, answeredCount: 1, isRunning: true }, "再开始的那一刻：已经在答题，第 2 题还没回来（旧一轮还卡在等它）");

    await waitAnsweringDone(ext, tabId, 4);
    // 收尾以后留一段时间：被顶替的那一轮要是还做了什么（多答一题、多报一次完成），会落在这段里
    await page.waitForTimeout(1500);

    equal(await readPageState(page), STATE_ALL_ANSWERED, "4 道题全部答完");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "扫描一次、每道题只答一次");
    await waitPanel(panel, { questionCount: "4", answeredCount: "4", startButtonText: "开始自动答题" }, "面板同步成答完");
    equal(await panel.evaluate(() => document.getElementById("statusText").textContent.trim()), "完成", "面板的状态文字");
    const logMessages = await panel.evaluate(() => Array.from(document.querySelectorAll("#logContent .log-msg"), (item) => item.textContent.trim()));
    equal(logMessages.filter((text) => text.includes("全部完成")).length, 1, "面板日志里「全部完成」的条数（被暂停顶替的那一轮不报完成）");
  } finally {
    await teardown();
  }
});

// K11 录制不限制修饰键：Ctrl / ⌘ / Alt 开头的组合、方向键当主键的组合都能录，存进去以后在所有网页里按它都归扩展。
// 会让它失败的生产代码改动：
//   - popup.js 的录制监听重新加上 AppSettings.recorderRejection 这类检查：Ctrl+KeyP / Meta+KeyS / Alt+ArrowLeft 被拒、存储不变；
//   - modules/app-settings.js 的 eventToCombo 带修饰键时还挡 ArrowLeft 这类主键（只该挡裸键）；
//   - popup.html 的设置里还写着「只收带 Alt 的组合」。
test("K11 录制不限制修饰键：Ctrl+KeyP、Meta+KeyS、Alt+ArrowLeft 都能录、存进存储并原样显示；设置里不再写「只收带 Alt」", async () => {
  const ext = await launchExtension();
  try {
    const panel = await openPanel(ext.context, ext.extensionId);
    await panel.click("#openSettingsBtn");
    await waitText(panel, SCAN_RECORD, DEFAULT_KEYS.scan);

    const cases = [
      ["Control+KeyP", "Ctrl+KeyP", IS_MAC ? "⌃P" : "Ctrl+P"],
      ["Meta+KeyS", "Meta+KeyS", IS_MAC ? "⌘S" : "Meta+S"],
      ["Alt+ArrowLeft", "Alt+ArrowLeft", IS_MAC ? "⌥ArrowLeft" : "Alt+ArrowLeft"],
    ];
    let stored = { scan: "Alt+KeyS", toggle: "Alt+KeyA", single: "Alt+KeyQ" };
    for (const [key, combo, label] of cases) {
      await panel.click(SCAN_RECORD);
      await waitText(panel, SCAN_RECORD, RECORDING_TEXT);
      await panel.keyboard.press(key);
      stored = { ...stored, scan: combo };
      await waitStoredHotkeys(panel, stored, `${key} 写进了存储`);
      await waitText(panel, SCAN_RECORD, label);
      equal(await panel.locator(SCAN_HINT).textContent(), "", `录下 ${key}：行内没有提示`);
    }

    const modalText = await panel.locator("#settingsModal").textContent();
    ok(modalText.includes("单个按键或组合键都可以"), "设置弹窗里写明单个按键或组合键都可以");
    ok(!modalText.includes("只收带 Alt 的组合"), "设置弹窗里不再写只收带 Alt 的组合");
  } finally {
    await ext.close();
  }
});

// K14 设置里显示同键提示（审查项 Minor ②）：老用户存储里可能留下重复的键，不能只在录制时拦。
// 会让它失败的生产代码改动：
//   - popup.js 的 renderHotkeys 只画录制时留下的拒绝提示，不比较三行现在的键（重开设置弹窗看不到同键说明）；
//   - 同键提示没按优先级说清楚按下去先执行哪个。
test("K14 设置里两行用了同一个键：重开设置弹窗后，两行的小字都说明和谁同键、按了先执行哪个", async () => {
  const ext = await launchExtension();
  try {
    const panel = await openPanel(ext.context, ext.extensionId);
    await panel.click("#openSettingsBtn");
    await waitText(panel, SCAN_RECORD, DEFAULT_KEYS.scan);
    equal(await panel.locator(SCAN_HINT).textContent(), "", "默认键各不相同：扫描那一行没有同键提示");

    // 模拟以前别的路径写进去的重复值：扫描和开始 / 暂停都是 Alt+Shift+KeyK
    await panel.evaluate((hotkeys) => chrome.storage.sync.set({ hotkeys }), {
      scan: "Alt+Shift+KeyK",
      toggle: "Alt+Shift+KeyK",
      single: "Alt+KeyQ",
    });
    await panel.click("#closeSettingsBtn");
    await panel.close();

    const reopened = await openPanel(ext.context, ext.extensionId);
    await reopened.click("#openSettingsBtn");
    await waitText(reopened, SCAN_RECORD, RECORDED_KEYS.scan);
    await waitText(reopened, TOGGLE_RECORD, RECORDED_KEYS.scan);
    equal(await reopened.locator(SCAN_HINT).textContent(), "和「开始 / 暂停」是同一个键，按了先扫描", "扫描那一行的同键提示");
    equal(await reopened.locator(TOGGLE_HINT).textContent(), "和「扫描题目」是同一个键，按了先扫描", "开始 / 暂停那一行的同键提示");
    equal(await reopened.locator('[data-hotkey="single"] .hotkey-hint').textContent(), "", "没重复的那一行没有提示");
  } finally {
    await ext.close();
  }
});

// K15 三行设成同一个键（审查项 Minor ⑧）：优先级是扫描 > 开始 / 暂停 > 答一题。
// 网页里按键执行扫描（不答题）；面板上答题中按同一个键 = 暂停（扫描按钮灰着时让给开始 / 暂停）。
// 会让它失败的生产代码改动：
//   - content.js 的 onHotkey 不按优先级判断（同键时先去答题 / 答一题）；
//   - popup.js 的 onPanelHotkey 匹配到扫描键就无条件 return：答题中按同一个键什么都不做，暂停不了。
test("K15 三行设成同一个键：网页里按键执行扫描（扫描 > 开始 / 暂停 > 答一题）；面板上答题中按同一个键是暂停", async () => {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  try {
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, { name: MODEL_NAME, baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });

    // 先写存储再打开测试页：内容脚本一启动就读到三行同键
    const shared = "Alt+Shift+KeyK";
    const sharedLabel = IS_MAC ? "⌥⇧K" : "Alt+Shift+K";
    await panel.evaluate((hotkeys) => chrome.storage.sync.set({ hotkeys }), { scan: shared, toggle: shared, single: shared });
    await waitPanelLine(panel, sharedLabel, sharedLabel, sharedLabel);
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([{ ...ANSWERS[0], delayMs: 3000 }, ...ANSWERS.slice(1)]);

    const page = await openFixturePage(ext.context, `${server.url}/multi.html`);
    const tabId = await waitContentScript(ext);

    // 网页里：按一下只扫描（扫描优先），不发任何答题请求
    await waitNoPageToast(page);
    await page.keyboard.press(shared);
    const toast = await waitScanToast(page, "三行同键：网页里按一下先扫描");
    equal(toast.text, "发现 4 道题", "网页里按同一个键：扫描提示");
    equal(kinds(ai.requests), ["analyze"], "网页里按同一个键：执行扫描，不发答题请求");
    equal(await readContentStatus(ext, tabId), { questionCount: 4, answeredCount: 0, isRunning: false }, "网页里按同一个键：只识别，一道没答、不在答题中");
    equal(await readPageState(page), STATE_NOTHING_ANSWERED, "网页里按同一个键：页面上的题目一道都没动");

    // 面板里：开始答题后按同一个键 = 暂停（扫描按钮灰着，让给开始 / 暂停）
    await waitPanel(panel, { questionCount: "4", answeredCount: "0", startButtonText: "开始自动答题" }, "面板同步到扫描完成");
    await panel.click("#startBtn");
    await waitFor(async () => (await readContentStatus(ext, tabId)).isRunning, { label: "内容脚本进入答题中" });
    equal((await readPanel(panel)).startButtonText, "暂停答题", "面板开始答题");

    await panel.bringToFront();
    await panel.keyboard.press(shared);
    await waitFor(async () => (await readPanel(panel)).startButtonText === "开始自动答题", {
      timeout: 5000,
      label: "面板上答题中按同一个键之后回到「开始自动答题」（暂停）",
    });
    await waitFor(async () => !(await readContentStatus(ext, tabId)).isRunning, { label: "内容脚本已暂停" });
    equal(kinds(ai.requests).filter((kind) => kind === "analyze").length, 1, "面板上按同一个键没有重新扫描");
  } finally {
    await ext.close();
    await ai.close();
    await server.close();
  }
});
