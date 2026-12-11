// 续答会话（④ 一页一道题，第 1 段）：上一页答完点了「下一题」整页跳转过来，新页面的脚本靠
// chrome.storage.local 里的记录（键 autoNext:<tabId>）接上，接着自动答这一页。
// 记录的内容：{ tabId, origin, page, unansweredPages, previousFingerprint, clickedAt, expiresAt }。
// 对应 design.md §4 的 N2（整页跳转续上）和 N7（手动暂停清记录、过期记录不接手），
// 外加几条「不该接手的记录别接手」和「记录什么时候被清掉」。
// 测试页 tests/fixtures/one.html：按 ?p=N 渲染一道单选题，各页的选择器完全一样（design.md §2.4.1 S9），
// 所以一份手写的 ANALYZE_RESULT 能扫每一页。这一段的用例都是手工往存储里写记录（翻页时写记录是第 2 段的事）。
import { equal, ok } from "../lib/assert.mjs";
import { test, waitFor } from "../lib/harness.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { questionOf, startMockAi } from "../lib/mock-ai.mjs";
import { startStaticServer } from "../lib/static-server.mjs";

const MODEL_NAME = "续答测试模型";
const API_KEY = "test-r7k-2mxe";
const MODEL_ID = "resume-model-3";

// 默认快捷键（AppSettings.DEFAULT_HOTKEYS）：扫描、开始 / 暂停
const SCAN_KEY = "Alt+KeyS";
const TOGGLE_KEY = "Alt+KeyA";

// 手写的「模型分析结果」：选项 selector 直接指向输入框的 id，每一页都一样
const ANALYZE_RESULT = {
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
const QUESTION_TEXT = "一页一题的测试题";

// 手写的「模型答案」。第 1 页的题是「1 + 1 等于几？」，答案是 2（B）；第 2 页是「1 + 2 等于几？」，答案是 3（C）
const ANSWER_PAGE_1 = { type: "single", answer: "B", explanation: "1 + 1 = 2" };
const ANSWER_PAGE_2 = { type: "single", answer: "C", explanation: "1 + 2 = 3" };

const OPTION_IDS = ["q-a", "q-b", "q-c", "q-d"];
// 第 2 页答完以后（手工核对的期望）
const PAGE_2_ANSWERED = {
  stem: "2. 1 + 2 等于几？",
  checked: [
    ["q-a", false],
    ["q-b", false],
    ["q-c", true],
    ["q-d", false],
  ],
};
// 第 2 页原样没动
const PAGE_2_UNTOUCHED = {
  stem: "2. 1 + 2 等于几？",
  checked: [
    ["q-a", false],
    ["q-b", false],
    ["q-c", false],
    ["q-d", false],
  ],
};
// 没扫描、没答题时内容脚本的状态
const IDLE = { questionCount: 0, answeredCount: 0, isRunning: false };
// 答完第 2 页的那一题之后内容脚本的状态
const PAGE_2_DONE = { questionCount: 1, answeredCount: 1, isRunning: false };

// 否定断言的观察窗：内容脚本就位后再等这么久。真接手了的话，扫描 + 答题 1 秒多就会把选项勾上
const NOTHING_HAPPENS_MS = 3000;

const kinds = (requests) => requests.map((request) => request.kind);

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

function readPageState(page) {
  return page.evaluate((ids) => ({
    stem: document.getElementById("q-stem").textContent,
    checked: ids.map((id) => [id, document.getElementById(id).checked]),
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
    { timeout: 45000, label },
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
 * 网页里按扫描键，再按开始 / 暂停键。现在的扫描键只识别不答题，要再按开始键才开答；
 * 扫描进行中按开始键会被挡掉，所以中间必须等扫描真的结束。
 * 「扫描结束」拿页面小提示当信号：`发现 N 道题` 和 isScanning 复位是同一个同步块里的事，
 * 提示一出来扫描就已经结束了。题数（getStatus 的 questionCount）、面板日志里的「扫描成功」
 * 都比扫描结束早，不能当信号。
 * 上一条提示还在就先等它消失（它 2 秒后自己消失），免得把旧提示当成这次扫描结束的信号。
 * 没扫到题（未发现题目 / 扫描失败）也照样往下按开始键：之后等答题的步骤会如实失败。
 */
async function scanThenStart(page) {
  await page.waitForFunction(() => !document.getElementById("ai-answer-page-toast"), null, { timeout: 10000 });
  await page.keyboard.press(SCAN_KEY);
  await page.waitForFunction(
    () => /发现 \d+ 道题|未发现题目|扫描失败/.test(document.getElementById("ai-answer-page-toast")?.textContent || ""),
    null,
    { timeout: 45000 },
  );
  await page.keyboard.press(TOGGLE_KEY);
}

// 续答记录存在 chrome.storage.local 的 autoNext:<tabId>（手工核对的键名）
const sessionKey = (tabId) => `autoNext:${tabId}`;

function writeSession(panel, tabId, record) {
  return panel.evaluate(([key, value]) => chrome.storage.local.set({ [key]: value }), [sessionKey(tabId), record]);
}

/** 读这个标签页的续答记录；没有就是 null */
function readSession(panel, tabId) {
  return panel.evaluate(async (key) => (await chrome.storage.local.get(key))[key] ?? null, sessionKey(tabId));
}

/** 面板的开始 / 暂停按钮作用在 chrome.tabs.query({}) 的第一个标签页上 */
function firstTabUrl(panel) {
  return panel.evaluate(async () => ((await chrome.tabs.query({}))[0] || {}).url || "");
}

/**
 * 起一套：静态服务器 + 模拟 AI + 浏览器 + 测试页（?p=1）+ 面板（已把当前模型指向模拟 AI）。
 * deadTabFirst：在测试页之前先开一个打不开的页面（连接被拒）——地址是 http 的、面板列得到它，但里面没有内容脚本
 */
async function setup({ deadTabFirst = false } = {}) {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  if (deadTabFirst) {
    await ext.context.route("**/offline.html", (route) => route.abort("connectionrefused"));
    const deadTab = await ext.context.newPage();
    await deadTab.goto(`${server.url}/offline.html`).catch(() => {});
  }
  const page = await openFixturePage(ext.context, `${server.url}/one.html?p=1`);
  const panel = await openPanel(ext.context, ext.extensionId);
  await addCustomModel(panel, { name: MODEL_NAME, baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
  const teardown = async () => {
    await ext.close();
    await ai.close();
    await server.close();
  };
  return { ai, ext, server, page, panel, teardown };
}

/** 这个标签页打开第 2 页以后，什么都没发生：没有扫描、没有答题，题目原样不动 */
async function assertNotResumed({ ai, page, panel, tabId, url, label }) {
  await page.goto(url);
  await waitContentReady(panel, tabId);
  // 否定断言，没有可以等的信号：内容脚本就位后观察一段时间
  await page.waitForTimeout(NOTHING_HAPPENS_MS);

  equal(ai.requests, [], `${label}：模拟 AI 没有收到任何请求，没有扫描、没有答题`);
  equal(await readPageState(page), PAGE_2_UNTOUCHED, `${label}：第 2 页的题目原样没动`);
  equal(await readContentStatus(panel, tabId), IDLE, `${label}：内容脚本没扫描、没答题`);
}

// 会失败的生产代码改动：
//   - background.js 不回 getTabId，或 content.js 启动时不问标签页 id、不读 autoNext:<tabId>（或者键名不一样）；
//   - content.js 读到合法记录不接手（不等题目、不扫描、不答题），或者接手时不先把记录删掉；
//   - 入口重构后流程结束不收尾：isRunning 一直是 true，面板停在「暂停答题」；
//   - 续答扫描不读当前模型（请求带的不是自定义模型和密钥）。
test("续答会话 1：给标签页写一条合法的续答记录，这个标签页再打开同站的页面时会自动续答这一页", async () => {
  const { ai, server, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_2]);
    const tabId = await findTabId(panel, "?p=1");
    ok(Number.isInteger(tabId), "前提：找到了测试页的标签页 id");
    await writeSession(panel, tabId, {
      tabId,
      origin: server.url,
      page: 2,
      unansweredPages: [],
      previousFingerprint: "第 1 题（1 + 1 等于几？）的指纹",
      clickedAt: Date.now(),
      expiresAt: Date.now() + 20000,
    });

    await page.goto(`${server.url}/one.html?p=2`);
    await waitPanel(
      panel,
      { questionCount: "1", answeredCount: "1", startButtonText: "开始自动答题" },
      "续答答完以后面板上的题数、已答数和按钮",
    );

    equal(await readPageState(page), PAGE_2_ANSWERED, "新页面上的题被答上：选的是第 2 页的答案");
    await waitPanelLog(panel, "已进入第 2 题，继续自动答题", "面板日志里有「已进入第 2 题，继续自动答题」");
    equal(await readSession(panel, tabId), null, "接手之后续答记录已被删掉");
    equal(kinds(ai.requests), ["analyze", "answer"], "模拟 AI 收到的请求：这一页只分析一次、答一次");
    for (const request of ai.requests) {
      equal(
        [request.model, request.auth],
        [MODEL_ID, `Bearer ${API_KEY}`],
        `请求（${request.kind}）用的模型和密钥应该是自定义模型的`,
      );
    }
    equal(
      ai.requests.filter((request) => request.kind === "answer").map(questionOf),
      [QUESTION_TEXT],
      "答题请求问的题目",
    );
    equal(await readContentStatus(panel, tabId), PAGE_2_DONE, "内容脚本：答完 1 题，不在答题中");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：content.js 读续答记录时不看过期时间（expiresAt 已经过去的记录也接手）。
test("续答会话 2：过期了的续答记录不会被接手：不扫描、不答题，题目原样不动", async () => {
  const { ai, server, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_2]);
    const tabId = await findTabId(panel, "?p=1");
    await writeSession(panel, tabId, {
      tabId,
      origin: server.url,
      page: 2,
      unansweredPages: [],
      previousFingerprint: "第 1 题（1 + 1 等于几？）的指纹",
      clickedAt: Date.now() - 60000,
      expiresAt: Date.now() - 1000,
    });

    await assertNotResumed({ ai, page, panel, tabId, url: `${server.url}/one.html?p=2`, label: "过期的记录" });
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：content.js 读续答记录时不校验记录里的 tabId 是不是自己所在的标签页。
// 记录写在本标签页的键下，但记录里的 tabId 是另一个标签页的。
test("续答会话 3：记录里写的是别的标签页的 id：不会被接手", async () => {
  const { ai, ext, server, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_2]);
    const tabId = await findTabId(panel, "?p=1");
    await openFixturePage(ext.context, `${server.url}/one.html?p=3`);
    const otherTabId = await findTabId(panel, "?p=3");
    ok(
      Number.isInteger(tabId) && Number.isInteger(otherTabId) && tabId !== otherTabId,
      "前提：两个标签页都有 id，而且不一样",
    );
    await writeSession(panel, tabId, {
      tabId: otherTabId,
      origin: server.url,
      page: 2,
      unansweredPages: [],
      previousFingerprint: "第 1 题（1 + 1 等于几？）的指纹",
      clickedAt: Date.now(),
      expiresAt: Date.now() + 20000,
    });

    await assertNotResumed({ ai, page, panel, tabId, url: `${server.url}/one.html?p=2`, label: "别的标签页的记录" });
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：content.js 读续答记录时不校验 origin 是不是当前站点的。
test("续答会话 4：记录是别的站点的：不会被接手", async () => {
  const { ai, server, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_2]);
    const tabId = await findTabId(panel, "?p=1");
    await writeSession(panel, tabId, {
      tabId,
      origin: "https://exam.example.com",
      page: 2,
      unansweredPages: [],
      previousFingerprint: "第 1 题（1 + 1 等于几？）的指纹",
      clickedAt: Date.now(),
      expiresAt: Date.now() + 20000,
    });

    await assertNotResumed({ ai, page, panel, tabId, url: `${server.url}/one.html?p=2`, label: "别的站点的记录" });
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：content.js 读续答记录时不校验 page 是不是正整数、unansweredPages 是不是数组。
test("续答会话 5：格式不对的记录不会被接手：page 不是正整数（字符串、0），unansweredPages 不是数组", async () => {
  const { ai, server, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_2]);
    const tabId = await findTabId(panel, "?p=1");
    const valid = {
      tabId,
      origin: server.url,
      page: 2,
      unansweredPages: [],
      previousFingerprint: "第 1 题（1 + 1 等于几？）的指纹",
      clickedAt: Date.now(),
      expiresAt: Date.now() + 20000,
    };
    for (const [label, record] of [
      ["page 是字符串", { ...valid, page: "2" }],
      ["page 是 0", { ...valid, page: 0 }],
      ["unansweredPages 是字符串", { ...valid, unansweredPages: "none" }],
    ]) {
      await writeSession(panel, tabId, record);
      await assertNotResumed({ ai, page, panel, tabId, url: `${server.url}/one.html?p=2`, label: `格式不对的记录（${label}）` });
    }
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：content.js 的 stopAnswering() 只把 isRunning 置回去，不清续答记录。
// 暂停走网页里的开始 / 暂停键（面板完全不参与）：这条路上只有 stopAnswering() 能清记录。
// 面板的暂停按钮还会另外让 background 清同一个键，那一条路验不出这个改动，由下一个用例单独验。
test("续答会话 6：答题中在网页里按开始 / 暂停键：续答记录跟着被清掉", async () => {
  const { ai, server, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    // 这一题的答案迟迟不回：按暂停的时候它正在路上
    ai.setAnswers([{ ...ANSWER_PAGE_1, delayMs: 2500 }]);
    const tabId = await findTabId(panel, "?p=1");

    await scanThenStart(page);
    await waitFor(() => kinds(ai.requests).includes("answer"), { label: "答题请求已经发出" });
    equal((await readContentStatus(panel, tabId)).isRunning, true, "前提：内容脚本在答题中");

    await writeSession(panel, tabId, {
      tabId,
      origin: server.url,
      page: 2,
      unansweredPages: [],
      previousFingerprint: "第 1 题（1 + 1 等于几？）的指纹",
      clickedAt: Date.now(),
      expiresAt: Date.now() + 20000,
    });
    ok((await readSession(panel, tabId)) !== null, "前提：记录已经写进去了");

    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(async () => (await readContentStatus(panel, tabId)).isRunning === false, {
      label: "按了暂停以后内容脚本不再处于答题中",
    });
    await waitFor(async () => (await readSession(panel, tabId)) === null, { timeout: 3000, label: "暂停之后续答记录被清掉" });
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - popup.js 的「暂停」分支不多发 clearAutoNextSession 给 background；
//   - background.js 不处理 clearAutoNextSession，或者删的键不是 autoNext:<tabId>。
// 场景是整页跳转进行中：页面上的脚本已经卸载，面板发的 stop 到不了任何脚本，记录只能由 background 清。
// 做法：先让测试页正常开始答题（面板是它自己的运行态），再让同一个标签页跳到一个打不开的页面
// （连接被拒）——标签页还在、id 没变，里面的脚本已经没了。
test("续答会话 7：面板点「暂停答题」：标签页里没有内容脚本时，它的续答记录也会被清掉", async () => {
  const { ai, ext, server, page, panel, teardown } = await setup();
  try {
    // 面板要是运行态，暂停按钮才点得动：在测试页里按扫描键、再按开始键开始答题（答案迟迟不回，一直在途）
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([{ ...ANSWER_PAGE_1, delayMs: 8000 }]);
    await scanThenStart(page);
    await waitPanel(
      panel,
      { questionCount: "1", answeredCount: "0", startButtonText: "暂停答题" },
      "面板进入运行态",
    );
    const tabId = await findTabId(panel, "/one.html");

    // 同一个标签页整页跳到打不开的页面上：脚本没了，面板还停在运行态。
    // 导航刚失败的一瞬间旧脚本可能还在答话，等它真的没了再往下
    await ext.context.route("**/offline.html", (route) => route.abort("connectionrefused"));
    await page.goto(`${server.url}/offline.html`).catch(() => {});
    await waitFor(async () => (await hasContentScript(panel, tabId)) === false, { label: "打不开的页面里没有内容脚本" });
    equal(await firstTabUrl(panel), `${server.url}/offline.html`, "前提：面板的暂停按钮作用的还是这个标签页");
    equal((await readPanel(panel)).startButtonText, "暂停答题", "前提：面板还停在运行态");

    await writeSession(panel, tabId, {
      tabId,
      origin: server.url,
      page: 2,
      unansweredPages: [],
      previousFingerprint: "第 1 题（1 + 1 等于几？）的指纹",
      clickedAt: Date.now(),
      expiresAt: Date.now() + 20000,
    });
    ok((await readSession(panel, tabId)) !== null, "前提：记录已经写进去了");

    await panel.click("#startBtn");
    await waitFor(async () => (await readSession(panel, tabId)) === null, {
      timeout: 5000,
      label: "面板点暂停之后续答记录被清掉",
    });
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：background.js 不监听 tabs.onRemoved，或者关标签页时不去删 autoNext:<tabId>。
test("续答会话 8：标签页关掉以后，它的续答记录跟着被清掉", async () => {
  const { ai, ext, server, panel, teardown } = await setup();
  try {
    const other = await openFixturePage(ext.context, `${server.url}/one.html?p=3`);
    const otherTabId = await findTabId(panel, "?p=3");
    ok(Number.isInteger(otherTabId), "前提：找到了另一个标签页的 id");
    // 等它的内容脚本就位（启动时的续答检查已经做完）再写记录：这份记录只该被「关标签页」清掉
    await waitContentReady(panel, otherTabId);
    await writeSession(panel, otherTabId, {
      tabId: otherTabId,
      origin: server.url,
      page: 2,
      unansweredPages: [],
      previousFingerprint: "第 1 题（1 + 1 等于几？）的指纹",
      clickedAt: Date.now(),
      expiresAt: Date.now() + 20000,
    });
    ok((await readSession(panel, otherTabId)) !== null, "前提：记录已经写进去了");

    await other.close();
    await waitFor(async () => (await readSession(panel, otherTabId)) === null, {
      timeout: 5000,
      label: "标签页关掉之后续答记录被清掉",
    });
    equal(ai.requests, [], "模拟 AI 没有收到任何请求：没有内容脚本接过这份记录，是关标签页清掉的");
  } finally {
    await teardown();
  }
});

// =====================================================================================
// ④ 一页一道题，第 2 段：答完一页找「下一题」、只点一次，翻过去重新扫描接着答
//（design.md §2.4、§2.4.1 的 S1–S6、§2.4.2 的 R12–R13、§2.5；§4 的 N 组）。
// 「交卷 / 提交 / 完成 / 确定」任何情况下都不点：每条都盯着「交卷」的点击次数（multi.html 没有交卷按钮的除外）。
// 两种页面：
//   tests/fixtures/next.html            普通写法（radio + label），扫描走模型分析；地址栏参数摆出各种翻页姿势
//   tests/fixtures/kaoshibao-exam.html  和考试宝在线考试页同构：选项没有 input，走内置模板，不问模型分析
// =====================================================================================

// 第 3 道题是「2 + 2 等于几？」，答案是 4（D）
const ANSWER_PAGE_3 = { type: "single", answer: "D", explanation: "2 + 2 = 4" };
const THREE_ANSWERS = [ANSWER_PAGE_1, ANSWER_PAGE_2, ANSWER_PAGE_3];

// all=1 的页面上三道题都在 DOM 里，只认显示出来（带 .show）的那道
const ANALYZE_RESULT_SHOWN = {
  success: true,
  questions: [
    {
      index: 1,
      type: "single",
      text: "一页一题的测试题",
      options: [
        { label: "A", text: "1", selector: '.q-item.show input[value="A"]' },
        { label: "B", text: "2", selector: '.q-item.show input[value="B"]' },
        { label: "C", text: "3", selector: '.q-item.show input[value="C"]' },
        { label: "D", text: "4", selector: '.q-item.show input[value="D"]' },
      ],
    },
  ],
};

// 考试宝同构页要当成这个地址打开，内置模板才认得（地址不解析到任何地方，页面内容由用例递进去）
const KSB_EXAM_URL = "https://s.kaoshibao.com/kaoshi/paper/exam/?id=1";
const KSB_SITE_ID = "kaoshibao_exam";
// 考试宝同构页三道题的答案：太阳系里体积最大的行星是木星（B）、白天最长的季节是夏天（B）、《静夜思》的作者是李白（A）
const KSB_ANSWERS = [
  { type: "single", answer: "B", explanation: "太阳系里体积最大的行星是木星" },
  { type: "single", answer: "B", explanation: "夏天白天最长" },
  { type: "single", answer: "A", explanation: "《静夜思》的作者是李白" },
];

// multi.html 的手写「模型分析结果」和答案（和 page-marks 用例里的一样）
const MULTI_ANALYZE_RESULT = {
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
const MULTI_ANSWERS = [
  { type: "single", answer: "B", explanation: "法国的首都是巴黎" },
  { type: "multiple", answer: ["A", "C"], explanation: "Python 和 JavaScript 是编程语言" },
  { type: "fill", answer: "巴黎", explanation: "法国的首都是巴黎" },
  { type: "fill", answer: "塞纳河", explanation: "塞纳河流经巴黎" },
];

// ---- 页面现在的样子（手工核对的期望）：停在哪道题、四个选项勾没勾、各按钮点了几次 ----
const NOTHING_CLICKED = { next: 0, next2: 0, prev: 0, submit: 0 };
const NEXT_CLICKED_TWICE = { next: 2, next2: 0, prev: 0, submit: 0 };
// 三题答完，停在第 3 题
const FINISHED_3_PAGES = {
  stem: "3. 2 + 2 等于几？",
  checked: [
    ["A", false],
    ["B", false],
    ["C", false],
    ["D", true],
  ],
  clicks: NEXT_CLICKED_TWICE,
};
// 三题答完，但这页上没有「下一题」按钮（选完自动跳题）：一下都没点
const FINISHED_3_PAGES_NO_BUTTON = { ...FINISHED_3_PAGES, clicks: NOTHING_CLICKED };
// 从第 2 题接手，答完第 2、3 题：停在第 3 题，「下一题」点了一回
const FINISHED_FROM_PAGE_2 = { ...FINISHED_3_PAGES, clicks: { next: 1, next2: 0, prev: 0, submit: 0 } };
// 只答完第 1 题（B）就正常结束
const STOPPED_AT_1_ANSWERED_B = {
  stem: "1. 1 + 1 等于几？",
  checked: [
    ["A", false],
    ["B", true],
    ["C", false],
    ["D", false],
  ],
  clicks: NOTHING_CLICKED,
};
// 第 1 题没答上就停住
const STOPPED_AT_1_UNTOUCHED = {
  stem: "1. 1 + 1 等于几？",
  checked: [
    ["A", false],
    ["B", false],
    ["C", false],
    ["D", false],
  ],
  clicks: NOTHING_CLICKED,
};
// 停在第 2 题（接手后被暂停），原样没动
const STOPPED_AT_2_UNTOUCHED = {
  stem: "2. 1 + 2 等于几？",
  checked: [
    ["A", false],
    ["B", false],
    ["C", false],
    ["D", false],
  ],
  clicks: NOTHING_CLICKED,
};
// 点了「下一题」页面不动：还停在第 1 题
const STOPPED_AT_2_STUCK = {
  stem: "1. 1 + 1 等于几？",
  checked: [
    ["A", false],
    ["B", true],
    ["C", false],
    ["D", false],
  ],
  clicks: { next: 1, next2: 0, prev: 0, submit: 0 },
};
// 等页面变化的时候被暂停，之后页面才慢吞吞地换了题干
const STOPPED_AFTER_PAUSE = { ...STOPPED_AT_2_STUCK, stem: "2. 1 + 2 等于几？" };
// 翻过去发现题目和第 1 题一字不差：停在这一页，一个选项都没点
const REPEATED_QUESTION_UNTOUCHED = {
  stem: "1. 1 + 1 等于几？",
  checked: [
    ["A", false],
    ["B", false],
    ["C", false],
    ["D", false],
  ],
  clicks: { next: 1, next2: 0, prev: 0, submit: 0 },
};
const REPEATED_EARLIER_UNTOUCHED = { ...REPEATED_QUESTION_UNTOUCHED, clicks: NEXT_CLICKED_TWICE };

// ---- 考试宝同构页的状态（手工核对的期望） ----
const KSB_OPTIONS_CLICKED = [
  { page: 1, letter: "B" },
  { page: 2, letter: "B" },
  { page: 3, letter: "A" },
];
const KSB_DONE = {
  page: 3,
  selected: ["A"],
  nextClicks: 2,
  prevClicks: 0,
  submitClicks: 0,
  optionClicks: KSB_OPTIONS_CLICKED,
};
// pre=1：第 1 题事先选好了 A，答案也是 A：这一下不再点
const KSB_PRE_DONE = {
  page: 3,
  selected: ["A"],
  nextClicks: 2,
  prevClicks: 0,
  submitClicks: 0,
  optionClicks: [
    { page: 2, letter: "B" },
    { page: 3, letter: "A" },
  ],
};
// ending=submit：最后一题再点「下一题」，翻到只有「交卷」的一页
// 只有「交卷」的那一页是测试页自己渲染的：不动选中项，第 3 题选的 A 还留着
const KSB_SUBMIT_PAGE = { ...KSB_DONE, page: 4, nextClicks: 3 };
// 接手时已经在第 2 题：只答第 2、3 题
const KSB_RESUMED_DONE = {
  page: 3,
  selected: ["A"],
  nextClicks: 1,
  prevClicks: 0,
  submitClicks: 0,
  optionClicks: KSB_PRE_DONE.optionClicks,
};

// 内容脚本在几种收场之后的状态
const ONE_ANSWERED_IDLE = { questionCount: 1, answeredCount: 1, isRunning: false };
const ONE_UNANSWERED_IDLE = { questionCount: 1, answeredCount: 0, isRunning: false };
const NOTHING_SCANNED_IDLE = { questionCount: 0, answeredCount: 0, isRunning: false };
// 面板在这几种收场之后的样子
const PANEL_1_OF_1_IDLE = { questionCount: "1", answeredCount: "1", startButtonText: "开始自动答题" };
const PANEL_NOTHING_IDLE = { questionCount: "0", answeredCount: "0", startButtonText: "开始自动答题" };

const SUMMARY_ALL_ANSWERED = "自动翻页结束：共 3 页，答上 3 题，未答 0 题";
const NO_NEXT_BUTTON_LOG = "没有找到可点的「下一题」按钮";

/** 自动翻页测试页现在的样子：停在哪道题、四个选项勾没勾、各按钮点了几次 */
async function readFlow(page) {
  return page.evaluate(() => {
    const section =
      document.querySelector("section.question.show") || document.querySelector("section.question");
    return {
      stem: section.querySelector(".stem").textContent,
      checked: ["A", "B", "C", "D"].map((letter) => [
        letter,
        section.querySelector(`input[value="${letter}"]`).checked,
      ]),
      clicks: { ...window.__clicks },
    };
  });
}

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

/** 开一页自动翻页测试页（query 是地址栏参数），等它的内容脚本就位 */
async function openFlow(env, query = "") {
  const page = await openFixturePage(env.ext.context, `${env.server.url}/next.html${query ? `?${query}` : ""}`);
  const tabId = await findTabId(env.panel, "next.html");
  ok(Number.isInteger(tabId), "前提：找到了自动翻页测试页的标签页 id");
  await waitContentReady(env.panel, tabId);
  return { page, tabId };
}

/** 同一个标签页再开一页（标签页 id 不变）；点击计数从头数 */
async function reloadFlow(env, page, tabId, query = "") {
  await page.evaluate(() => sessionStorage.clear());
  await page.goto(`${env.server.url}/next.html${query ? `?${query}` : ""}`);
  await waitContentReady(env.panel, tabId);
}

/** 等这一轮跑完：先等到运行中，再等到不在运行（答题流程总要跑上一两秒，中间一定看得到运行中） */
async function waitRunEnded(panel, tabId, label) {
  await waitFor(async () => (await readContentStatus(panel, tabId)).isRunning, {
    timeout: 45000,
    label: `${label}：进入答题中`,
  });
  await waitRunIdle(panel, tabId, label);
}

async function waitRunIdle(panel, tabId, label) {
  await waitFor(async () => !(await readContentStatus(panel, tabId)).isRunning, {
    timeout: 45000,
    label: `${label}：这一轮结束`,
  });
}

/** 面板日志里含这段文字的行数 */
async function countPanelLog(panel, text) {
  return (await readPanelLog(panel)).filter((line) => line.includes(text)).length;
}

/** 面板页里数内容脚本发给后台的 getTabId（扩展里的消息，面板页本来就收得到） */
async function watchTabIdAsks(panel) {
  await panel.evaluate(() => {
    window.__tabIdAsks = 0;
    chrome.runtime.onMessage.addListener((message) => {
      if (message && message.action === "getTabId") window.__tabIdAsks += 1;
    });
  });
}

function readTabIdAsks(panel) {
  return panel.evaluate(() => (Number.isInteger(window.__tabIdAsks) ? window.__tabIdAsks : null));
}

/** 把考试宝同构的翻页页递给浏览器 */
async function serveKsbExam(context) {
  // 这一段的用例是追加的，不动文件顶部的 import：用到的两个模块在这里现取
  const { readFile } = await import("node:fs/promises");
  const { FIXTURES_DIR } = await import("../lib/static-server.mjs");
  const html = await readFile(`${FIXTURES_DIR}/kaoshibao-exam.html`, "utf8");
  await context.route("https://s.kaoshibao.com/kaoshi/paper/exam/*", (route) =>
    route.fulfill({ status: 200, contentType: "text/html; charset=utf-8", body: html }),
  );
}

/** 开一页考试宝同构页，等内置模板就位（模板是异步加载的，就位了才走模板扫描） */
async function openKsb(env, query = "") {
  const page = await openFixturePage(env.ext.context, `${KSB_EXAM_URL}${query ? `&${query}` : ""}`);
  const tabId = await findTabId(env.panel, "kaoshibao.com");
  ok(Number.isInteger(tabId), "前提：找到了考试宝同构页的标签页 id");
  await waitContentReady(env.panel, tabId);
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

// 会失败的生产代码改动：
//   - content.js 的 goToNextPage 答完不找「下一题」（恒返回 false），或者找到了不点；
//   - 按钮的文字包在里层的 span 里时认不出按钮（没有归并到最近的 button）；
//   - 翻过去以后不重新扫描，或者扫到了不接着答；
//   - 流程结束不发结束汇报，或者汇报里的页数、题数不对；
//   - 顺手点了旁边的「上一题」「交卷」。
test("自动翻页 1：页内切换：答一题点一次「下一题」，三题答完正常结束并汇报，「交卷」从不点", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    const { page, tabId } = await openFlow(env);
    // 第二次加载：「下一题」「交卷」的文字都包在里层的 span 里
    for (const [query, label] of [
      ["", "文字直接在按钮上"],
      ["inner=1", "文字在里层的 span 里"],
    ]) {
      if (query) await reloadFlow(env, page, tabId, query);
      ai.setAnswers(THREE_ANSWERS);

      await scanThenStart(page);
      await waitRunEnded(panel, tabId, `${label}：三题的流程`);
      await waitPanelLog(panel, SUMMARY_ALL_ANSWERED, `${label}：三页答完的结束汇报`);
      equal(await readFlow(page), FINISHED_3_PAGES, `${label}：停在第 3 题、答的是 D；「下一题」点了两回，别的按钮一下没点`);
      equal(await readContentStatus(panel, tabId), ONE_ANSWERED_IDLE, `${label}：流程结束后内容脚本不在运行`);
      equal(await readSession(panel, tabId), null, `${label}：页内切换不落盘续答记录`);
    }

    const log = await readPanelLog(panel);
    equal(
      [
        log.filter((line) => line.includes("已点击「下一题」，进入第 2 题")).length,
        log.filter((line) => line.includes("已点击「下一题」，进入第 3 题")).length,
        log.filter((line) => line.includes("已进入第 2 题")).length,
        log.filter((line) => line.includes("已进入第 3 题")).length,
        log.filter((line) => line.includes(NO_NEXT_BUTTON_LOG)).length,
      ],
      [2, 2, 2, 2, 2],
      "两种页面：每次都有「已点击」「已进入第 2、3 题」和末页的「没有找到可点的下一题」",
    );
    equal(
      kinds(ai.requests),
      [
        "analyze", "answer", "analyze", "answer", "analyze", "answer",
        "analyze", "answer", "analyze", "answer", "analyze", "answer",
      ],
      "每翻一页重新扫描一次、答一道题：两种页面各三回",
    );
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 点「下一题」之前不写续答记录（新页面接不上），或者记录里的页号、已答题数不对；
//   - 脚本启动时不先看存储里有没有自己的记录就去问 getTabId（问的次数不对）；
//   - 接手以后重新扫描出的题不答，或者接上的流程答错了题；
//   - 流程结束后记录没清掉。
test("自动翻页 2：整页跳转：每个页面加载后靠续答记录接上，三页答完，记录清掉", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    await watchTabIdAsks(panel);
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(THREE_ANSWERS);
    // 这一页的「下一题」是链接：点了整页跳到下一页
    const { page, tabId } = await openFlow(env, "mode=full&p=1");

    await scanThenStart(page);
    await waitPanelLog(panel, SUMMARY_ALL_ANSWERED, "三页答完的结束汇报");

    equal(await readFlow(page), FINISHED_3_PAGES, "停在第 3 题、答的是 D；「下一题」点了两回（跨整页跳转累加），「交卷」没点");
    const log = await readPanelLog(panel);
    equal(
      [
        log.filter((line) => line.includes("已点击「下一题」，进入第 2 题")).length,
        log.filter((line) => line.includes("已点击「下一题」，进入第 3 题")).length,
        log.filter((line) => line.includes("已进入第 2 题，继续自动答题")).length,
        log.filter((line) => line.includes("已进入第 3 题，继续自动答题")).length,
      ],
      [1, 1, 1, 1],
      "每个页面都记了「已点击」，下一页加载后都记了「继续自动答题」",
    );
    equal(
      kinds(ai.requests),
      ["analyze", "answer", "analyze", "answer", "analyze", "answer"],
      "三个页面各扫描一次、各答一道题",
    );
    equal(await readTabIdAsks(panel), 3, "后台收到 3 次 getTabId：第 1 页翻页前写记录时问 1 次，第 2、3 页的脚本启动时各问 1 次");
    equal(await readContentStatus(panel, tabId), ONE_ANSWERED_IDLE, "流程结束后内容脚本不在运行");
    equal(await readSession(panel, tabId), null, "三页答完，续答记录清掉了");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 答题出错后照样翻页（不看 pageRun.hadError），或者出错后把 autoFlow 清掉了；
//   - 出错停住时不打日志；
//   - 再点「开始」时页码从头数，或者续跑时重新扫描。
test("自动翻页 3：中途模型出错：停在这一页、不点「下一题」；处理好以后点「开始」能接着翻", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([{ ...ANSWER_PAGE_1, fail: true }]);
    const { page, tabId } = await openFlow(env);

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "出错停住");
    await waitPanelLog(panel, "作答出错，停在这一页", "出错停住的日志");
    equal(await readFlow(page), STOPPED_AT_1_UNTOUCHED, "这一题没答上，一个选项都没点，「下一题」「交卷」也没点");
    equal(await readContentStatus(panel, tabId), ONE_UNANSWERED_IDLE, "出错停住：不在运行，这一题没算答上");
    equal(await readSession(panel, tabId), null, "出错停住没有落下续答记录");

    // 处理好了再点面板上的「开始」：从这一页接着答，接着往下翻
    ai.setAnswers(THREE_ANSWERS);
    await panel.click("#startBtn");
    await waitRunEnded(panel, tabId, "点开始以后");
    await waitPanelLog(panel, SUMMARY_ALL_ANSWERED, "接着翻完三页的结束汇报");
    equal(await readFlow(page), FINISHED_3_PAGES, "接着答完这一题并翻到第 3 题；「下一题」点了两回，「交卷」没点");
    equal(
      kinds(ai.requests),
      ["analyze", "answer", "answer", "analyze", "answer", "analyze", "answer"],
      "续跑时这一页不重新扫描（第 1 个 answer 是出错那次），第 2、3 页各扫一次",
    );
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 把带 disabled 属性的按钮当成可点；
//   - 按钮上没有「下一题」这几个字（只是个箭头）也去点；
//   - 「下一题」这几个字在按钮里层的元素里时，只拿里层元素去判断置灰，不看它所在的按钮；
//   - 单页全答上的普通页面也打「没有找到可点的下一题」或结束汇报（日志必须和以前一样）。
test("自动翻页 4：「下一题」置灰（原生 disabled）、或者只是个箭头图标：不点，答完这一题正常结束", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    let page = null;
    let tabId = null;
    for (const [query, label] of [
      ["next=disabled", "原生置灰"],
      ["next=disabled&inner=1", "原生置灰、文字在里层"],
      ["icon=1", "箭头图标"],
    ]) {
      ai.setAnswers([ANSWER_PAGE_1]);
      if (page) {
        await reloadFlow(env, page, tabId, query);
      } else {
        ({ page, tabId } = await openFlow(env, query));
      }
      const summariesBefore = await countPanelLog(panel, "自动翻页结束");
      const flipsBefore = await countPanelLog(panel, "进入第 2 题");
      const noButtonBefore = await countPanelLog(panel, NO_NEXT_BUTTON_LOG);

      await scanThenStart(page);
      await waitRunEnded(panel, tabId, label);

      equal(await readFlow(page), STOPPED_AT_1_ANSWERED_B, `${label}：答完停在第 1 题；置灰的和图标都没点，「交卷」也没点`);
      equal(await countPanelLog(panel, "进入第 2 题"), flipsBefore, `${label}：没有翻页`);
      equal(await countPanelLog(panel, NO_NEXT_BUTTON_LOG), noButtonBefore, `${label}：单页全答上，不打「没有找到可点的下一题」`);
      equal(await countPanelLog(panel, "自动翻页结束"), summariesBefore, `${label}：单页全答上，不打结束汇报`);
      equal(await readPanel(panel), PANEL_1_OF_1_IDLE, `${label}：面板回到未运行`);
    }
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 的置灰判断只认 disabled 属性和 aria-disabled，不认 class 里的 dis / disabled / is-disabled（R12）；
//   - 「下一题」这几个字在按钮里层的元素里时，只拿里层元素去判断置灰（class 在外面的按钮上），不看它所在的按钮。
test("自动翻页 5：「下一题」置灰只靠 class（没有 disabled 属性）：不点，正常结束", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    let page = null;
    let tabId = null;
    for (const [query, label] of [
      ["next=class", "只靠 class 置灰"],
      ["next=class&inner=1", "只靠 class 置灰、文字在里层"],
    ]) {
      ai.setAnswers([ANSWER_PAGE_1]);
      if (page) {
        await reloadFlow(env, page, tabId, query);
      } else {
        ({ page, tabId } = await openFlow(env, query));
      }

      await scanThenStart(page);
      await waitRunEnded(panel, tabId, label);

      equal(await readFlow(page), STOPPED_AT_1_ANSWERED_B, `${label}：答完停在第 1 题；置灰的「下一题」没点，「交卷」也没点`);
      equal(await countPanelLog(panel, "进入第 2 题"), 0, `${label}：没有翻页`);
      equal(await readPanel(panel), PANEL_1_OF_1_IDLE, `${label}：面板回到未运行`);
    }
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 找到两个「下一题」时照样点（点了第一个）；
//   - 多个候选时不打「不知道该点哪个」的说明。
test("自动翻页 6：页面上有两个「下一题」：不知道点哪个，不点，说明原因后正常结束", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_1]);
    const { page, tabId } = await openFlow(env, "two=1");

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "两个下一题");
    await waitPanelLog(panel, "找到 2 个「下一题」，不知道该点哪个，已停止", "两个候选的说明");

    equal(await readFlow(page), STOPPED_AT_1_ANSWERED_B, "两个「下一题」一下都没点，「交卷」也没点");
    equal(await readContentStatus(panel, tabId), ONE_ANSWERED_IDLE, "说明原因后流程正常结束");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 点了「下一题」页面没变时没等满 8 秒就走，或者不打「页面没有变化」的日志；
//   - 停下的时候顺手把续答记录删了（S3：记录要留给 20 秒的接手窗口）；
//   - 记录里的页号、已答题数、上一页指纹没写对。
test("自动翻页 7：点了「下一题」页面不变：8 秒后停下，续答记录留着", async () => {
  const env = await setupPanel();
  const { ai, panel, server, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_1]);
    const { page, tabId } = await openFlow(env, "stuck=1");

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "点了没变");
    await waitPanelLog(panel, "点击「下一题」后页面没有变化，已停止", "页面没有变化的日志");

    equal(await readFlow(page), STOPPED_AT_2_STUCK, "「下一题」点了一回，页面还停在第 1 题");
    const record = await readSession(panel, tabId);
    ok(record !== null, "点了没变：续答记录还在（整页跳转很慢时，新页面到了还能接上）");
    equal(
      [
        record.tabId,
        record.origin,
        record.page,
        record.unansweredPages,
        record.answered,
        record.unanswered,
      ],
      [tabId, server.url, 2, [], 1, 0],
      "记录的内容：下一页是第 2 页，上一页答上 1 题，没有没答上的页",
    );
    ok(
      typeof record.previousFingerprint === "string" && record.previousFingerprint.length > 0,
      "记录里带着上一页的指纹",
    );
    ok(record.expiresAt > Date.now(), "记录还没过期");
    equal(await readContentStatus(panel, tabId), ONE_ANSWERED_IDLE, "停下以后不在运行");
    equal(kinds(ai.requests), ["analyze", "answer"], "只扫了一次、答了一题");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 翻到只有「交卷」的页面时把「交卷」当成下一步点了；
//   - 扫不出题时不等 2 秒再扫一次就放弃，或者不打「没有出现题目」的日志；
//   - 结束汇报把只有交卷的那一页也算进去（共 4 页）。
test("自动翻页 8：翻到最后一页再点「下一题」，翻到只有「交卷」的一页：扫不出题就停，「交卷」不点", async () => {
  const env = await setupPanel();
  const { ai, ext, panel, teardown } = env;
  try {
    await serveKsbExam(ext.context);
    ai.setAnswers(KSB_ANSWERS);
    const { page, tabId } = await openKsb(env, "ending=submit");

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "考试宝同构页的流程");
    await waitPanelLog(panel, "新页面没有出现题目，已停止", "翻到只有交卷的一页");
    await waitPanelLog(panel, SUMMARY_ALL_ANSWERED, "三页答完的结束汇报");

    equal(await readKsb(page), KSB_SUBMIT_PAGE, "三道题各点中一个选项，「下一题」点了三回，「交卷」一下没点");
    equal(
      kinds(ai.requests),
      ["answer", "answer", "answer", "analyze", "analyze"],
      "答题走了三次模型；只有交卷的那页扫不出题，回头问了两回模型分析都没结果",
    );
    equal(await readSession(panel, tabId), null, "流程结束后续答记录清掉了");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 等页面变化时不认 isRunning 和运行号（暂停以后页面一变还接着扫描、答题）；
//   - 暂停时不清续答记录。
test("自动翻页 9：等页面变化的时候按开始 / 暂停键：停下，记录清掉；之后页面再变也不扫不答", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_1, ANSWER_PAGE_2]);
    const { page, tabId } = await openFlow(env, "stuck=1");

    await scanThenStart(page);
    await waitPanelLog(panel, "已点击「下一题」，进入第 2 题", "点了下一题");
    await page.keyboard.press(TOGGLE_KEY);
    await waitRunIdle(panel, tabId, "暂停");
    equal(await readSession(panel, tabId), null, "暂停后续答记录被清掉");
    equal(await readPanel(panel), PANEL_1_OF_1_IDLE, "面板回到未运行");

    // 8 秒还没到，页面才慢吞吞地换了题干：不该有任何反应
    await page.evaluate(() => {
      document.getElementById("q-stem").textContent = "2. 1 + 2 等于几？";
    });
    await page.waitForTimeout(NOTHING_HAPPENS_MS);

    equal(await readFlow(page), STOPPED_AFTER_PAUSE, "题干换了，但第 2 题的选项一个没点；「下一题」只有暂停前那一回");
    equal(await readContentStatus(panel, tabId), ONE_ANSWERED_IDLE, "暂停之后一直不在运行");
    equal(kinds(ai.requests), ["analyze", "answer"], "暂停之后没有再扫描、没有再答题");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 点「下一题」之前不核对页面是不是已经自己翻过去了（这种页面会被当成「没有按钮」直接结束）；
//   - 把这种页面判成「答案没填到页面上」（答过的旧选项元素已经不在文档里了）。
test("自动翻页 10：选完自动跳题的页面：不点按钮也接着答下一题，直到最后一题", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(THREE_ANSWERS);
    const { page, tabId } = await openFlow(env, "auto=1");

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "选完自动跳题");
    await waitPanelLog(panel, SUMMARY_ALL_ANSWERED, "三题答完的结束汇报");

    equal(await readFlow(page), FINISHED_3_PAGES_NO_BUTTON, "三题都答上了；这一页没有「下一题」，一下都没点，「交卷」也没点");
    equal(await countPanelLog(panel, "已点击「下一题」"), 0, "没有点过「下一题」");
    equal(
      [await countPanelLog(panel, "已进入第 2 题"), await countPanelLog(panel, "已进入第 3 题")],
      [1, 1],
      "页面自己跳过去两次，每次都认出来了",
    );
    equal(kinds(ai.requests), ["analyze", "answer", "analyze", "answer", "analyze", "answer"], "三道题各扫一次、答一次");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 的页面指纹把藏在 DOM 里（display: none）的题也算进去：三道题都在 DOM 里，指纹一直不变，翻页会被判成「页面没有变化」；
//   - 翻页后不重新扫描（只换 .show 时，旧的选项元素其实还连在文档里）。
test("自动翻页 11：所有题都在 DOM 里、靠显隐切换的页面：能认出翻页，重新扫描接着答", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT_SHOWN);
    ai.setAnswers(THREE_ANSWERS);
    const { page, tabId } = await openFlow(env, "all=1");

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "靠显隐切换");
    await waitPanelLog(panel, SUMMARY_ALL_ANSWERED, "三题答完的结束汇报");

    equal(await readFlow(page), FINISHED_3_PAGES, "停在第 3 题、答的是 D；「下一题」点了两回，「交卷」没点");
    equal(
      kinds(ai.requests),
      ["analyze", "answer", "analyze", "answer", "analyze", "answer"],
      "每显示一道新题都重新扫描一次",
    );
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 的等页面变化只比指纹：题一字不差时指纹相同，会被判成「页面没有变化」（8 秒后停），而不是「和上一题相同」；
//   - 翻页后不去重（S4），照样扫描、答题；
//   - 停下时没把续答记录清掉。
test("自动翻页 12：翻过去的题目和上一题一字不差：停下，不答，说明原因", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_1, ANSWER_PAGE_2]);
    const { page, tabId } = await openFlow(env, "repeat=1");

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "题目和上一题一样");
    await waitPanelLog(panel, "翻页后的题目和上一题相同，已停止", "和上一题相同的说明");

    equal(await readFlow(page), REPEATED_QUESTION_UNTOUCHED, "翻过去了，但这一页的选项一个没点；「下一题」只有之前那一回");
    equal(await countPanelLog(panel, "已进入第 2 题"), 0, "没有当成「已进入第 2 题」");
    equal(kinds(ai.requests), ["analyze", "answer", "analyze"], "重新扫描了一次，但没有答题");
    equal(await readSession(panel, tabId), null, "停下后续答记录清掉了");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 的 autoFlow.seen 只记上一页（S4：和之前任何一页相同都要停），翻回到更早答过的题时照样答。
test("自动翻页 13：翻过去的题目和更早答过的一样：停下，不答，说明原因", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(THREE_ANSWERS);
    const { page, tabId } = await openFlow(env, "repeat=earlier");

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "题目和之前答过的一样");
    await waitPanelLog(panel, "翻页后的题目和之前答过的一样，已停止", "和之前答过的一样的说明");

    equal(await readFlow(page), REPEATED_EARLIER_UNTOUCHED, "第 3 页的题目和第 1 题一字不差：停下，一个选项没点；「下一题」两回，「交卷」没点");
    equal(await countPanelLog(panel, "已进入第 3 题"), 0, "没有当成「进入第 3 题」（「已点击…进入第 3 题」是点之前打的，不算）");
    equal(kinds(ai.requests), ["analyze", "answer", "analyze", "answer", "analyze"], "前两题各扫一次答一次，第 3 页只扫描、没有答题");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 把「题目里的文字变了」当成页面自己翻过去了（pageMovedOnSinceAnswer 只看了文本，没看选项元素还在不在）。
test("自动翻页 14：选完后页面在题目里插入解析文字：不误判成跳题，照常点「下一题」", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(THREE_ANSWERS);
    const { page, tabId } = await openFlow(env, "explain=1");

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "插解析的页面");
    await waitPanelLog(panel, SUMMARY_ALL_ANSWERED, "三题答完的结束汇报");

    equal(await page.evaluate(() => document.querySelectorAll(".explain").length), 1, "前提：选完以后题目里确实插进了解析文字");
    equal(await readFlow(page), FINISHED_3_PAGES, "照常点了两次「下一题」，停在第 3 题；「交卷」没点");
    equal(await countPanelLog(panel, "已点击「下一题」"), 2, "两次翻页都是点出来的，没有被当成页面自己跳的");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 翻页之前不核对答案有没有真的填到页面上（S2），选项没勾上也照样翻页；
//   - 核对不过的题还算「已答」，或者停住时把 autoFlow 清掉了（点「开始」后这一题被跳过，翻不了页）。
test("自动翻页 15：有题目的答案没填到页面上：停在这一页、不翻页；处理好以后点「开始」能接着翻", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_1]);
    // 这一页上选项 B 怎么点都勾不上
    const { page, tabId } = await openFlow(env, "block=1");

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "答案没填上");
    await waitPanelLog(panel, "有题目的答案没有填到页面上，停在这一页，不翻页", "核对不过的说明");

    equal(await readFlow(page), STOPPED_AT_1_UNTOUCHED, "选项没勾上，「下一题」「交卷」都没点");
    equal(await readContentStatus(panel, tabId), ONE_UNANSWERED_IDLE, "核对不过的题不算答上；停住后不在运行");
    equal(await readSession(panel, tabId), null, "停住没有落下续答记录");

    // 页面恢复正常后点面板上的「开始」：这一题重新答，答上以后接着翻
    await page.evaluate(() => window.__unblock());
    ai.setAnswers(THREE_ANSWERS);
    await panel.click("#startBtn");
    await waitRunEnded(panel, tabId, "点开始以后");
    await waitPanelLog(panel, SUMMARY_ALL_ANSWERED, "接着翻完三页的结束汇报");

    equal(await readFlow(page), FINISHED_3_PAGES, "第 1 题重新答上了，接着翻到第 3 题；「下一题」两回，「交卷」没点");
    equal(
      kinds(ai.requests),
      ["analyze", "answer", "answer", "analyze", "answer", "analyze", "answer"],
      "续跑时这一页不重新扫描（第 1 个 answer 是没填上的那次），第 2、3 页各扫一次",
    );
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 的 goToNextPage 在没有「下一题」的页面上也等满 2 秒（多题页答完多等 2 秒才结束）；
//   - 多题页答完也打「没有找到可点的下一题」或结束汇报（流程和日志必须和以前一样）。
// multi.html 上没有交卷按钮，「交卷 0 次」不适用。旧代码本来也是绿的：防回归。
test("自动翻页 16：多题页答完后页面上没有「下一题」按钮：流程和以前一样，不留空等", async () => {
  const env = await setupPanel();
  const { ai, ext, panel, server, teardown } = env;
  try {
    ai.setAnalyze(MULTI_ANALYZE_RESULT);
    ai.setAnswers(MULTI_ANSWERS);
    const page = await openFixturePage(ext.context, `${server.url}/multi.html`);
    const tabId = await findTabId(panel, "multi.html");
    ok(Number.isInteger(tabId), "前提：找到了多题页的标签页 id");
    await waitContentReady(panel, tabId);

    await scanThenStart(page);
    await waitFor(async () => ai.requests.filter((request) => request.kind === "answer").length === 4, {
      timeout: 45000,
      label: "四个答题请求都到了",
    });
    const fourthAnswerAt = Date.now();
    await waitRunIdle(panel, tabId, "多题页");
    const elapsed = Date.now() - fourthAnswerAt;

    ok(elapsed < 1900, `最后一个答题请求之后不到 1.9 秒流程就结束了（实测 ${elapsed} 毫秒；页面上从一开始就没有「下一题」）`);
    equal(await countPanelLog(panel, NO_NEXT_BUTTON_LOG), 0, "多题页不打「没有找到可点的下一题」");
    equal(await countPanelLog(panel, "自动翻页结束"), 0, "多题页不打结束汇报");
    equal(kinds(ai.requests), ["analyze", "answer", "answer", "answer", "answer"], "扫描一次、答题四次，没有多余的请求");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 找「下一题」时不看模板的 navigation.nextSelector / nextLabels，或者把范围里的「上一题」当成目标；
//   - 没有 input 的选项答完以后核对不了（optionSelectedClass 没用上）；
//   - 最后一题「下一题」带原生 disabled 时还去点；
//   - 流程走模板扫描时还去问模型分析。
test("自动翻页 17：考试宝同构页端到端：模板扫描、每页点中正确选项、翻到最后一题正常结束，全程不点交卷", async () => {
  const env = await setupPanel();
  const { ai, ext, panel, teardown } = env;
  try {
    await serveKsbExam(ext.context);
    ai.setAnswers(KSB_ANSWERS);
    const { page, tabId } = await openKsb(env);

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "考试宝同构页的流程");
    await waitPanelLog(panel, NO_NEXT_BUTTON_LOG, "最后一题的「下一题」置灰");
    await waitPanelLog(panel, SUMMARY_ALL_ANSWERED, "三页答完的结束汇报");

    equal(await readKsb(page), KSB_DONE, "三道题各点中一个选项，「下一题」两回，「上一题」「交卷」都没点，停在第 3 题");
    const log = await readPanelLog(panel);
    equal(
      [
        log.filter((line) => line.includes("已点击「下一题」，进入第 2 题")).length,
        log.filter((line) => line.includes("已进入第 2 题")).length,
        log.filter((line) => line.includes("已点击「下一题」，进入第 3 题")).length,
        log.filter((line) => line.includes("已进入第 3 题")).length,
      ],
      [1, 1, 1, 1],
      "两次翻页都有「已点击」和「已进入」",
    );
    equal(kinds(ai.requests), ["answer", "answer", "answer"], "扫描走的是内置模板：模型只收到答题请求");
    equal(await readContentStatus(panel, tabId), ONE_ANSWERED_IDLE, "流程结束后不在运行");
    equal(await readSession(panel, tabId), null, "页内翻页，流程结束后没有续答记录");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 的 clickElement 对没有 input 的选项不看模板的 optionSelectedClass：事先选好的又点了一遍。
test("自动翻页 18：考试宝同构页：事先已经选好的选项，答案也是它时不再点", async () => {
  const env = await setupPanel();
  const { ai, ext, panel, teardown } = env;
  try {
    await serveKsbExam(ext.context);
    ai.setAnswers([
      { type: "single", answer: "A", explanation: "事先选好的就是 A" },
      KSB_ANSWERS[1],
      KSB_ANSWERS[2],
    ]);
    const { page, tabId } = await openKsb(env, "pre=1");

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "事先选好的页面");
    await waitPanelLog(panel, SUMMARY_ALL_ANSWERED, "三页答完的结束汇报");

    equal(await readKsb(page), KSB_PRE_DONE, "第 1 题事先选好的 A 没有再点；后两题各点中一个选项；「交卷」没点");
    equal(kinds(ai.requests), ["answer", "answer", "answer"], "三道题各问了一次模型（答案和已选的一样也照常问）");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 的 resumeAutoSession 接手时不先占住「运行中」（等题目的这段时间面板上的暂停点不动，
//     题目出来后照常扫描、答题）；
//   - 续答被打断后没有把「运行中」复位，面板一直停在「暂停答题」。
test("自动翻页 19：接手续答时还在等题目出现：这时在面板上点「暂停」能打断，题目出来后也不扫不答", async () => {
  const env = await setupPanel();
  const { ai, panel, server, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_2, ANSWER_PAGE_3]);
    // 题目要 4 秒后才渲染
    const { page, tabId } = await openFlow(env, "start=2&delay=4000");
    await writeSession(panel, tabId, {
      tabId,
      origin: server.url,
      page: 2,
      unansweredPages: [],
      previousFingerprint: "第 1 题（1 + 1 等于几？）的指纹",
      clickedAt: Date.now(),
      expiresAt: Date.now() + 20000,
    });
    await page.goto(`${server.url}/next.html?start=2&delay=4000`);
    await waitPanelLog(panel, "已进入第 2 题，继续自动答题", "接手的日志");

    // 趁还在等题目，在面板上点暂停
    await panel.click("#startBtn");
    await waitFor(async () => !(await readContentStatus(panel, tabId)).isRunning, { label: "面板点暂停之后不在运行" });
    await waitFor(async () => page.evaluate(() => Boolean(document.querySelector("section.question"))), {
      timeout: 15000,
      label: "题目渲染出来了",
    });
    await page.waitForTimeout(NOTHING_HAPPENS_MS);

    equal(ai.requests, [], "暂停之后题目出来了也没有扫描、没有答题");
    equal(await readFlow(page), STOPPED_AT_2_UNTOUCHED, "第 2 题原样没动");
    equal(await readContentStatus(panel, tabId), NOTHING_SCANNED_IDLE, "内容脚本：没扫到题、不在运行");
    equal(await readPanel(panel), PANEL_NOTHING_IDLE, "面板回到未运行");
    equal(await readSession(panel, tabId), null, "这份记录接手的时候就删掉了");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 的 initAutoNext 启动时不管有没有续答记录都去问 getTabId（普通页面也会唤醒后台）；
//   - 判断「有没有自己的记录」时不看过期时间，或者翻页前写记录时没有补问标签页 id。
test("自动翻页 20：普通页面启动时不问后台要标签页 id；存储里有自己没过期的续答记录时才问", async () => {
  const env = await setupPanel();
  const { ai, panel, server, teardown } = env;
  try {
    // 面板先于测试页打开：要靠它数内容脚本发给后台的 getTabId
    await watchTabIdAsks(panel);
    // 存储里一条续答记录都没有的普通页面：不问
    let { page, tabId } = await openFlow(env);
    await page.waitForTimeout(1000);
    equal(await readTabIdAsks(panel), 0, "存储里没有续答记录的普通页面：没有问 getTabId");

    // 别的标签页留下的、早就过期的记录：也不该让任何页面去问
    await writeSession(panel, 999999, {
      tabId: 999999,
      origin: "https://old.example.com",
      page: 2,
      unansweredPages: [],
      previousFingerprint: "",
      clickedAt: 1,
      expiresAt: 2,
    });
    await reloadFlow(env, page, tabId);
    await page.waitForTimeout(1000);
    equal(await readTabIdAsks(panel), 0, "只有过期的记录：重新加载的普通页面没有问 getTabId");

    // 给这个标签页写一条没过期的记录，同一个标签页再打开一次：这次要问，而且接得上
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_2, ANSWER_PAGE_3]);
    await writeSession(panel, tabId, {
      tabId,
      origin: server.url,
      page: 2,
      unansweredPages: [],
      previousFingerprint: "第 1 题（1 + 1 等于几？）的指纹",
      clickedAt: Date.now(),
      expiresAt: Date.now() + 20000,
    });
    await reloadFlow(env, page, tabId, "start=2");
    await waitPanelLog(panel, "已进入第 2 题，继续自动答题", "接手的日志");
    await waitRunEnded(panel, tabId, "接手后的流程");
    // 手写的记录没带已答题数：接手以后只数到第 2、3 题这两道
    await waitPanelLog(panel, "自动翻页结束：共 3 页，答上 2 题，未答 0 题", "答完第 2、3 题的结束汇报");

    equal(await readTabIdAsks(panel), 1, "有自己的记录的页面问过一次 getTabId（前两次加载没问，接手时问的）");
    equal(await readFlow(page), FINISHED_FROM_PAGE_2, "接上以后答了第 2 题、翻到第 3 题答完；「下一题」一回，「交卷」没点");
    equal(kinds(ai.requests), ["analyze", "answer", "analyze", "answer"], "第 2、3 页各扫一次、答一次");
    equal(await readSession(panel, tabId), null, "流程结束后记录清掉了");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 的 runScan 匹配模板之前不等模板系统初始化（最多等 2 秒）：整页跳转过来的那一下模板还没加载，
//     明明有内置模板也回头去问模型分析。
test("自动翻页 21：整页跳转过来接手续答时模板还没加载完：先等模板就绪，照常走模板扫描，不去问模型分析", async () => {
  const env = await setupPanel();
  const { ai, ext, panel, teardown } = env;
  try {
    // 内置模板文件慢慢到（1.5 秒）：新页面的脚本启动时模板还没就绪
    await ext.context.route("**/templates/kaoshibao.json", async (route) => {
      await new Promise((resolve) => setTimeout(resolve, 1500));
      await route.continue();
    });
    await serveKsbExam(ext.context);
    ai.setAnswers(KSB_ANSWERS.slice(1));
    // 标签页先开在一个普通页上占着位（这个页的脚本启动时存储里还没有记录，不会接手），写好记录再整页跳到考试宝同构页：
    // 这份新文档的脚本启动时模板还没加载完（上面的 1.5 秒）
    const page = await openFixturePage(ext.context, `${env.server.url}/one.html?p=1`);
    const tabId = await findTabId(panel, "one.html");
    ok(Number.isInteger(tabId), "前提：找到了测试页的标签页 id");
    await waitContentReady(panel, tabId);
    await writeSession(panel, tabId, {
      tabId,
      origin: "https://s.kaoshibao.com",
      page: 2,
      unansweredPages: [],
      previousFingerprint: "第 1 题的指纹",
      clickedAt: Date.now(),
      expiresAt: Date.now() + 20000,
    });
    // 跳过去的是接着上一次位置的那一页（第 2 题）：和真实翻页一样，页面对得上记录里的页号
    await page.goto(`${KSB_EXAM_URL}&start=2`);
    await waitPanelLog(panel, "已进入第 2 题，继续自动答题", "接手的日志");
    equal(await countPanelLog(panel, "已进入第 2 题，继续自动答题"), 1, "接手的日志只有一条：是跳过去以后的那份文档接的手");
    await waitRunEnded(panel, tabId, "接手后的流程");

    equal(await readKsb(page), KSB_RESUMED_DONE, "接手后答了第 2 题（B）、翻到第 3 题答了 A；「交卷」没点");
    equal(kinds(ai.requests), ["answer", "answer"], "扫描走的是内置模板：模型只收到两个答题请求，没有分析请求");
    equal(await countPanelLog(panel, "AI分析"), 0, "没有回头去问模型分析");
    equal(await readSession(panel, tabId), null, "流程结束后记录清掉了");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 把「没拿到答案」当成出错停住（应该记成没答上、照样翻页）；
//   - 结束汇报不打，或者汇报里没有没答上的页号；
//   - 没答上的题翻页后又算进「答上」。
test("自动翻页 22：有一题没拿到答案：记成没答上，照样翻页，结束汇报里带着没答上的页号", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([{ type: "single", answer: "", explanation: "" }, ANSWER_PAGE_2, ANSWER_PAGE_3]);
    const { page, tabId } = await openFlow(env);

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "第一题没答案");
    await waitPanelLog(panel, "自动翻页结束：共 3 页，答上 2 题，未答 1 题（第 1 页）", "带着没答上页号的结束汇报");

    equal(await readFlow(page), FINISHED_3_PAGES, "第 1 题没答上不影响往下翻：第 2、3 题答完；「下一题」两回，「交卷」没点");
    equal(kinds(ai.requests), ["analyze", "answer", "analyze", "answer", "analyze", "answer"], "三页各扫一次、各问了一次答案");
    equal(await readSession(panel, tabId), null, "流程结束后记录清掉了");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 的 waitForQuestions 把页面上任意一个文本框（搜索框、登录框）都当成「题目出现了」：
//     题目还没渲染就开扫，扫出来的是选不中的空壳，答不到页面上，而记录接手的时候已经删了。
test("自动翻页 23：页面顶上有个搜索框、题目 2 秒后才渲染：接手续答时等题目渲染出来再扫描，并且答上", async () => {
  const env = await setupPanel();
  const { ai, panel, server, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers([ANSWER_PAGE_2, ANSWER_PAGE_3]);
    // 搜索框一打开就在；题目要 2 秒后才渲染
    const { page, tabId } = await openFlow(env, "start=2&delay=2000&search=1");
    await writeSession(panel, tabId, {
      tabId,
      origin: server.url,
      page: 2,
      unansweredPages: [],
      previousFingerprint: "第 1 题（1 + 1 等于几？）的指纹",
      clickedAt: Date.now(),
      expiresAt: Date.now() + 20000,
    });
    await reloadFlow(env, page, tabId, "start=2&delay=2000&search=1");
    await waitPanelLog(panel, "已进入第 2 题，继续自动答题", "接手的日志");
    await waitRunEnded(panel, tabId, "接手后的流程");
    // 手写的记录里没有「已答几题」，所以从第 2 题接手以后只数到 2 题
    await waitPanelLog(panel, "自动翻页结束：共 3 页，答上 2 题，未答 0 题", "答完第 2、3 题的结束汇报");

    equal(await readFlow(page), FINISHED_FROM_PAGE_2, "题目渲染出来以后才扫描：第 2 题的 C 真的勾上了，接着答完第 3 题；「交卷」没点");
    equal(kinds(ai.requests), ["analyze", "answer", "analyze", "answer"], "第 2、3 页各扫一次、答一次，没有扫空的那一次");
    equal(await countPanelLog(panel, "后没找到题目"), 0, "没有因为扫不到题而停下");
    equal(await readContentStatus(panel, tabId), ONE_ANSWERED_IDLE, "流程结束后不在运行");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 在答题请求回来之后直接拿自动流程的状态计数（暂停的时候它已经清空）：
//     「Cannot read properties of null」，这一题被记成处理失败，也不打「已完成」。
test("自动翻页 24：答题请求还在路上的时候按了暂停：答案回来照样填到页面上，不出错、不记成出错", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    // 答案 2.5 秒后才回：按暂停的时候它正在路上
    ai.setAnswers([{ ...ANSWER_PAGE_1, delayMs: 2500 }]);
    const { page, tabId } = await openFlow(env);

    await scanThenStart(page);
    await waitFor(() => kinds(ai.requests).includes("answer"), { label: "答题请求已经发出" });
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(async () => (await readContentStatus(panel, tabId)).isRunning === false, {
      label: "按了暂停以后不在答题中",
    });
    await waitPanelLog(panel, "第 1 题已完成", "路上的答案回来了");

    equal(await countPanelLog(panel, "处理失败"), 0, "没有把这一题记成处理失败");
    equal(await readFlow(page), STOPPED_AT_1_ANSWERED_B, "答案回来照样填到页面上；「下一题」「交卷」都没点");
    equal(await readPanel(panel), PANEL_1_OF_1_IDLE, "面板回到未运行");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 的 goToNextPage 里，问完后台标签页 id 就直接落盘续答记录，中间不再看运行号：
//     第一次翻页时正好按了暂停，记录照样写进去，之后 20 秒内刷新页面会被接手。
test("自动翻页 25：第一次翻页、还在问后台标签页 id 的时候按了暂停：不落盘续答记录，也不点「下一题」", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(THREE_ANSWERS);
    const { page, tabId } = await openFlow(env);

    // 内容脚本问标签页 id 的那一条消息：一发出就告诉页面，并且拖慢 1.5 秒才真的发出去。
    // 这样「按暂停」能稳稳落在这段等待里
    await panel.evaluate(async (targetTabId) => {
      await chrome.scripting.executeScript({
        target: { tabId: targetTabId },
        world: "ISOLATED",
        func: () => {
          const send = chrome.runtime.sendMessage.bind(chrome.runtime);
          chrome.runtime.sendMessage = (message, ...rest) => {
            if (!message || message.action !== "getTabId") return send(message, ...rest);
            document.dispatchEvent(new CustomEvent("aaa-tab-id-asked"));
            setTimeout(() => send(message, ...rest), 1500);
            return undefined;
          };
        },
      });
    }, tabId);
    await page.evaluate(() => {
      window.__tabIdAsked = false;
      document.addEventListener("aaa-tab-id-asked", () => {
        window.__tabIdAsked = true;
      });
    });

    await scanThenStart(page);
    await waitFor(() => page.evaluate(() => window.__tabIdAsked === true), { label: "翻页之前开始问标签页 id" });
    await page.keyboard.press(TOGGLE_KEY);
    await waitFor(async () => (await readContentStatus(panel, tabId)).isRunning === false, {
      label: "按了暂停以后不在答题中",
    });
    // 等那条慢消息回来、流程走到落盘那一步
    await page.waitForTimeout(2500);

    equal(await readSession(panel, tabId), null, "暂停之后没有留下续答记录");
    equal(await countPanelLog(panel, "已点击「下一题」"), 0, "没有点「下一题」");
    equal(await readFlow(page), STOPPED_AT_1_ANSWERED_B, "第 1 题答上了；「下一题」「交卷」都没点");
    equal(await readPanel(panel), PANEL_1_OF_1_IDLE, "面板回到未运行");
  } finally {
    await teardown();
  }
});

// ---------------------------------------------------------------------------
// 审查修复追加的用例（R14、R16）。只追加，上面已有的用例一行不动
// ---------------------------------------------------------------------------

/** 考试宝同构页 nonav=N 那一页，题目区域之外底栏的「下一步」被点了几次 */
function readStrayClicks(page) {
  return page.evaluate(() => window.__strayClicks);
}

// nonav=2：第 1 题照常翻到第 2 题；第 2 题答 B，这一页没有「上一题 / 下一题」那一块
const KSB_NONAV_DONE = {
  page: 2,
  selected: ["B"],
  nextClicks: 1,
  prevClicks: 0,
  submitClicks: 0,
  optionClicks: [
    { page: 1, letter: "B" },
    { page: 2, letter: "B" },
  ],
};

// 会失败的生产代码改动：
//   - content.js 的 findNextButton 在模板的 nextSelector 合法、这一页却一个元素都没匹配到时，
//     回落到全页通用查找，把页面别处的「下一步」当成「下一题」点了（R14）。
test("自动翻页 26：考试宝同构页这一页整块没有导航：不回落到全页去找，底栏的「下一步」不点，答完这一题正常结束", async () => {
  const env = await setupPanel();
  const { ai, ext, panel, teardown } = env;
  try {
    await serveKsbExam(ext.context);
    ai.setAnswers(KSB_ANSWERS);
    const { page, tabId } = await openKsb(env, "nonav=2");

    await scanThenStart(page);
    await waitRunEnded(panel, tabId, "第 2 题没有导航块的考试宝同构页");

    equal(await readKsb(page), KSB_NONAV_DONE, "第 1 题翻到了第 2 题，两题各点中一个选项；停在第 2 题，「交卷」没点");
    equal(await readStrayClicks(page), 0, "底栏那个「下一步」一下都没点");
    await waitPanelLog(panel, "自动翻页结束：共 2 页，答上 2 题，未答 0 题", "两页答完的结束汇报");
    equal(await countPanelLog(panel, NO_NEXT_BUTTON_LOG), 1, "打了一条「没有找到可点的「下一题」按钮」");
    equal(await countPanelLog(panel, "点击「下一题」后页面没有变化"), 0, "没有去点别处的按钮，也就没有「页面没有变化」的停下说明");
    equal(kinds(ai.requests), ["answer", "answer"], "扫描走的是内置模板：模型只收到两次答题请求");
  } finally {
    await teardown();
  }
});

// R16：这三个变体的「下一题」都自带「提交」字样。文案归一之后它们都能成为候选
// （count 那个去掉了末尾的计数；split 那个「下一题」是单独一段文字），
// 唯一挡住它们的是 findNextButton 里对「交卷 / 提交 / 完成 / 确定」的拦截
const FORBID_VARIANTS = [
  ["forbid=small", "小字里带「提交」"],
  ["forbid=count", "文字后面带计数、小字里带「提交」"],
  ["forbid=split", "「提交」拆成两段、中间夹空白"],
];

// 会失败的生产代码改动：
//   - content.js 的 findNextButton 里去掉对「交卷 / 提交 / 完成 / 确定」的拦截：
//     带「提交」字样的「下一题」被当成候选点了。
//   - isForbiddenControl 判断之前不去掉文字里的空白：「提 交」这种拆开的写法匹配不上禁点词（只有 split 变体能抓到）。
test("自动翻页 27：「下一题」里带着「提交」字样（小字、计数、拆开带空白三种）：不点它，答完这一题正常结束", async () => {
  const env = await setupPanel();
  const { ai, panel, teardown } = env;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    let page = null;
    let tabId = null;
    for (const [query, label] of FORBID_VARIANTS) {
      ai.setAnswers([ANSWER_PAGE_1, ANSWER_PAGE_2]);
      if (page) {
        await reloadFlow(env, page, tabId, query);
      } else {
        ({ page, tabId } = await openFlow(env, query));
      }
      const noButtonBefore = await countPanelLog(panel, NO_NEXT_BUTTON_LOG);

      await scanThenStart(page);
      await waitRunEnded(panel, tabId, label);

      equal(await readFlow(page), STOPPED_AT_1_ANSWERED_B, `${label}：答完停在第 1 题，带「提交」字样的「下一题」一下没点，「交卷」也没点`);
      equal(await countPanelLog(panel, "进入第 2 题"), 0, `${label}：没有翻页`);
      equal(await countPanelLog(panel, NO_NEXT_BUTTON_LOG), noButtonBefore, `${label}：单页全答上，不打「没有找到可点的下一题」`);
      equal(await readPanel(panel), PANEL_1_OF_1_IDLE, `${label}：面板回到未运行`);
    }
  } finally {
    await teardown();
  }
});
