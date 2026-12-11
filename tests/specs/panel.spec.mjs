// A1 面板扫描只识别不答题、点「开始自动答题」才答；A6 面板重开；A7 暂停。共用 tests/fixtures/multi.html。
import { test, waitFor } from "../lib/harness.mjs";
import { equal, ok } from "../lib/assert.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { questionOf, startMockAi } from "../lib/mock-ai.mjs";
import { startStaticServer } from "../lib/static-server.mjs";

const MODEL_NAME = "回归模型";
const API_KEY = "test-key-local";
const MODEL_ID = "mock-model-v1";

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
// 前两题答完、后两题还没动
const STATE_FIRST_TWO_ANSWERED = { checked: STATE_ALL_ANSWERED.checked, q3: "", q4: "" };
// 四道题都没答：页面和答题前一模一样
const STATE_NOTHING_ANSWERED = { checked: OPTION_IDS.map((id) => [id, false]), q3: "", q4: "" };

// 只点「扫描」：识别一次，不发任何答题请求
const ONLY_ANALYZED = ["analyze"];

const PANEL_READY = { questionCount: "4", answeredCount: "4", startButtonText: "开始自动答题" };
const PANEL_PAUSED = { questionCount: "4", answeredCount: "2", startButtonText: "暂停答题" };
const PANEL_STOPPED_AT_TWO = { questionCount: "4", answeredCount: "2", startButtonText: "开始自动答题" };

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

/** 面板刚打开时要先向内容脚本问一次状态，等它把已答数写出来再读 */
async function waitPanelCount(panel, answered) {
  await panel.waitForFunction(
    (expected) => document.getElementById("answeredCount").textContent.trim() === expected,
    answered,
    { timeout: 45000 },
  );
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
function readPanelLog(panel) {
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

function answerRequests(ai) {
  return ai.requests.filter((request) => request.kind === "answer");
}

function assertEveryRequestUsedCustomModel(ai) {
  for (const request of ai.requests) {
    equal(request.model, MODEL_ID, `请求（${request.kind}）用的 model 应该是自定义模型的`);
    equal(request.auth, `Bearer ${API_KEY}`, `请求（${request.kind}）带的密钥应该是自定义密钥`);
  }
}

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

// A1 面板的「扫描」只识别不答题，点「开始自动答题」才开始答。
// 会让它失败的生产代码改动：
//   - popup.js 的扫描回话里又去点「开始自动答题」（或再发一条 start）：只点扫描时页面就被填上，模拟 AI 多收到答题请求；
//   - content.js 的 handleScan / scanExclusively 扫到题后自己接着 startAnswering：同上；
//   - 扫描回话里不把「开始自动答题」点亮：点开始时按钮还是灰的，点不动；
//   - 扫描回话里不更新题数，或者把已答数写成别的数：只点扫描以后面板上的数字不对；
//   - 点「开始自动答题」时又重新扫描一遍：多出一条分析请求，请求序列对不上；
//   - 点「开始自动答题」没有真的开始：等不到答完。
test("A1 面板扫描只识别不答题：扫到 4 题、0 个答题请求、页面一道没动；点「开始自动答题」后 4 题全部填对", async () => {
  const { ai, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);

    // 只点「扫描」：只识别，不答题
    await scanFromPanel(panel);

    equal(ai.requests.map((request) => request.kind), ONLY_ANALYZED, "只点扫描时模拟 AI 收到的请求：只有一次分析，没有答题请求");
    equal(
      await readPanel(panel),
      { questionCount: "4", answeredCount: "0", startButtonText: "开始自动答题" },
      "只点扫描以后面板上的题数、已答数、按钮",
    );
    equal(await readPageState(page), STATE_NOTHING_ANSWERED, "只点扫描以后页面上的作答状态：一道没动");

    const logAfterScan = await readPanelLog(panel);
    ok(logAfterScan.includes("扫描完成: 4 题"), `面板日志里有「扫描完成: 4 题」（实际：${JSON.stringify(logAfterScan)}）`);
    // 旧的「扫到题就自动答」会在日志里写「检测到题目，自动开始答题」；真点了开始写的是「🚀 开始自动答题」
    equal(
      logAfterScan.filter((text) => text.includes("自动开始") || text.includes("🚀 开始自动答题")),
      [],
      "只点扫描时，面板日志里没有自动开始答题的行",
    );

    // 点「开始自动答题」才真的开始答
    await panel.click("#startBtn");
    await waitPanelFinished(panel, "4");

    equal(await readPageState(page), STATE_ALL_ANSWERED, "答完以后 8 个选项的勾选状态和两个填空");

    equal(ai.requests.map((request) => request.kind), ["analyze", "answer", "answer", "answer", "answer"], "模拟 AI 收到的请求");
    assertEveryRequestUsedCustomModel(ai);
    equal(
      answerRequests(ai).map(questionOf),
      QUESTION_TEXTS,
      "4 次答题请求问的题目顺序",
    );
    equal(await readPanel(panel), PANEL_READY, "面板上的题数、已答数、按钮");

    // 浏览器把内联的 #22c55e 规范化成 rgb(34, 197, 94)，颜色在前
    equal(
      await page.evaluate(() =>
        Array.from(document.querySelectorAll("section.question")).map((section) => [
          section.id,
          section.style.outline,
          section.classList.contains("ai-answer-processing"),
        ]),
      ),
      [
        ["section-q1", "rgb(34, 197, 94) solid 2px", false],
        ["section-q2", "rgb(34, 197, 94) solid 2px", false],
        ["section-q3", "rgb(34, 197, 94) solid 2px", false],
        ["section-q4", "rgb(34, 197, 94) solid 2px", false],
      ],
      "每个 section.question 的绿框",
    );
    equal(await page.locator(".ai-answer-processing").count(), 0, "页面上残留的 ai-answer-processing 元素数");
  } finally {
    await teardown();
  }
});

test("A6 面板重开：答到一半和答完后重开面板，题数、已答数、运行态都和页面一致", async () => {
  const { ai, ext, page, panel, teardown } = await setup();
  let current = panel;
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    // 第 3 题的答案迟迟不回：这段时间里前两题已答，第 3 题在途
    ai.setAnswers([ANSWERS[0], ANSWERS[1], { ...ANSWERS[2], delayMs: 4000 }, ANSWERS[3]]);

    await scanFromPanel(current);
    await current.click("#startBtn");
    await waitFor(() => answerRequests(ai).length === 3, { label: "第 3 个答题请求到达模拟 AI" });

    // 答到一半时重开
    await current.close();
    current = await openPanel(ext.context, ext.extensionId);
    await waitPanelCount(current, "2");
    equal(await readPanel(current), PANEL_PAUSED, "答到一半时重开面板");
    equal(await readPageState(page), STATE_FIRST_TWO_ANSWERED, "同一时刻页面上的作答状态（前两题已答，后两题没动）");

    // 等整轮答题收尾，面板自己收到「完成」，再重开一次
    await waitPanelFinished(current, "4");
    await current.close();
    current = await openPanel(ext.context, ext.extensionId);
    await waitPanelCount(current, "4");
    equal(await readPanel(current), PANEL_READY, "答完后重开面板");
    equal(await readPageState(page), STATE_ALL_ANSWERED, "答完以后页面上的作答状态");
    assertEveryRequestUsedCustomModel(ai);
  } finally {
    await teardown();
  }
});

test("A7 暂停：答到一半点「暂停答题」后不再有新的答题请求，已答数不再涨", async () => {
  const { ai, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    // 第 2 题的答案迟迟不回，趁它在途的时候点暂停
    ai.setAnswers([ANSWERS[0], { ...ANSWERS[1], delayMs: 2500 }, ANSWERS[2], ANSWERS[3]]);

    await scanFromPanel(panel);
    await panel.click("#startBtn");
    await waitFor(() => answerRequests(ai).length === 2, { label: "第 2 个答题请求到达模拟 AI" });
    equal(
      await readPanel(panel),
      { questionCount: "4", answeredCount: "1", startButtonText: "暂停答题" },
      "点暂停之前的面板",
    );
    const requestsWhenPaused = answerRequests(ai).length;

    await panel.click("#startBtn");
    // 暂停后，已经在途的那一题会做完（已答数从 1 涨到 2），然后才真的停住
    await waitPanelCount(panel, "2");
    // 再留出足够处理完剩下两题的时间，确认没有任何新动作
    await page.waitForTimeout(2000);

    equal(answerRequests(ai).length, requestsWhenPaused, "点暂停之后模拟 AI 收到的答题请求总数不该再变");
    equal(ai.requests.filter((request) => request.kind === "analyze").length, 1, "分析请求次数");
    equal(await readPageState(page), STATE_FIRST_TWO_ANSWERED, "暂停后的页面：在途的那题答完，后两题没动");
    equal(await readPanel(panel), PANEL_STOPPED_AT_TWO, "暂停后面的题数、已答数、按钮");
  } finally {
    await teardown();
  }
});
