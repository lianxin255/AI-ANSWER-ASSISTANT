// B1–B7 页面标记开关。B1–B4、B6、B7 共用 tests/fixtures/multi.html，B5 共用 tests/fixtures/bank.html。
import { equal } from "../lib/assert.mjs";
import { test, waitFor } from "../lib/harness.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { startMockAi } from "../lib/mock-ai.mjs";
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
// 只有第 3、4 题答上了
const STATE_LAST_TWO_ANSWERED = {
  checked: [
    ["q1-a", false],
    ["q1-b", false],
    ["q1-c", false],
    ["q1-d", false],
    ["q2-a", false],
    ["q2-b", false],
    ["q2-c", false],
    ["q2-d", false],
  ],
  q3: "巴黎",
  q4: "塞纳河",
};

// 浏览器把内联的 #22c55e 规范化成 rgb(34, 197, 94)
const GREEN_OUTLINE = "rgb(34, 197, 94) solid 2px";
const ALL_GREEN = [
  ["section-q1", GREEN_OUTLINE, "2px", false],
  ["section-q2", GREEN_OUTLINE, "2px", false],
  ["section-q3", GREEN_OUTLINE, "2px", false],
  ["section-q4", GREEN_OUTLINE, "2px", false],
];

// 内容脚本会碰的元素：4 个题目容器、8 个选项、2 个填空。
// 测试页上它们都没有内联样式、没有 data-* 属性（手工核对过）。
const MARKED_IDS = [
  "section-q1",
  "section-q2",
  "section-q3",
  "section-q4",
  "q1-a",
  "q1-b",
  "q1-c",
  "q1-d",
  "q2-a",
  "q2-b",
  "q2-c",
  "q2-d",
  "q3",
  "q4",
];
// [内联 style 字符串, data-* 键]
const UNMARKED = [null, []];

// B4 里没答上的两道题：题目容器和它们的选项
const UNANSWERED_IDS = ["section-q1", "section-q2", "q1-a", "q1-b", "q1-c", "q1-d", "q2-a", "q2-b", "q2-c", "q2-d"];

// 页面上不该留下的东西（数量）
const NO_LEFTOVERS = { processing: 0, highlightStyle: 0, markData: 0 };

async function readPageState(page) {
  return page.evaluate((ids) => ({
    checked: ids.map((id) => [id, document.getElementById(id).checked]),
    q3: document.getElementById("q3").value,
    q4: document.getElementById("q4").value,
  }), OPTION_IDS);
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

/** 这一页第一次点「扫描页面题目」之后等扫描结束。扫描只识别不答题：扫到题，
 *  「开始自动答题」才从灰变亮，而且是内容脚本回话之后才点亮的，所以「开始键可点」就是扫描结束的信号 */
async function waitScanDone(panel) {
  await panel.waitForFunction(() => !document.getElementById("startBtn").disabled, null, { timeout: 20000 });
}

/** 面板日志里含「扫描完成」的条数 */
function countScanDone(panel) {
  return panel.evaluate(
    () =>
      Array.from(document.querySelectorAll("#logContent .log-msg")).filter((item) => item.textContent.includes("扫描完成"))
        .length,
  );
}

/** 这一页之前扫过（开始键本来就亮着）：「开始键可点」说明不了扫描结束，扫描进行中它也一直亮着。
 *  点了扫描要等面板日志多出一条「扫描完成」——那是内容脚本回话之后面板才记的。doneBefore 是点之前数到的条数 */
async function waitScanDoneByLog(panel, doneBefore) {
  await panel.waitForFunction(
    (before) =>
      Array.from(document.querySelectorAll("#logContent .log-msg")).filter((item) => item.textContent.includes("扫描完成"))
        .length > before,
    doneBefore,
    { timeout: 20000 },
  );
}

/** 每个元素的 id、内联 style 字符串（没有就是 null）、data-* 键（排过序） */
function readInlineMarks(page) {
  return page.evaluate(
    (ids) =>
      ids.map((id) => {
        const element = document.getElementById(id);
        return [id, element.getAttribute("style"), Object.keys(element.dataset).sort()];
      }),
    MARKED_IDS,
  );
}

/** 逐个元素断言内联 style 字符串和 data-* 键 */
async function assertInlineMarks(page, expected, label) {
  for (const [id, style, dataKeys] of await readInlineMarks(page)) {
    equal([style, dataKeys], expected, `${label}：${id} 的内联 style 字符串和 data-* 键`);
  }
}

/** 页面上残留的高亮 class、注入的样式、data-* 标记各有几个 */
function readLeftovers(page) {
  return page.evaluate(() => ({
    processing: document.querySelectorAll(".ai-answer-processing").length,
    highlightStyle: document.querySelectorAll("#ai-answer-highlight-style").length,
    markData: document.querySelectorAll(
      "[data-original-outline], [data-original-outline-offset], [data-original-box-shadow], [data-original-position], [data-ai-answer-completed]",
    ).length,
  }));
}

/** 页面上的标记已经全部清掉 */
async function isPageClean(page) {
  const { processing, highlightStyle, markData } = await readLeftovers(page);
  if (processing || highlightStyle || markData) return false;
  return (await readInlineMarks(page)).every(([, style, dataKeys]) => style === null && dataKeys.length === 0);
}

/** 每个 section.question 的 id、绿框、处理中的 class */
function readOutlines(page) {
  return page.evaluate(() =>
    Array.from(document.querySelectorAll("section.question")).map((section) => [
      section.id,
      section.style.outline,
      section.style.outlineOffset,
      section.classList.contains("ai-answer-processing"),
    ]),
  );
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

// 会失败的生产代码改动：content.js 不看开关（关着还照样高亮、打绿框），
// 或者 highlightElement / markAsCompleted 还往 dataset 里写东西。
test("B1 页面标记关掉后答题：答案照常填上，页面上不留任何痕迹", async () => {
  const { ai, ext, page, panel, teardown } = await setup();
  try {
    await setPageMarks(panel, false);
    await assertInlineMarks(page, UNMARKED, "答题前");

    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    await panel.click("#scanBtn");
    await waitScanDone(panel);
    await panel.click("#startBtn");
    await waitPanelFinished(panel, "4");

    equal(await readPageState(page), STATE_ALL_ANSWERED, "关掉的只是标记：8 个选项的勾选状态和两个填空都填对了");
    await assertInlineMarks(page, UNMARKED, "答完以后");
    equal(await readLeftovers(page), NO_LEFTOVERS, "页面上残留的高亮 class、注入的样式、data-* 标记");

    // 面板重开后，开关状态要从存储恢复
    await panel.close();
    const reopened = await openPanel(ext.context, ext.extensionId);
    equal(
      await reopened.locator("#pageMarksToggle").isChecked(),
      false,
      "重开面板后「页面标记」开关还是关的",
    );
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：存储变更后 content.js 不清标记（clearPageMarks 没接上、没还原内联样式、
// 没移除注入的样式），或者打开开关时又把标记补回来。
test("B2 答完后关掉页面标记：已有的绿框立刻清掉；再打开也不会补回来", async () => {
  const { ai, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    await panel.click("#scanBtn");
    await waitScanDone(panel);
    await panel.click("#startBtn");
    await waitPanelFinished(panel, "4");
    equal(await readOutlines(page), ALL_GREEN, "关开关之前：4 道题都有绿框");

    await setPageMarks(panel, false);
    await waitFor(() => isPageClean(page), { timeout: 2000, label: "关掉开关后 2 秒内页面上的标记清干净" });
    await assertInlineMarks(page, UNMARKED, "关掉开关以后");
    equal(await readLeftovers(page), NO_LEFTOVERS, "关掉开关以后页面上残留的东西");

    await setPageMarks(panel, true);
    // 这是否定断言，没有可以等的信号：给内容脚本一小段处理时间再读页面
    await page.waitForTimeout(500);
    await assertInlineMarks(page, UNMARKED, "再打开开关以后");
    equal(await readLeftovers(page), NO_LEFTOVERS, "再打开开关以后页面上残留的东西");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：highlightElement / markAsCompleted 又开始往 dataset 写 data-original-* 或 data-ai-answer-completed。
test("B3 页面标记开着答完题：绿框在，DOM 上不再写 data-*", async () => {
  const { ai, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    await panel.click("#scanBtn");
    await waitScanDone(panel);
    await panel.click("#startBtn");
    await waitPanelFinished(panel, "4");

    equal(await readOutlines(page), ALL_GREEN, "答上的 4 道题都有绿框，没有残留的处理中 class");
    equal(
      await page.evaluate(() =>
        Array.from(document.querySelectorAll("section.question")).map((section) => Object.keys(section.dataset).sort()),
      ),
      [[], [], [], []],
      "4 个题目容器的 data-* 键",
    );
    equal((await readLeftovers(page)).markData, 0, "页面上 data-original-* / data-ai-answer-completed 的数量");
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：答题循环收尾不再区分答没答上（没答上的题也打绿框）。
test("B4 没答上的题不打绿框：AI 请求失败的题和 AI 给了空答案的题，都和答题前一模一样", async () => {
  const { ai, page, panel, teardown } = await setup();
  try {
    ai.setAnalyze(ANALYZE_RESULT);
    // 第 1 题：答题请求失败；第 2 题：模型没给答案；第 3、4 题：正常
    ai.failNextAnswer();
    ai.setAnswers([{ type: "multiple", answer: "", explanation: "模型没有给出答案" }, ANSWERS[2], ANSWERS[3]]);

    await panel.click("#scanBtn");
    await waitScanDone(panel);
    await panel.click("#startBtn");
    await waitPanelFinished(panel, "2");

    equal(
      ai.requests.map((request) => request.kind),
      ["analyze", "answer", "answer", "answer", "answer"],
      "模拟 AI 收到的请求：失败那次没有重试，后面的题没有错位",
    );
    equal(await readPageState(page), STATE_LAST_TWO_ANSWERED, "没答上的两题没动，第 3、4 题填上了");
    equal(
      await readOutlines(page),
      [
        ["section-q1", "", "", false],
        ["section-q2", "", "", false],
        ["section-q3", GREEN_OUTLINE, "2px", false],
        ["section-q4", GREEN_OUTLINE, "2px", false],
      ],
      "没答上的两题没有绿框，答上的两题有",
    );
    for (const [id, style] of await page.evaluate(
      (ids) => ids.map((id) => [id, document.getElementById(id).getAttribute("style")]),
      UNANSWERED_IDS,
    )) {
      equal(style, null, `没答上的题：${id} 的内联 style 字符串`);
    }
  } finally {
    await teardown();
  }
});

// 手写的小题库（xlsx 解析器产出的标准题目形状），和 A5 用的一样。
// 单选题的答案是故意写的「大西洋」：填上它才能说明答案来自题库，不是来自 AI。
const BANK_QUESTIONS = [
  {
    type: "single",
    stem: "地球上最大的洋是哪个？",
    stemNormalized: "地球上最大的洋是哪个",
    options: [
      { label: "A", text: "太平洋" },
      { label: "B", text: "大西洋" },
      { label: "C", text: "印度洋" },
    ],
    answer: "B",
  },
  {
    type: "multiple",
    stem: "下列哪些是哺乳动物？",
    stemNormalized: "下列哪些是哺乳动物",
    options: [
      { label: "A", text: "鲸鱼" },
      { label: "B", text: "鲨鱼" },
      { label: "C", text: "蝙蝠" },
      { label: "D", text: "企鹅" },
    ],
    answer: ["A", "C"],
  },
  {
    type: "fill",
    stem: "水的化学式是什么？",
    stemNormalized: "水的化学式是什么",
    options: [],
    answer: "H2O",
  },
];

// 手写的「模型分析结果」：题干和题库里三道题的 stem 一字不差；第 2 题题库里没有
const BANK_ANALYZE_RESULT = {
  success: true,
  questions: [
    {
      index: 1,
      type: "single",
      text: "地球上最大的洋是哪个？",
      options: [
        { label: "A", text: "太平洋", selector: "#b1-a" },
        { label: "B", text: "大西洋", selector: "#b1-b" },
        { label: "C", text: "印度洋", selector: "#b1-c" },
      ],
    },
    {
      index: 2,
      type: "single",
      text: "光在真空中的速度大约是每秒多少公里？",
      options: [
        { label: "A", text: "3 万公里", selector: "#b2-a" },
        { label: "B", text: "30 万公里", selector: "#b2-b" },
        { label: "C", text: "300 万公里", selector: "#b2-c" },
        { label: "D", text: "3000 万公里", selector: "#b2-d" },
      ],
    },
    {
      index: 3,
      type: "multiple",
      text: "下列哪些是哺乳动物？",
      options: [
        { label: "A", text: "鲸鱼", selector: "#b3-a" },
        { label: "B", text: "鲨鱼", selector: "#b3-b" },
        { label: "C", text: "蝙蝠", selector: "#b3-c" },
        { label: "D", text: "企鹅", selector: "#b3-d" },
      ],
    },
    { index: 4, type: "fill", text: "水的化学式是什么？", inputs: [{ selector: "#b4" }] },
  ],
};

// 题库没有的第 2 题：id、内联 style 字符串、有没有处理中的 class
const MISSED_SECTION_PLAIN = ["section-b2", null, false];

function readMissedSection(page) {
  return page.evaluate(() => {
    const section = document.getElementById("section-b2");
    return [section.id, section.getAttribute("style"), section.classList.contains("ai-answer-processing")];
  });
}

// 会失败的生产代码改动：「仅题库」没命中时又改成直接 continue，跳过收尾的 removeHighlight。
test("B5 仅题库策略下题库里没有的题：高亮撤掉，不留蓝框", async () => {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  let bankPage;
  try {
    const page = await openFixturePage(ext.context, `${server.url}/bank.html`);
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, { name: "标记用例模型", apiKey: "test-rmk-wbzv", model: "marks-bank", baseUrl: ai.url });

    // 在扩展自己的题库管理页里，用它自己的接口建题库并绑定到测试站点
    bankPage = await ext.context.newPage();
    await bankPage.goto(`chrome-extension://${ext.extensionId}/question-bank.html`);
    const binding = await bankPage.evaluate(async (questions) => {
      const bankId = await window.QuestionBankManager.importBank("回归题库.csv", questions, "multi_column");
      await window.QuestionBankManager.setBinding("127.0.0.1", "本地回归站点", [bankId]);
      return window.QuestionBankManager.findBindingByUrl("http://127.0.0.1/bank.html");
    }, BANK_QUESTIONS);
    equal(
      { bound: binding.boundBankIds.length, active: binding.activeBankIds.length },
      { bound: 1, active: 1 },
      "建完题库、绑定完站点后的绑定关系（准备步骤的自检）",
    );

    await panel.selectOption("#answerStrategy", "local_only");
    ai.setAnalyze(BANK_ANALYZE_RESULT);
    // 仅题库策略下不该来要答案，所以答题队列是空的
    ai.setAnswers([]);

    equal(await readMissedSection(page), MISSED_SECTION_PLAIN, "答题前：题库没有的第 2 题没有内联样式");

    await panel.click("#scanBtn");
    await waitScanDone(panel);
    await panel.click("#startBtn");
    await panel.waitForFunction(
      () =>
        document.getElementById("answeredCount").textContent.trim() === "3" &&
        document.getElementById("startBtnText").textContent.trim() === "开始自动答题",
      null,
      { timeout: 20000 },
    );

    equal(
      await readMissedSection(page),
      MISSED_SECTION_PLAIN,
      "答完以后：题库没有的第 2 题内联样式和答题前一样，没有处理中的 class",
    );
    equal(
      await page.evaluate(() =>
        ["section-b1", "section-b3", "section-b4"].map((id) => [id, document.getElementById(id).style.outline]),
      ),
      [
        ["section-b1", GREEN_OUTLINE],
        ["section-b3", GREEN_OUTLINE],
        ["section-b4", GREEN_OUTLINE],
      ],
      "题库里有的 3 道题都有绿框",
    );
    equal(await page.locator(".ai-answer-processing").count(), 0, "页面上残留的 ai-answer-processing 元素数");
  } finally {
    await bankPage?.close().catch(() => {});
    await ext.close();
    await ai.close();
    await server.close();
  }
});

// 答完一题以后，题目容器的内联样式就只剩绿框（浏览器把 #22c55e 规范化成 rgb(34, 197, 94)）
const GREEN_INLINE = "outline: rgb(34, 197, 94) solid 2px; outline-offset: 2px;";

// 会失败的生产代码改动：markAsCompleted 改回「打过绿框就提前返回」。那样第二遍答题时，
// 高亮先把上一遍的绿框还原掉，提前返回以后就不写回来了。
test("B6 同一页重新扫描、再答一遍：绿框不丢", async () => {
  const { ai, page, panel, teardown } = await setup();
  try {
    await assertInlineMarks(page, UNMARKED, "答题前");
    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);
    await panel.click("#scanBtn");
    await waitScanDone(panel);
    await panel.click("#startBtn");
    await waitPanelFinished(panel, "4");
    equal(await readOutlines(page), ALL_GREEN, "第一遍答完：4 道题都有绿框");

    // 页面上的答案不清：再点一次扫描只是重新识别（还是 4 题），要点「开始自动答题」才重答一遍
    ai.setAnswers(ANSWERS);
    // 开始键从上一遍收尾起就亮着，扫描进行中也亮着，所以这里数面板日志里的「扫描完成」：
    // 多出一条才算扫完。扫完就点开始，不会拿旧的题目列表去答
    const scanDoneBefore = await countScanDone(panel);
    await panel.click("#scanBtn");
    await waitScanDoneByLog(panel, scanDoneBefore);
    await panel.click("#startBtn");
    // 刚点下去的这几毫秒按钮还是「开始自动答题」，所以先等它真的重新开始答题（按钮翻成「暂停答题」）
    await panel.waitForFunction(
      () => document.getElementById("startBtnText").textContent.trim() === "暂停答题",
      null,
      { timeout: 45000 },
    );
    await waitPanelFinished(panel, "4");

    equal(
      ai.requests.map((request) => request.kind),
      ["analyze", "answer", "answer", "answer", "answer", "analyze", "answer", "answer", "answer", "answer"],
      "两遍各向 AI 要了 4 次答案（第二遍确实重答了）",
    );
    equal(await readOutlines(page), ALL_GREEN, "第二遍答完：4 道题都还有绿框，没有残留的处理中 class");
    for (const [id, style, dataKeys] of await readInlineMarks(page)) {
      // 只看标记，不看答案：多选题答第二遍会被点回去，这是既有行为，不在这个用例的范围里
      const expected = id.startsWith("section-") ? [GREEN_INLINE, []] : UNMARKED;
      equal([style, dataKeys], expected, `第二遍答完：${id} 的内联 style 字符串和 data-* 键`);
    }
    // 高亮用的样式表是标记开着时留在页面上的，关开关时才移除，所以这里只看处理中的 class
    equal(await page.locator(".ai-answer-processing").count(), 0, "第二遍答完页面上残留的 ai-answer-processing 元素数");
  } finally {
    await teardown();
  }
});

// 第 1 题高亮中、其余三题还没轮到：id、绿框、处理中的 class
const FIRST_QUESTION_HIGHLIGHTING = [
  ["section-q1", "", "", true],
  ["section-q2", "", "", false],
  ["section-q3", "", "", false],
  ["section-q4", "", "", false],
];

// 会失败的生产代码改动有两个：highlightElement 不再看开关（后面的题又高亮起来）；
// setPageMarksEnabled 关掉时不清标记（当前题的高亮撤不掉）。
test("B7 答题进行中关掉页面标记：当前题的高亮立刻撤掉，后面的题不再高亮，答案照常填", async () => {
  const { ai, page, panel, teardown } = await setup();
  try {
    await assertInlineMarks(page, UNMARKED, "答题前");
    ai.setAnalyze(ANALYZE_RESULT);
    // 第 1、2 题的答案各慢 4 秒：第 1 题在等答案时去关开关，第 2 题是在开关关着以后才开始处理的
    ai.setAnswers([{ ...ANSWERS[0], delayMs: 4000 }, { ...ANSWERS[1], delayMs: 4000 }, ANSWERS[2], ANSWERS[3]]);
    await panel.click("#scanBtn");
    await waitScanDone(panel);
    await panel.click("#startBtn");
    // 第 1 题在等答案的那 4 秒里一直高亮着
    await page.locator("#section-q1.ai-answer-processing").waitFor({ timeout: 10000 });
    equal(await readOutlines(page), FIRST_QUESTION_HIGHLIGHTING, "关开关之前：第 1 题正在高亮");
    equal((await readLeftovers(page)).highlightStyle, 1, "关开关之前：高亮的样式已经注入到页面上");

    await setPageMarks(panel, false);
    await waitFor(() => isPageClean(page), { timeout: 2000, label: "关掉开关后 2 秒内当前题的高亮撤掉、页面干净" });

    // 内容脚本是先高亮、再发「正在处理第 N 题」的日志，所以这条日志出现时第 2 题已经过了高亮那一步
    await panel.waitForFunction(
      () =>
        Array.from(document.querySelectorAll("#logContent .log-msg")).some((item) =>
          item.textContent.includes("正在处理第 2"),
        ),
      null,
      { timeout: 45000 },
    );
    equal(await readLeftovers(page), NO_LEFTOVERS, "处理第 2 题时：页面上没有处理中的 class，也没有注入的样式");
    equal(await isPageClean(page), true, "处理第 2 题时：页面是干净的");

    await waitPanelFinished(panel, "4");
    equal(
      ai.requests.map((request) => request.kind),
      ["analyze", "answer", "answer", "answer", "answer"],
      "关掉的只是标记：4 道题照样都向 AI 要了答案",
    );
    equal(await readPageState(page), STATE_ALL_ANSWERED, "关掉的只是标记：8 个选项的勾选状态和两个填空都填对了");
    await assertInlineMarks(page, UNMARKED, "答完以后");
    equal(await readLeftovers(page), NO_LEFTOVERS, "答完以后页面上残留的东西");
  } finally {
    await teardown();
  }
});
