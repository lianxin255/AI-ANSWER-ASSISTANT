// C1–C4：四种选项写法都要「答了就算数」，共用 tests/fixtures/click-options.html；
// C5：选项没有 input 的考试页，发给 AI 的分析提示里要有题干和全部选项
import { test } from "../lib/harness.mjs";
import { equal, ok } from "../lib/assert.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { startMockAi } from "../lib/mock-ai.mjs";
import { startStaticServer } from "../lib/static-server.mjs";

const API_KEY = "test-wnr-hbqs";
const MODEL_ID = "mock-model-v1";

/** 手写一道选择题的「模型分析结果」：四个选项的 selector 由 selectorOf 按字母给出 */
function choiceQuestion(index, type, text, optionTexts, selectorOf) {
  const letters = ["A", "B", "C", "D"];
  return {
    index,
    type,
    text,
    options: optionTexts.map((optionText, i) => ({
      label: letters[i],
      text: optionText,
      selector: selectorOf(letters[i]),
    })),
  };
}

// C1、C3 的 selector 指向裸 input；第 2 题指向包住 input 的 label；C2 指向没有 input 的 div；C4 指向带 label 的 input
const ANALYZE_RESULT = {
  success: true,
  questions: [
    choiceQuestion(1, "multiple", "下列哪些是水果？", ["苹果", "白菜", "香蕉", "萝卜"], (letter) => `input[name='c1'][value='${letter}']`),
    choiceQuestion(2, "multiple", "下列哪些是餐具？", ["筷子", "枕头", "勺子", "雨伞"], (letter) => `[data-name='c1w'][data-value='${letter}']`),
    choiceQuestion(3, "multiple", "下列哪些是交通工具？", ["自行车", "衣柜", "轮船", "台灯"], (letter) => `[data-name='c2'][data-value='${letter}']`),
    choiceQuestion(4, "multiple", "下列哪些是乐器？", ["钢琴", "窗帘", "笛子", "水杯"], (letter) => `input[name='c3'][value='${letter}']`),
    choiceQuestion(5, "single", "哪个是球类运动？", ["书法", "足球", "绘画", "朗诵"], (letter) => `input[name='c3r'][value='${letter}']`),
    choiceQuestion(6, "single", "一周有几天？", ["五天", "七天", "九天", "十二天"], (letter) => `#c4r-${letter.toLowerCase()}`),
    choiceQuestion(7, "multiple", "下列哪些是文具？", ["铅笔", "枕头", "尺子", "雨伞"], (letter) => `#c4-${letter.toLowerCase()}`),
  ],
};

// 手写的「模型答案」，按答题请求的先后依次返回
const ANSWERS = [
  { type: "multiple", answer: ["A", "C"], explanation: "苹果和香蕉是水果" },
  { type: "multiple", answer: ["A", "C"], explanation: "筷子和勺子是餐具" },
  { type: "multiple", answer: ["A", "C"], explanation: "自行车和轮船是交通工具" },
  { type: "multiple", answer: ["A", "C"], explanation: "钢琴和笛子是乐器" },
  { type: "single", answer: "B", explanation: "足球是球类运动" },
  { type: "single", answer: "B", explanation: "一周有七天" },
  { type: "multiple", answer: ["A", "C"], explanation: "铅笔和尺子是文具" },
];

// 页面上每个选项元素收到的 click / change 次数和答完的状态（逐项手工核对的期望）
const C1_EXPECTED = [
  "c1-A: click=0 change=0 unselected",
  "c1-A-input: click=1 change=1 checked",
  "c1-B: click=0 change=0 unselected",
  "c1-B-input: click=0 change=0 unchecked",
  "c1-C: click=0 change=0 unselected",
  "c1-C-input: click=1 change=1 checked",
  "c1-D: click=0 change=0 unselected",
  "c1-D-input: click=0 change=0 unchecked",
];
// 同样是 label 包 checkbox，选择器指向 label：只点 label 一次（input 上那 1 次 click 是浏览器转发的），
// 事先勾上的 C 不再点
const C1_WRAPPER_EXPECTED = [
  "c1w-A: click=1 change=0 unselected",
  "c1w-A-input: click=1 change=1 checked",
  "c1w-B: click=0 change=0 unselected",
  "c1w-B-input: click=0 change=0 unchecked",
  "c1w-C: click=0 change=0 unselected",
  "c1w-C-input: click=0 change=0 checked",
  "c1w-D: click=0 change=0 unselected",
  "c1w-D-input: click=0 change=0 unchecked",
];
const C2_EXPECTED = [
  "c2-A: click=1 change=0 selected",
  "c2-B: click=0 change=0 unselected",
  "c2-C: click=1 change=0 selected",
  "c2-D: click=0 change=0 unselected",
];
const C3_EXPECTED = [
  "c3-A: click=1 change=1 checked",
  "c3-B: click=0 change=0 unchecked",
  "c3-C: click=1 change=1 checked",
  "c3-D: click=0 change=0 unchecked",
];
const C3_RADIO_EXPECTED = [
  "c3r-A: click=0 change=0 unchecked",
  "c3r-B: click=1 change=1 checked",
  "c3r-C: click=0 change=0 unchecked",
  "c3r-D: click=0 change=0 unchecked",
];
// 单选的答案是 B：点的是 label，input 上那 1 次 click 是浏览器从 label 转发过来的
const C4_SINGLE_EXPECTED = [
  "c4r-A-input: click=0 change=0 unchecked",
  "c4r-A-label: click=0 change=0 unselected",
  "c4r-B-input: click=1 change=1 checked",
  "c4r-B-label: click=1 change=0 unselected",
  "c4r-C-input: click=0 change=0 unchecked",
  "c4r-C-label: click=0 change=0 unselected",
  "c4r-D-input: click=0 change=0 unchecked",
  "c4r-D-label: click=0 change=0 unselected",
];
// 多选的答案是 [A, C]，C 事先已经勾上：A 点 label，C 不再点
const C4_MULTIPLE_EXPECTED = [
  "c4-A-input: click=1 change=1 checked",
  "c4-A-label: click=1 change=0 unselected",
  "c4-B-input: click=0 change=0 unchecked",
  "c4-B-label: click=0 change=0 unselected",
  "c4-C-input: click=0 change=0 checked",
  "c4-C-label: click=0 change=0 unselected",
  "c4-D-input: click=0 change=0 unchecked",
  "c4-D-label: click=0 change=0 unselected",
];

/** 起一套：静态服务器 + 模拟 AI + 浏览器 + 指定测试页 + 面板（当前模型已指向模拟 AI） */
async function setup(fixtureName) {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  const page = await openFixturePage(ext.context, `${server.url}/${fixtureName}`);
  const panel = await openPanel(ext.context, ext.extensionId);
  await addCustomModel(panel, { name: "回归模型", baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
  const teardown = async () => {
    await ext.close();
    await ai.close();
    await server.close();
  };
  return { ai, page, panel, teardown };
}

/** 点「扫描页面题目」，等扫描结束，再点「开始自动答题」。扫描只识别不答题：
 *  扫到题「开始自动答题」才从灰变亮，而且是内容脚本回话之后才点亮的，所以「开始键可点」就是扫描结束的信号 */
async function scanAndStart(panel) {
  await panel.click("#scanBtn");
  await panel.waitForFunction(() => !document.getElementById("startBtn").disabled, null, { timeout: 20000 });
  await panel.click("#startBtn");
}

/** 点「扫描页面题目」、点「开始自动答题」，等整轮答题收尾：已答数到了，面板把按钮复原 */
async function scanAndWait(panel, answered) {
  await scanAndStart(panel);
  await panel.waitForFunction(
    (expected) =>
      document.getElementById("answeredCount").textContent.trim() === expected &&
      document.getElementById("startBtnText").textContent.trim() === "开始自动答题",
    String(answered),
    { timeout: 45000 },
  );
}

/** 扫描并把七道题答完，返回页面上每个选项的事件次数和状态 */
async function answerAll(page, panel, ai) {
  ai.setAnalyze(ANALYZE_RESULT);
  ai.setAnswers(ANSWERS);
  await scanAndWait(panel, 7);
  return page.evaluate(() => window.__clickOptionsReport());
}

function linesOf(report, prefix) {
  return report.filter((line) => line.startsWith(prefix));
}

// clickElement 对 checkbox 先设 checked 再派发 click / change（或者点多于一次）时，
// 这题答完是未勾、change 记 2 次，用例变红。
// 选择器指向 label 时若直接去改里面的 input、或点多于一次，后半段断言变红
test("C1 label 包 checkbox（没有 for/id）：多选 [A, C] 答完 A、C 勾上，各 click 1 次、change 1 次", async () => {
  const { page, panel, ai, teardown } = await setup("click-options.html");
  try {
    const report = await answerAll(page, panel, ai);
    equal(linesOf(report, "c1-"), C1_EXPECTED);
    equal(linesOf(report, "c1w-"), C1_WRAPPER_EXPECTED);
  } finally {
    await teardown();
  }
});

// clickElement 对没有 input 的元素派发 click 之后又调用 click() 时，
// 选项被点两次切回未选中，用例变红
test("C2 没有 input 的 div 选项：多选 [A, C] 答完 A、C 带选中 class，各 click 1 次", async () => {
  const { page, panel, ai, teardown } = await setup("click-options.html");
  try {
    const report = await answerAll(page, panel, ai);
    equal(linesOf(report, "c2-"), C2_EXPECTED);
  } finally {
    await teardown();
  }
});

// clickElement 对裸 checkbox 多派发一次 change、或者先设 checked 再派发 click 时，
// change 记 2 次或答完未勾，用例变红；radio 那条路被改坏时单选选不中，也变红
test("C3 裸 checkbox + 旁边的 span：多选 [A, C] 答完 A、C 勾上、各 click 1 次；同写法的单选也能选中", async () => {
  const { page, panel, ai, teardown } = await setup("click-options.html");
  try {
    const report = await answerAll(page, panel, ai);
    equal(linesOf(report, "c3-"), C3_EXPECTED);
    equal(linesOf(report, "c3r-"), C3_RADIO_EXPECTED);
  } finally {
    await teardown();
  }
});

// 去掉「有 label[for] 就点 label」这条路径时，label 上就没有 click；
// 去掉「已经选中就不再点」时，事先勾上的 C 会被点掉——两种都变红
test("C4 普通写法（input id + label for）不回归：label 上 click 1 次，事先勾上的选项不再点", async () => {
  const { page, panel, ai, teardown } = await setup("click-options.html");
  try {
    const report = await answerAll(page, panel, ai);
    equal(linesOf(report, "c4r-"), C4_SINGLE_EXPECTED);
    equal(linesOf(report, "c4-"), C4_MULTIPLE_EXPECTED);
  } finally {
    await teardown();
  }
});

// 候选题目块如果只抓到单个选项、丢了题干，分析提示里就会缺文字，用例变红
test("C5 选项没有 input 的考试页：没有站点模板时走 AI 分析，分析提示里有题干和全部 4 个选项", async () => {
  const { ai, panel, teardown } = await setup("exam-like.html");
  try {
    ai.setAnalyze({
      success: true,
      questions: [
        choiceQuestion(1, "single", "一年有几个月？", ["十个月", "十二个月", "二十四个月", "六十个月"], (letter) => `#t1-${letter.toLowerCase()}`),
        choiceQuestion(2, "multiple", "下列哪些是颜色？", ["红色", "蓝色", "桌子", "椅子"], (letter) => `#t2-${letter.toLowerCase()}`),
      ],
    });
    ai.setAnswers([
      { type: "single", answer: "B", explanation: "一年有十二个月" },
      { type: "multiple", answer: ["A", "B"], explanation: "红色和蓝色是颜色" },
    ]);
    await scanAndWait(panel, 2);

    const analyzeRequests = ai.requests.filter((request) => request.kind === "analyze");
    equal(analyzeRequests.length, 1, "没有站点模板时，扫描应该只发一次结构分析");
    const prompt = analyzeRequests[0].prompt;
    for (const text of [
      "一年有几个月",
      "十个月",
      "十二个月",
      "二十四个月",
      "六十个月",
      "下列哪些是颜色",
      "红色",
      "蓝色",
      "桌子",
      "椅子",
    ]) {
      ok(prompt.includes(text), `分析提示里应该有「${text}」`);
    }
  } finally {
    await teardown();
  }
});

// ---------------------------------------------------------------------------
// C6、C7：选择器指向「包着原生 input 的外层元素」（审查修复 R1）。
// 这一段只答页面最后三道题，C1–C4 那几道原样不动
// ---------------------------------------------------------------------------

const OUTER_ANALYZE_RESULT = {
  success: true,
  questions: [
    choiceQuestion(1, "single", "哪个是季节？", ["春天", "星期二", "去年", "中午"], (letter) => `[data-name='c6r'][data-value='${letter}']`),
    choiceQuestion(2, "multiple", "下列哪些是家电？", ["冰箱", "沙发", "洗衣机", "书架"], (letter) => `[data-name='c6'][data-value='${letter}']`),
    choiceQuestion(3, "multiple", "下列哪些是文具？", ["钢笔", "台灯", "椅子", "枕头"], (letter) => `[data-name='c7'][data-value='${letter}']`),
  ],
};

// 外层 li 点 1 次，里面的 input 由内容脚本补点 1 次（点 li 不会激活它）
const C6_SINGLE_EXPECTED = [
  "c6r-A: click=1 change=0 unselected",
  "c6r-A-input: click=1 change=1 checked",
  "c6r-B: click=0 change=0 unselected",
  "c6r-B-input: click=0 change=0 unchecked",
  "c6r-C: click=0 change=0 unselected",
  "c6r-C-input: click=0 change=0 unchecked",
  "c6r-D: click=0 change=0 unselected",
  "c6r-D-input: click=0 change=0 unchecked",
];
const C6_MULTIPLE_EXPECTED = [
  "c6-A: click=1 change=0 unselected",
  "c6-A-input: click=1 change=1 checked",
  "c6-B: click=0 change=0 unselected",
  "c6-B-input: click=0 change=0 unchecked",
  "c6-C: click=1 change=0 unselected",
  "c6-C-input: click=1 change=1 checked",
  "c6-D: click=0 change=0 unselected",
  "c6-D-input: click=0 change=0 unchecked",
];
// 外层组件的处理器自己把里面的 checkbox 勾上了：只点外层 1 次，input 上一次都不点
const C7_EXPECTED = [
  "c7-A: click=1 change=0 selected",
  "c7-A-input: click=0 change=1 checked",
  "c7-B: click=0 change=0 unselected",
  "c7-B-input: click=0 change=0 unchecked",
  "c7-C: click=0 change=0 unselected",
  "c7-C-input: click=0 change=0 unchecked",
  "c7-D: click=0 change=0 unselected",
  "c7-D-input: click=0 change=0 unchecked",
];

// 三道题的答案：C6 的两道各自照答，C7 那道只答 A
const OUTER_ANSWERS = [
  { type: "single", answer: "A", explanation: "春天是季节" },
  { type: "multiple", answer: ["A", "C"], explanation: "冰箱和洗衣机是家电" },
  { type: "multiple", answer: ["A"], explanation: "钢笔是文具" },
];

/** 点「扫描页面题目」、点「开始自动答题」，等整轮答题收尾：先看到运行中，再看到面板把按钮复原。
 *  答上了也好、核对不过停在这一页也好，最后都会收尾，所以不拿「已答几题」当收尾的标志 */
async function scanAndFinish(panel) {
  await scanAndStart(panel);
  await panel.waitForFunction(
    () => document.getElementById("startBtnText").textContent.trim() === "暂停答题",
    null,
    { timeout: 45000 },
  );
  await panel.waitForFunction(
    () => document.getElementById("startBtnText").textContent.trim() === "开始自动答题",
    null,
    { timeout: 45000 },
  );
}

/** 扫描并把最后三道题（C6 两道 + C7）走完，返回页面上每个选项的事件次数和状态 */
async function answerOuter(page, panel, ai) {
  ai.setAnalyze(OUTER_ANALYZE_RESULT);
  ai.setAnswers(OUTER_ANSWERS);
  await scanAndFinish(panel);
  return page.evaluate(() => window.__clickOptionsReport());
}

// 会失败的生产代码改动：
//   - content.js 的 clickElement 对包着原生 radio / checkbox 的外层元素只点外层一次，
//     不给里面还没选中的 input 补点（81c6718 之后的回归）：题目记成已答，input 却没勾上。
test("C6 选择器指向包着原生 radio / checkbox 的外层 li：点外层之后给里面补点，单选、多选都真的勾上", async () => {
  const { page, panel, ai, teardown } = await setup("click-options.html");
  try {
    const report = await answerOuter(page, panel, ai);
    equal(linesOf(report, "c6r-"), C6_SINGLE_EXPECTED);
    equal(linesOf(report, "c6-"), C6_MULTIPLE_EXPECTED);
  } finally {
    await teardown();
  }
});

// 会失败的生产代码改动：
//   - content.js 的 clickElement 给里面的 input 补点时不等外层的处理器、也不看它是不是已经勾上（无条件补点）：
//     外层组件被多切了一次，input 上多出 1 次 click。
test("C7 外层组件有自己的点击处理器、自己切换里面的 checkbox：只点外层 1 次，input 上 click 0 次", async () => {
  const { page, panel, ai, teardown } = await setup("click-options.html");
  try {
    const report = await answerOuter(page, panel, ai);
    equal(linesOf(report, "c7-"), C7_EXPECTED);
  } finally {
    await teardown();
  }
});
