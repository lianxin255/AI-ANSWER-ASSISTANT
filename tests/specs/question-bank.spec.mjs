// A5 仅题库策略：预置题库并绑定站点后，命中的题直接填上，不调 AI 要答案；没命中的题不填。
import { note, test } from "../lib/harness.mjs";
import { equal } from "../lib/assert.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { startMockAi } from "../lib/mock-ai.mjs";
import { startStaticServer } from "../lib/static-server.mjs";

const MODEL = { name: "题库用例模型", apiKey: "test-ygb-zzxp", model: "bank-mock" };

// 手写的小题库（xlsx 解析器产出的标准题目形状）。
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

// 手写的「模型分析结果」：题干和题库里三道题的 stem 一字不差
const ANALYZE_RESULT = {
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

/** 点「扫描页面题目」，等扫描结束，再点「开始自动答题」。扫描只识别不答题：
 *  扫到题「开始自动答题」才从灰变亮，而且是内容脚本回话之后才点亮的，所以「开始键可点」就是扫描结束的信号 */
async function scanAndStart(panel) {
  await panel.click("#scanBtn");
  await panel.waitForFunction(() => !document.getElementById("startBtn").disabled, null, { timeout: 20000 });
  await panel.click("#startBtn");
}

test("A5 仅题库策略：命中的题直接用题库答案填上、不调 AI 要答案，没命中的题不填", async () => {
  const server = await startStaticServer();
  const ai = await startMockAi();
  const ext = await launchExtension();
  let bankPage;
  try {
    const page = await openFixturePage(ext.context, `${server.url}/bank.html`);
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, { ...MODEL, baseUrl: ai.url });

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
    ai.setAnalyze(ANALYZE_RESULT);
    // 仅题库策略下不该来要答案，所以答题队列是空的：真来了模拟 AI 会报错
    ai.setAnswers([]);

    await scanAndStart(panel);
    // 等整轮答题收尾：面板收到「完成」把按钮复原
    await panel.waitForFunction(
      () =>
        document.getElementById("answeredCount").textContent.trim() === "3" &&
        document.getElementById("startBtnText").textContent.trim() === "开始自动答题",
      null,
      { timeout: 20000 },
    );

    equal(ai.requests.map((request) => request.kind), ["analyze"], "模拟 AI 只该收到 1 次分析请求，不该有答题请求");

    equal(
      await page.evaluate(() => ({
        checked: ["b1-a", "b1-b", "b1-c", "b2-a", "b2-b", "b2-c", "b2-d", "b3-a", "b3-b", "b3-c", "b3-d"].map((id) => [
          id,
          document.getElementById(id).checked,
        ]),
        text: document.getElementById("b4").value,
      })),
      {
        checked: [
          ["b1-a", false],
          ["b1-b", true],
          ["b1-c", false],
          ["b2-a", false],
          ["b2-b", false],
          ["b2-c", false],
          ["b2-d", false],
          ["b3-a", true],
          ["b3-b", false],
          ["b3-c", true],
          ["b3-d", false],
        ],
        text: "H2O",
      },
      "答完以后的勾选状态和填空（第 2 题题库里没有，应该一个都没勾）",
    );

    equal(
      await panel.evaluate(() => ({
        questionCount: document.getElementById("questionCount").textContent.trim(),
        answeredCount: document.getElementById("answeredCount").textContent.trim(),
        startButtonText: document.getElementById("startBtnText").textContent.trim(),
      })),
      { questionCount: "4", answeredCount: "3", startButtonText: "开始自动答题" },
      "面板上的题数、已答数、按钮",
    );

    // 只观察不断言：没命中的那道题，处理时的高亮撤了没有
    const missed = await page.evaluate(() => {
      const section = document.getElementById("section-b2");
      return {
        outline: section.style.outline,
        boxShadow: section.style.boxShadow,
        processing: section.classList.contains("ai-answer-processing"),
        completed: section.dataset.aiAnswerCompleted,
      };
    });
    note(`没命中的第 2 题答完后的样子 | ${JSON.stringify(missed)}`);
  } finally {
    await bankPage?.close().catch(() => {});
    await ext.close();
    await ai.close();
    await server.close();
  }
});
