// A4 模板路径：网址命中内置模板（templates/wjx.json）时不调 AI 分析，照样把题答完。
import { readFile } from "node:fs/promises";
import path from "node:path";
import { test } from "../lib/harness.mjs";
import { equal } from "../lib/assert.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { questionOf, startMockAi } from "../lib/mock-ai.mjs";
import { FIXTURES_DIR } from "../lib/static-server.mjs";

const MODEL = { name: "模板用例模型", apiKey: "test-sit-nfmc", model: "wjx-mock" };
const PAGE_URL = "https://ks.wjx.com/vm/Regression.aspx";

// 手写的「模型答案」，按答题请求的先后依次返回
const ANSWERS = [
  { type: "single", answer: "B", explanation: "太平洋最大" },
  { type: "multiple", answer: ["A", "C"], explanation: "亚洲和欧洲是大洲" },
  { type: "fill", answer: "撒哈拉沙漠", explanation: "撒哈拉沙漠最大" },
];

/** 点「扫描页面题目」，等扫描结束，再点「开始自动答题」。扫描只识别不答题：
 *  扫到题「开始自动答题」才从灰变亮，而且是内容脚本回话之后才点亮的，所以「开始键可点」就是扫描结束的信号 */
async function scanAndStart(panel) {
  await panel.click("#scanBtn");
  await panel.waitForFunction(() => !document.getElementById("startBtn").disabled, null, { timeout: 20000 });
  await panel.click("#startBtn");
}

test("A4 模板路径：网址命中内置模板时不调 AI 分析页面，照样把题答完", async () => {
  const ai = await startMockAi();
  const ext = await launchExtension();
  try {
    // 这个网址不解析到任何地方，直接由测试把页面内容递过去
    const html = await readFile(path.join(FIXTURES_DIR, "wjx.html"), "utf8");
    await ext.context.route("https://ks.wjx.com/**", (route) =>
      route.fulfill({ status: 200, contentType: "text/html; charset=utf-8", body: html }),
    );
    const page = await openFixturePage(ext.context, PAGE_URL);
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, { ...MODEL, baseUrl: ai.url });

    // 内置模板是内容脚本启动后异步加载的：等它加载完再点扫描。
    // 在面板页里借 chrome.scripting 进内容脚本的隔离世界去看（page.evaluate 看不到那边的变量）。
    await panel.waitForFunction(async () => {
      const [tab] = await chrome.tabs.query({});
      const [{ result }] = await chrome.scripting.executeScript({
        target: { tabId: tab.id },
        func: () => Boolean(window.siteMatcher && window.siteMatcher.getTemplate("wjx_com")),
      });
      return result;
    }, null, { timeout: 45000 });

    ai.setAnswers(ANSWERS);
    await scanAndStart(panel);
    // 等整轮答题收尾：面板收到「完成」把按钮复原
    await panel.waitForFunction(
      () =>
        document.getElementById("answeredCount").textContent.trim() === "3" &&
        document.getElementById("startBtnText").textContent.trim() === "开始自动答题",
      null,
      { timeout: 20000 },
    );

    equal(ai.requests.map((request) => request.kind), ["answer", "answer", "answer"], "模拟 AI 收到的请求（不该有 analyze）");
    equal(
      ai.requests.map(questionOf),
      ["1. 世界上面积最大的海洋是？", "2. 下列哪些是大洲？", "3. 世界上最大的沙漠是哪个？"],
      "3 次答题请求问的题目顺序",
    );
    for (const request of ai.requests) {
      equal(request.model, MODEL.model, "答题请求用的 model 应该是自定义模型的");
      equal(request.auth, `Bearer ${MODEL.apiKey}`, "答题请求带的密钥应该是自定义密钥");
    }

    equal(
      await page.evaluate(() => ({
        checked: ["wjx-1-a", "wjx-1-b", "wjx-1-c", "wjx-2-a", "wjx-2-b", "wjx-2-c", "wjx-2-d"].map((id) => [
          id,
          document.getElementById(id).checked,
        ]),
        text: document.getElementById("wjx-3").value,
      })),
      {
        checked: [
          ["wjx-1-a", false],
          ["wjx-1-b", true],
          ["wjx-1-c", false],
          ["wjx-2-a", true],
          ["wjx-2-b", false],
          ["wjx-2-c", true],
          ["wjx-2-d", false],
        ],
        text: "撒哈拉沙漠",
      },
      "答完以后的勾选状态和填空",
    );

    equal(
      await panel.evaluate(() => ({
        questionCount: document.getElementById("questionCount").textContent.trim(),
        answeredCount: document.getElementById("answeredCount").textContent.trim(),
        startButtonText: document.getElementById("startBtnText").textContent.trim(),
      })),
      { questionCount: "3", answeredCount: "3", startButtonText: "开始自动答题" },
      "面板上的题数、已答数、按钮",
    );
  } finally {
    await ext.close();
    await ai.close();
  }
});
