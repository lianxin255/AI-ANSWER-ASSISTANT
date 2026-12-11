// W1 问卷星点击路径：站点的 radio 点击处理器绑在 .ui-radio 上，
// 直接点隐藏的 input 会冒泡触发它，preventDefault 把 checked 回滚成 false ——
// 页面视觉上选中了，answerIsOnPage 却判定「答案没有填到页面上」，下一轮还从第一道重来。
// 修好后应该点击模板的 clickTarget（.ui-radio 容器），连续三次「答一题」依次推进到第 1/2/3 题。
import { readFile } from "node:fs/promises";
import path from "node:path";
import { equal, ok } from "../lib/assert.mjs";
import { test } from "../lib/harness.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { questionOf, startMockAi } from "../lib/mock-ai.mjs";
import { FIXTURES_DIR } from "../lib/static-server.mjs";

const MODEL = { name: "问卷星用例模型", apiKey: "test-wjx-strict", model: "wjx-strict-mock" };
const PAGE_URL = "https://ks.wjx.com/vm/Strict.aspx";
const ANSWERS = [
  { type: "single", answer: "B", explanation: "" },
  { type: "single", answer: "C", explanation: "" },
  { type: "single", answer: "A", explanation: "" },
];

/** 点「答一题」，等这一轮新增的日志里出现结果行 */
async function answerOne(panel) {
  const before = await panel.locator("#logContent .log-item").count();
  await panel.click("#answerOneBtn");
  await panel.waitForFunction(
    (count) => {
      const fresh = Array.from(document.querySelectorAll("#logContent .log-item")).slice(count);
      return fresh.some((item) => /已答第 \d+ 题|答案没有填到页面上|没拿到答案/.test(item.innerText));
    },
    before,
    { timeout: 20000 },
  );
  const fresh = await panel.evaluate(
    (count) =>
      Array.from(document.querySelectorAll("#logContent .log-item"))
        .slice(count)
        .map((item) => item.innerText.replace(/\s+/g, " ").trim()),
    before,
  );
  return fresh.join("\n");
}

async function checkedIds(page) {
  return page.evaluate(() =>
    Array.from(document.querySelectorAll("input[type=radio]:checked")).map((element) => element.id),
  );
}

test("W1 问卷星：点击要落在 .ui-radio 上，答一题连续推进第 1/2/3 题", async () => {
  const ai = await startMockAi();
  const ext = await launchExtension();
  try {
    const html = await readFile(path.join(FIXTURES_DIR, "wjx-strict.html"), "utf8");
    await ext.context.route("https://ks.wjx.com/**", (route) =>
      route.fulfill({ status: 200, contentType: "text/html; charset=utf-8", body: html }),
    );
    const page = await openFixturePage(ext.context, PAGE_URL);
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, { ...MODEL, baseUrl: ai.url });

    // 内置模板异步加载完再扫描
    await panel.waitForFunction(
      async () => {
        const [tab] = await chrome.tabs.query({});
        if (!tab) return false;
        const [{ result }] = await chrome.scripting.executeScript({
          target: { tabId: tab.id },
          func: () => Boolean(window.siteMatcher && window.siteMatcher.getTemplate("wjx_com")),
        });
        return result;
      },
      null,
      { timeout: 45000 },
    );

    ai.setAnswers([...ANSWERS]);
    await panel.click("#scanBtn");
    await panel.waitForFunction(() => !document.getElementById("startBtn").disabled, null, { timeout: 20000 });
    equal(await panel.locator("#questionCount").innerText(), "3", "扫描到的题目数");

    // 第 1 次答一题：答案 B → q1_2
    const log1 = await answerOne(panel);
    ok(log1.includes("已答第 1 题"), `第 1 次答一题应成功（实际日志：${log1}）`);
    equal(await checkedIds(page), ["q1_2"], "第 1 题应选中 B");

    // 第 2 次答一题：答案 C → q2_3；能推进到第 2 题说明第 1 题真的记成了已答
    const log2 = await answerOne(panel);
    ok(log2.includes("已答第 2 题"), `第 2 次答一题应推进到第 2 题（实际日志：${log2}）`);
    equal(await checkedIds(page), ["q1_2", "q2_3"], "第 2 题应选中 C");

    // 第 3 次答一题：答案 A → q3_1
    const log3 = await answerOne(panel);
    ok(log3.includes("已答第 3 题"), `第 3 次答一题应推进到第 3 题（实际日志：${log3}）`);
    equal(await checkedIds(page), ["q1_2", "q2_3", "q3_1"], "第 3 题应选中 A");

    equal(
      ai.requests.filter((request) => request.kind === "answer").map((request) => questionOf(request)),
      ["1、测试题一（ ）", "2、测试题二（ ）", "3、测试题三（ ）"],
      "AI 依次收到的题目",
    );
  } finally {
    await ext.close();
  }
});
