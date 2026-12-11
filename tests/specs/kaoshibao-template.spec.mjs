// T1–T6 考试宝专用模板（templates/kaoshibao.json）。
// 测试页 tests/fixtures/kaoshibao.html 和考试宝在线考试页同构：一页只有一道题，选项是 div.option，里面没有 input。
// 会让用例失败的生产代码改动：
//   - templates/kaoshibao.json 的键名、选择器或网址改了（T1、T2、T5、T6）；
//   - modules/scanner-enhanced.js 的按文字判型、「选项可以没有 input」、optionText 三处任一改坏（T1、T2、T6）；
//   - modules/template-manager.js 的 loadBuiltInTemplates() 少登记考试宝（T1、T2、T5、T6）；
//   - question-bank-ui.js 的内置模板列表少了考试宝（T3）；
//   - modules/scanner-enhanced.js 里带 optionInput 的现有模板的解析路径变了（T4）。
// 模拟 AI 一律不设分析结果：走了 AI 分析就会留下请求记录，用例据此断言「有没有走模板」。
import { readFile } from "node:fs/promises";
import path from "node:path";
import { equal, ok } from "../lib/assert.mjs";
import { test, waitFor } from "../lib/harness.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { startMockAi } from "../lib/mock-ai.mjs";
import { FIXTURES_DIR } from "../lib/static-server.mjs";

const KSB_HOST = "s.kaoshibao.com";
const KSB_SITE_ID = "kaoshibao_exam";
const MODEL = { name: "考试宝用例模型", apiKey: "test-ksb-wfqz", model: "kaoshibao-mock" };

const examUrl = (type) => `https://${KSB_HOST}/kaoshi/paper/exam/?id=1&type=${type}`;

/** 把一个测试页递给浏览器：地址用站点自己的网址（不解析到任何地方），内容来自 tests/fixtures 下的文件 */
async function serveFixture(context, urlGlob, fileName) {
  const html = await readFile(path.join(FIXTURES_DIR, fileName), "utf8");
  await context.route(urlGlob, (route) =>
    route.fulfill({ status: 200, contentType: "text/html; charset=utf-8", body: html }),
  );
}

/** 借面板页的 chrome.tabs / chrome.scripting，到测试页上做事（page.evaluate 看不到内容脚本那边的变量）。
 *  action：
 *    wait        等内置模板加载完（value 是 siteId）→ true / false
 *    scan        用模板扫一遍（value 是 siteId），结果投影成可比对的数据；扫描抛了异常就让它抛
 *    scanGuarded 同 scan，但异常不往外抛，记在 threw 里
 *    match       按网址匹配模板（value 是网址数组）→ 每个网址命中的 siteId，没命中是 null
 *    message     给内容脚本发一条消息（value 是消息）→ 它的回应 */
async function inTestPage(panel, urlPart, action, value) {
  return panel.evaluate(
    async ({ urlPart, action, value }) => {
      const tab = (await chrome.tabs.query({})).find((item) => (item.url || "").includes(urlPart));
      if (!tab) throw new Error(`面板里没找到地址含「${urlPart}」的标签页`);

      if (action === "message") {
        return new Promise((resolve) =>
          chrome.tabs.sendMessage(tab.id, value, (response) =>
            resolve(chrome.runtime.lastError ? { lastError: chrome.runtime.lastError.message } : response),
          ),
        );
      }

      const [{ result }] = await chrome.scripting.executeScript({
        target: { tabId: tab.id },
        world: "ISOLATED",
        func: (action, value) => {
          if (action === "wait") {
            return Boolean(window.siteMatcher && window.siteMatcher.getTemplate(value));
          }
          if (action === "match") {
            return value.map((url) => {
              const template = window.siteMatcher.matchTemplate(url);
              return template ? template.siteId : null;
            });
          }

          const template = window.siteMatcher.getTemplate(value);
          if (!template) return { templateLoaded: false };

          if (action === "scanGuarded") {
            try {
              return { threw: false, result: new window.EnhancedScanner().scanWithTemplate(template) };
            } catch (error) {
              return { threw: true, message: String(error && error.message) };
            }
          }

          // DOM 元素带不出隔离环境：每个选项投影成可比对的数据
          const describe = (item) => ({
            selector: item.selector,
            tagName: item.element.tagName,
            id: item.element.id,
            // 生成的选择器要能唯一定位回这个元素
            findsItself:
              document.querySelectorAll(item.selector).length === 1 &&
              document.querySelector(item.selector) === item.element,
          });
          const optionDivs = Array.from(document.querySelectorAll(".options-w .option"));
          const result = new window.EnhancedScanner().scanWithTemplate(template);
          return {
            success: result.success,
            count: result.count,
            questions: result.questions.map((question) => ({
              index: question.index,
              type: question.type,
              text: question.text,
              options: question.options.map((option) => ({
                label: option.label,
                text: option.text,
                // 是页面上的第几个 div.option；-1 表示不是 div.option
                optionIndex: optionDivs.indexOf(option.element),
                ...describe(option),
              })),
              inputs: question.inputs.map(describe),
            })),
          };
        },
        args: [action, value],
      });
      return result;
    },
    { urlPart, action, value },
  );
}

/** 内置模板是内容脚本启动后异步加载的：等它加载完再扫 */
async function waitTemplate(panel, urlPart, siteId) {
  await waitFor(() => inTestPage(panel, urlPart, "wait", siteId), {
    timeout: 20000,
    label: `内置模板 ${siteId} 加载`,
  });
}

// 手写的期望值：考试宝考试页的单选题。题干带着分值后缀，是页面上的实际文字。
const SINGLE_EXPECTED = {
  success: true,
  count: 1,
  questions: [
    {
      index: 0,
      type: "single",
      text: "太阳系中体积最大的行星是哪一颗？（2分）",
      options: [
        { label: "A", text: "地球", optionIndex: 0, selector: ".option:nth-child(1)", tagName: "DIV", id: "", findsItself: true },
        { label: "B", text: "木星", optionIndex: 1, selector: ".option:nth-child(2)", tagName: "DIV", id: "", findsItself: true },
        { label: "C", text: "火星", optionIndex: 2, selector: ".option:nth-child(3)", tagName: "DIV", id: "", findsItself: true },
        { label: "D", text: "金星", optionIndex: 3, selector: ".option:nth-child(4)", tagName: "DIV", id: "", findsItself: true },
      ],
      inputs: [],
    },
  ],
};

// 手写的期望值：多选题（题型文字「多选题」，选项容器多一个 class check-box）
const MULTIPLE_EXPECTED = {
  success: true,
  count: 1,
  questions: [
    {
      index: 0,
      type: "multiple",
      text: "下列哪些属于哺乳动物？（3分）",
      options: [
        { label: "A", text: "鲸鱼", optionIndex: 0, selector: ".option:nth-child(1)", tagName: "DIV", id: "", findsItself: true },
        { label: "B", text: "鲨鱼", optionIndex: 1, selector: ".option:nth-child(2)", tagName: "DIV", id: "", findsItself: true },
        { label: "C", text: "蝙蝠", optionIndex: 2, selector: ".option:nth-child(3)", tagName: "DIV", id: "", findsItself: true },
        { label: "D", text: "企鹅", optionIndex: 3, selector: ".option:nth-child(4)", tagName: "DIV", id: "", findsItself: true },
      ],
      inputs: [],
    },
  ],
};

// 手写的期望值：判断题按单选解析出选项
const JUDGE_EXPECTED = {
  success: true,
  count: 1,
  questions: [
    {
      index: 0,
      type: "single",
      text: "地球绕太阳公转一周大约需要一年。（1分）",
      options: [
        { label: "A", text: "正确", optionIndex: 0, selector: ".option:nth-child(1)", tagName: "DIV", id: "", findsItself: true },
        { label: "B", text: "错误", optionIndex: 1, selector: ".option:nth-child(2)", tagName: "DIV", id: "", findsItself: true },
      ],
      inputs: [],
    },
  ],
};

// 手写的期望值：问卷星测试页（tests/fixtures/wjx.html）用问卷星内置模板扫出来的结果，
// 加考试宝模板之前就是这个样子（2026-12-11 在改动前的代码上跑出来核对过）。
const WJX_EXPECTED = {
  success: true,
  count: 3,
  questions: [
    {
      index: 0,
      type: "single",
      text: "1. 世界上面积最大的海洋是？",
      options: [
        { label: "A", text: "大西洋", optionIndex: -1, selector: "#wjx-1-a", tagName: "INPUT", id: "wjx-1-a", findsItself: true },
        { label: "B", text: "太平洋", optionIndex: -1, selector: "#wjx-1-b", tagName: "INPUT", id: "wjx-1-b", findsItself: true },
        { label: "C", text: "印度洋", optionIndex: -1, selector: "#wjx-1-c", tagName: "INPUT", id: "wjx-1-c", findsItself: true },
      ],
      inputs: [],
    },
    {
      index: 1,
      type: "multiple",
      text: "2. 下列哪些是大洲？",
      options: [
        { label: "A", text: "亚洲", optionIndex: -1, selector: "#wjx-2-a", tagName: "INPUT", id: "wjx-2-a", findsItself: true },
        { label: "B", text: "太平洋", optionIndex: -1, selector: "#wjx-2-b", tagName: "INPUT", id: "wjx-2-b", findsItself: true },
        { label: "C", text: "欧洲", optionIndex: -1, selector: "#wjx-2-c", tagName: "INPUT", id: "wjx-2-c", findsItself: true },
        { label: "D", text: "尼罗河", optionIndex: -1, selector: "#wjx-2-d", tagName: "INPUT", id: "wjx-2-d", findsItself: true },
      ],
      inputs: [],
    },
    {
      index: 2,
      type: "fill",
      text: "3. 世界上最大的沙漠是哪个？",
      options: [],
      inputs: [{ selector: "#wjx-3", tagName: "INPUT", id: "wjx-3", findsItself: true }],
    },
  ],
};

// T1：模板文件没登记进 loadBuiltInTemplates()、题型文字对不上 detectByText、
// 或者 _parseOptions 又变回「没有 input 就跳过这个选项」，都会让它红。
test("T1 考试宝模板：同构页当考试宝考试页打开，发「扫描」消息走模板，扫出 1 道单选题、4 个没有 input 的选项", async () => {
  const ai = await startMockAi();
  const ext = await launchExtension();
  try {
    await serveFixture(ext.context, `https://${KSB_HOST}/**`, "kaoshibao.html");
    await openFixturePage(ext.context, examUrl("single"));
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, { ...MODEL, baseUrl: ai.url });
    await waitTemplate(panel, KSB_HOST, KSB_SITE_ID);

    const response = await inTestPage(panel, KSB_HOST, "message", {
      action: "scan",
      config: { baseUrl: ai.url, apiKey: MODEL.apiKey, model: MODEL.model },
    });
    equal(response, { success: true, count: 1, message: "" }, "「扫描」消息的回应");
    equal(ai.requests, [], "模拟 AI 收到的请求（走模板，不该有分析请求）");
    equal(
      await inTestPage(panel, KSB_HOST, "message", { action: "getStatus" }),
      { questionCount: 1, answeredCount: 0, isRunning: false },
      "内容脚本自己记下的题数",
    );
    equal(await inTestPage(panel, KSB_HOST, "scan", KSB_SITE_ID), SINGLE_EXPECTED, "用考试宝模板扫出来的题");
  } finally {
    await ext.close();
    await ai.close();
  }
});

// T2：_parseQuestionWithTemplate 里去掉按文字判型（或者判错），多选题会被当成先遍历到的 single，判断题扫不出选项。
test("T2 考试宝模板：题型文字「多选题」识别成 multiple，「判断题」按单选解析出选项", async () => {
  const ext = await launchExtension();
  try {
    await serveFixture(ext.context, `https://${KSB_HOST}/**`, "kaoshibao.html");
    const page = await openFixturePage(ext.context, examUrl("multiple"));
    const panel = await openPanel(ext.context, ext.extensionId);
    await waitTemplate(panel, KSB_HOST, KSB_SITE_ID);
    equal(await inTestPage(panel, KSB_HOST, "scan", KSB_SITE_ID), MULTIPLE_EXPECTED, "多选题页面扫出来的题");

    // 同一个标签页翻到下一道题（判断题）：内容脚本重新启动，模板重新加载
    await page.goto(examUrl("judge"));
    await waitTemplate(panel, KSB_HOST, KSB_SITE_ID);
    equal(await inTestPage(panel, KSB_HOST, "scan", KSB_SITE_ID), JUDGE_EXPECTED, "判断题页面扫出来的题");
  } finally {
    await ext.close();
  }
});

// T3：modules/template-manager.js 的 loadBuiltInTemplates() 或 question-bank-ui.js 的内置模板列表少了考试宝，都会让它红。
test("T3 考试宝模板：模板管理页列出 4 个内置模板，题库管理页的站点模板下拉里有「考试宝」", async () => {
  const ext = await launchExtension();
  try {
    const managerPage = await ext.context.newPage();
    await managerPage.goto(`chrome-extension://${ext.extensionId}/template-manager.html`);
    const bankPage = await ext.context.newPage();
    await bankPage.goto(`chrome-extension://${ext.extensionId}/question-bank.html`);
    // 两页的内置模板都是页面加载后异步拉取的
    await managerPage.waitForFunction(
      () => document.querySelector("#builtInList .template-card"),
      null,
      { timeout: 45000 },
    );
    await bankPage.waitForFunction(
      () => document.querySelectorAll("#siteTemplateSelect option").length > 1,
      null,
      { timeout: 45000 },
    );

    equal(
      await managerPage.evaluate(() =>
        Array.from(document.querySelectorAll("#builtInList .template-name")).map((item) =>
          item.textContent.replace(/\s+/g, " ").trim(),
        ),
      ),
      ["问卷星 内置", "腾讯问卷 内置", "问卷网 内置", "考试宝 内置"],
      "模板管理页列出的内置模板",
    );
    equal(
      await bankPage.evaluate(() =>
        Array.from(document.querySelectorAll("#siteTemplateSelect option")).map((item) => item.textContent),
      ),
      ["选择站点模板（可选）", "问卷星", "腾讯问卷", "问卷网", "考试宝"],
      "题库管理页站点模板下拉的选项",
    );
  } finally {
    await ext.close();
  }
});

// T4：modules/scanner-enhanced.js 里带 optionInput 的现有模板解析路径变了会让它红
//（选项数量、字母、文字、selector 变了，或者 element 不再是那个 input）。
// 「现有的模板相关用例全过」由整套 node tests/run.mjs 保证（A4 走的就是问卷星模板）。
test("T4 现有模板不回归：问卷星测试页用内置模板直接扫，结果和加考试宝模板之前一样", async () => {
  const ext = await launchExtension();
  try {
    await serveFixture(ext.context, "https://ks.wjx.com/**", "wjx.html");
    await openFixturePage(ext.context, "https://ks.wjx.com/vm/Template.aspx");
    const panel = await openPanel(ext.context, ext.extensionId);
    await waitTemplate(panel, "ks.wjx.com", "wjx_com");

    equal(await inTestPage(panel, "ks.wjx.com", "scan", "wjx_com"), WJX_EXPECTED, "问卷星测试页扫出来的题");
  } finally {
    await ext.close();
  }
});

// T5：templates/kaoshibao.json 的 urlPatterns / urlRegex 改宽或改窄，或者模板没登记，都会让它红。
test("T5 考试宝模板：只匹配在线考试页的网址", async () => {
  const ext = await launchExtension();
  try {
    await serveFixture(ext.context, `https://${KSB_HOST}/**`, "kaoshibao.html");
    await openFixturePage(ext.context, "https://s.kaoshibao.com/kaoshi/paper/exam/?id=1&token=x");
    const panel = await openPanel(ext.context, ext.extensionId);
    await waitTemplate(panel, KSB_HOST, KSB_SITE_ID);

    equal(
      await inTestPage(panel, KSB_HOST, "match", [
        "https://s.kaoshibao.com/kaoshi/paper/exam/?id=1&token=x",
        "https://www.kaoshibao.com/",
        "https://s.kaoshibao.com/kaoshi/paper/list/",
      ]),
      ["kaoshibao_exam", null, null],
      "三个网址各自命中的模板",
    );
  } finally {
    await ext.close();
  }
});

// T6：按文字判型对不上时如果落到「按容器选择器」兜底（填空题会被当成 single），或者扫描抛了异常，都会让它红。
test("T6 考试宝模板：题型文字对不上（填空题）时模板扫描得到 0 题、不抛异常，走「扫描」消息时回退到 AI 分析", async () => {
  const ai = await startMockAi();
  const ext = await launchExtension();
  try {
    await serveFixture(ext.context, `https://${KSB_HOST}/**`, "kaoshibao.html");
    await openFixturePage(ext.context, examUrl("blank"));
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, { ...MODEL, baseUrl: ai.url });
    await waitTemplate(panel, KSB_HOST, KSB_SITE_ID);

    equal(
      await inTestPage(panel, KSB_HOST, "scanGuarded", KSB_SITE_ID),
      { threw: false, result: { success: false, questions: [], count: 0 } },
      "在隔离环境里直接扫",
    );

    // 模拟 AI 没有设分析结果，会拒绝分析请求；这里只看它有没有被问到
    const response = await inTestPage(panel, KSB_HOST, "message", {
      action: "scan",
      config: { baseUrl: ai.url, apiKey: MODEL.apiKey, model: MODEL.model },
    });
    ok(response && response.success === false && response.count === 0, `回退到 AI 分析后的「扫描」回应（实际值：${JSON.stringify(response)}）`);
    equal(ai.requests.map((request) => request.kind), ["analyze"], "模拟 AI 收到的请求（应该只有 1 次分析请求）");
  } finally {
    await ext.close();
    await ai.close();
  }
});
