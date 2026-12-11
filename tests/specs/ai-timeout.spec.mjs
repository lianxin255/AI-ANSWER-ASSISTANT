// AT1–AT4：后台 AI 请求的超时（background.js 的 callAI）。共用 tests/fixtures/multi.html。
import http from "node:http";
import { test, waitFor } from "../lib/harness.mjs";
import { equal, ok } from "../lib/assert.mjs";
import { addCustomModel, launchExtension, openFixturePage, openPanel } from "../lib/browser.mjs";
import { questionOf, startMockAi } from "../lib/mock-ai.mjs";
import { startStaticServer } from "../lib/static-server.mjs";

const MODEL_NAME = "超时测试模型";
const API_KEY = "test-uls-8fkw";
const MODEL_ID = "timeout-model-1";

// background.js 在 service worker 上给的默认超时时长（手工核对的值）
const DEFAULT_TIMEOUT_MS = 90000;
// AT1 改短的值：默认值要等 90 秒，用例等不起
const SHORT_TIMEOUT_MS = 1500;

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
// 第 1 题没答上（请求超时），后三题照常
const STATE_FIRST_QUESTION_MISSED = {
  checked: [
    ["q1-a", false],
    ["q1-b", false],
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
// 四道题都没答上：页面和答题前一模一样
const STATE_NOTHING_ANSWERED = { checked: OPTION_IDS.map((id) => [id, false]), q3: "", q4: "" };

const PANEL_READY = { questionCount: "4", answeredCount: "4", startButtonText: "开始自动答题" };
const PANEL_DONE_WITH_THREE = { questionCount: "4", answeredCount: "3", startButtonText: "开始自动答题" };
const PANEL_DONE_WITH_NONE = { questionCount: "4", answeredCount: "0", startButtonText: "开始自动答题" };

// 非 2xx 的提示文案：照 background.js 里现有的写死
const ERROR_STATUSES = [
  [401, "API Key无效，请检查配置"],
  [429, "API请求过于频繁，请稍后重试"],
];

// 扫描一次、四道题各答一次
const SCAN_THEN_ANSWER = ["analyze", "answer", "answer", "answer", "answer"];

const kinds = (requests) => requests.map((request) => request.kind);
const answerRequests = (requests) => requests.filter((request) => request.kind === "answer");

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

/** 等整轮答题收尾：已答数到了，并且面板收到「完成」把按钮复原；到了再读一遍核对 */
async function waitPanelFinished(panel, expected, label) {
  await waitFor(
    async () => {
      const state = await readPanel(panel);
      return (
        state.answeredCount === expected.answeredCount && state.startButtonText === expected.startButtonText
      );
    },
    { timeout: 45000, label },
  );
  equal(await readPanel(panel), expected, label);
}

/** 面板日志里的各行 */
function readPanelLog(panel) {
  return panel.evaluate(() =>
    Array.from(document.querySelectorAll("#logContent .log-item")).map((item) =>
      item.innerText.replace(/\s+/g, " ").trim(),
    ),
  );
}

/** 面板日志里含这段文字的那一行，等到它出现 */
function waitPanelLog(panel, text, timeout, label) {
  return waitFor(
    async () => (await readPanelLog(panel)).find((item) => item.includes(text)) || false,
    { timeout, label },
  );
}

/** 在面板上点「扫描」：只识别，不答题。等这次扫描收尾了才返回，之后才轮到点「开始自动答题」。
 *  收尾的信号是面板日志里多出一条「扫描完成: N 题」：它是面板收到内容脚本的回话之后才写的，
 *  题数、「开始自动答题」按钮也是那一段里才更新。 */
async function scanFromPanel(panel) {
  const countScans = async () => (await readPanelLog(panel)).filter((item) => /扫描完成: \d+ 题/.test(item)).length;
  const scansBefore = await countScans();
  await panel.click("#scanBtn");
  await waitFor(async () => (await countScans()) > scansBefore, {
    timeout: 45000,
    label: "面板这次扫描收尾（日志里多了一条「扫描完成」）",
  });
}

/** 面板日志里每道题的处理失败：[[题号, 提示], ...] */
async function readFailureLines(panel) {
  return (await readPanelLog(panel)).flatMap((item) => {
    const match = item.match(/第 (\d+) 题处理失败: (.*)$/);
    return match ? [[Number(match[1]), match[2]]] : [];
  });
}

/** 扩展的 service worker。它闲置久了会被浏览器回收：先从面板发一条消息把它叫醒，再等到它在 */
async function serviceWorker(ext, panel) {
  await panel.evaluate(() => chrome.runtime.sendMessage({ action: "getTabId" }));
  return waitFor(() => ext.context.serviceWorkers()[0] || false, {
    timeout: 45000,
    label: "扩展的 service worker 就位",
  });
}

/** 在 service worker 上把超时时长改成 ms，读到新值才算改上 */
async function overrideTimeout(ext, panel, ms) {
  const worker = await serviceWorker(ext, panel);
  const value = await worker.evaluate((ms) => {
    self.aiRequestTimeoutMs = ms;
    return self.aiRequestTimeoutMs;
  }, ms);
  equal(value, ms, "service worker 上的超时时长（毫秒）");
}

/** service worker 上现在的超时时长（毫秒） */
async function readWorkerTimeout(ext, panel) {
  const worker = await serviceWorker(ext, panel);
  return worker.evaluate(() => self.aiRequestTimeoutMs);
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    req.on("data", (chunk) => chunks.push(chunk));
    req.on("end", () => resolve(Buffer.concat(chunks).toString("utf8")));
    req.on("error", reject);
  });
}

function sendJson(res, status, payload) {
  const body = JSON.stringify(payload);
  res.writeHead(status, {
    "Content-Type": "application/json",
    "Content-Length": Buffer.byteLength(body),
  });
  res.end(body);
}

/** 一条 OpenAI 兼容的应答，content 是「模型」返回的正文 */
function completion(model, content) {
  return {
    id: "chatcmpl-local",
    object: "chat.completion",
    created: Math.floor(Date.now() / 1000),
    model,
    choices: [{ index: 0, message: { role: "assistant", content }, finish_reason: "stop" }],
    usage: { prompt_tokens: 1, completion_tokens: 1, total_tokens: 2 },
  };
}

/** 只给 AT1 / AT3 / AT4 用的最小模拟 AI。tests/lib 的模拟 AI 只会「延迟回」和「报错」，
 *  没有「一直不回」「回一半挂住」的模式，所以这里自己起一个。
 *  分析请求回 analyze；答题请求按 answers 队列依次取用，每一项是：
 *    手写的答案对象       —— 200 回给它
 *    { hang: "headers" }  —— 收下请求后一直不回包
 *    { hang: "body" }     —— 回了 200 的响应头和半个响应体后挂住
 *    { status: 401 }      —— 回这个状态码
 *  队列用完的答题请求回 500。 */
async function startLocalAi({ analyze, answers = [] }) {
  const requests = [];
  // 挂住的那个请求：什么时候到的，浏览器什么时候把连接断开（请求被中止时会断）
  const hung = { request: null, receivedAt: null, closedAt: null };
  let queue = [...answers];

  const server = http.createServer((req, res) => {
    readBody(req)
      .then((body) => {
        const payload = JSON.parse(body || "{}");
        const messages = Array.isArray(payload.messages) ? payload.messages : [];
        const system = messages.find((item) => item.role === "system")?.content || "";
        const user = [...messages].reverse().find((item) => item.role === "user")?.content || "";
        const kind = system.includes("结构分析") ? "analyze" : "answer";
        const request = { kind, model: payload.model, prompt: user };
        requests.push(request);

        if (kind === "analyze") {
          sendJson(res, 200, completion(payload.model, JSON.stringify(analyze)));
          return;
        }

        const item = queue.shift() || null;
        if (item && item.hang) {
          if (item.hang === "body") {
            // 响应头（200）和半个响应体先发出去，剩下的不发了
            const half = JSON.stringify(
              completion(payload.model, JSON.stringify({ type: "fill", answer: "只发一半" })),
            );
            res.writeHead(200, { "Content-Type": "application/json" });
            res.write(half.slice(0, Math.ceil(half.length / 2)));
          }
          hung.request = request;
          hung.receivedAt = Date.now();
          req.socket.on("close", () => {
            hung.closedAt = Date.now();
          });
          return; // 之后一直不回
        }
        if (!item) {
          sendJson(res, 500, { error: { message: "答题队列已用完" } });
        } else if (item.status) {
          sendJson(res, item.status, { error: { message: `用例要求回 ${item.status}` } });
        } else {
          sendJson(res, 200, completion(payload.model, JSON.stringify(item)));
        }
      })
      .catch((error) => {
        // 响应头已经发出去的，直接把连接断掉
        if (res.headersSent) {
          res.destroy();
          return;
        }
        sendJson(res, 400, { error: { message: error.message } });
      });
  });

  await new Promise((resolve) => server.listen(0, "127.0.0.1", resolve));
  const { port } = server.address();

  return {
    url: `http://127.0.0.1:${port}/v1`,
    requests,
    hung,
    async close() {
      // 那个挂住的请求还占着连接：先全部断掉，不然 close() 要等到它超时
      server.closeAllConnections();
      await new Promise((resolve) => server.close(resolve));
    },
  };
}

test("AT1 AI 请求超时：第 1 题的请求一直不回包，超时时长改成 1500 毫秒后这一题按超时失败，后面的题照常答完", async () => {
  const server = await startStaticServer();
  // 第 1 个答题请求一直不回包，后 3 个照常
  const ai = await startLocalAi({
    analyze: ANALYZE_RESULT,
    answers: [{ hang: "headers" }, ...ANSWERS.slice(1)],
  });
  const ext = await launchExtension();
  const page = await openFixturePage(ext.context, `${server.url}/multi.html`);
  const panel = await openPanel(ext.context, ext.extensionId);
  await addCustomModel(panel, { name: MODEL_NAME, baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
  const teardown = async () => {
    await ext.close();
    await ai.close();
    await server.close();
  };
  try {
    // 点扫描之前的最后一步才改：service worker 一旦重启，这个值就回到默认的 90000
    await overrideTimeout(ext, panel, SHORT_TIMEOUT_MS);

    await scanFromPanel(panel);
    await panel.click("#startBtn");
    await waitFor(() => ai.hung.receivedAt !== null, {
      timeout: 30000,
      label: "第 1 个答题请求到达一直不回的模拟 AI",
    });

    // 这条请求一直不回：到点之后，面板日志里是这一题的超时失败
    const line = await waitPanelLog(
      panel,
      "超时",
      10000,
      "挂起的请求到了以后 10 秒内，面板日志里出现「超时」",
    );
    ok(line.includes("第 1 题处理失败"), `超时这一行说的是第 1 题处理失败（实际：${line}）`);
    const shortSeconds = SHORT_TIMEOUT_MS / 1000;
    ok(
      line.includes(`${shortSeconds} 秒`),
      `超时文案里写的是改短后的 ${shortSeconds} 秒，说明生效的是这个值（实际：${line}）`,
    );

    // 请求被中止时，浏览器把这条连接断开
    await waitFor(() => ai.hung.closedAt !== null, { timeout: 5000, label: "浏览器断开挂起的那条连接" });

    // 后面的题照常答完，整轮正常收尾
    await waitPanelFinished(panel, PANEL_DONE_WITH_THREE, "后面的题答完、面板收到「完成」");
    equal(await readPageState(page), STATE_FIRST_QUESTION_MISSED, "页面上的作答状态：第 1 题没动，后三题填对");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "模拟 AI 收到的请求：分析 1 次、答题 4 次，没有重发");
    equal(answerRequests(ai.requests).map(questionOf), QUESTION_TEXTS, "4 次答题请求问的题目顺序");
    equal(questionOf(ai.hung.request), QUESTION_TEXTS[0], "一直不回的是第 1 题的答题请求");
    equal(
      (await readPanelLog(panel)).filter((item) => item.includes("处理失败")),
      [line],
      "面板日志里「处理失败」只有超时这一行",
    );
  } finally {
    await teardown();
  }
});

test("AT2 AI 请求超时：默认时长是 90000 毫秒，不碰它时固定测试页扫描加答题全部成功", async () => {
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
  try {
    // 只读不改：整个用例不碰这个值
    equal(await readWorkerTimeout(ext, panel), DEFAULT_TIMEOUT_MS, "service worker 上的默认超时时长（毫秒）");

    ai.setAnalyze(ANALYZE_RESULT);
    ai.setAnswers(ANSWERS);

    await scanFromPanel(panel);
    await panel.click("#startBtn");
    await waitPanelFinished(panel, PANEL_READY, "扫描加答题全部收尾");

    equal(await readPageState(page), STATE_ALL_ANSWERED, "答完以后 8 个选项的勾选状态和两个填空");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "模拟 AI 收到的请求");
    equal(answerRequests(ai.requests).map(questionOf), QUESTION_TEXTS, "4 次答题请求问的题目顺序");
    equal(
      (await readPanelLog(panel)).filter((item) => item.includes("处理失败") || item.includes("超时")),
      [],
      "面板日志里没有处理失败、也没有超时",
    );
    equal(
      await readWorkerTimeout(ext, panel),
      DEFAULT_TIMEOUT_MS,
      "跑完以后 service worker 上的超时时长还是默认值",
    );
  } finally {
    await teardown();
  }
});

// 流程同 AT1，只是第 1 个答题请求换了挂法：响应头已经到了，响应体一直读不完
test("AT3 AI 请求超时：第 1 题的请求回了响应头、响应体只发一半就挂住，超时时长改成 1500 毫秒后这一题按超时失败，后面的题照常答完", async () => {
  const server = await startStaticServer();
  const ai = await startLocalAi({
    analyze: ANALYZE_RESULT,
    answers: [{ hang: "body" }, ...ANSWERS.slice(1)],
  });
  const ext = await launchExtension();
  const page = await openFixturePage(ext.context, `${server.url}/multi.html`);
  const panel = await openPanel(ext.context, ext.extensionId);
  await addCustomModel(panel, { name: MODEL_NAME, baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
  const teardown = async () => {
    await ext.close();
    await ai.close();
    await server.close();
  };
  try {
    // 点扫描之前的最后一步才改：service worker 一旦重启，这个值就回到默认的 90000
    await overrideTimeout(ext, panel, SHORT_TIMEOUT_MS);

    await scanFromPanel(panel);
    await panel.click("#startBtn");
    await waitFor(() => ai.hung.receivedAt !== null, {
      timeout: 30000,
      label: "第 1 个答题请求到达发一半就挂住的模拟 AI",
    });

    // 响应头已经到了，响应体读不完：到点之后，面板日志里同样是这一题的超时失败
    const line = await waitPanelLog(
      panel,
      "超时",
      10000,
      "挂住的请求到了以后 10 秒内，面板日志里出现「超时」",
    );
    ok(line.includes("第 1 题处理失败"), `超时这一行说的是第 1 题处理失败（实际：${line}）`);
    const shortSeconds = SHORT_TIMEOUT_MS / 1000;
    ok(
      line.includes(`${shortSeconds} 秒`),
      `超时文案里写的是改短后的 ${shortSeconds} 秒，说明生效的是这个值（实际：${line}）`,
    );

    // 请求被中止时，浏览器把这条连接断开
    await waitFor(() => ai.hung.closedAt !== null, { timeout: 5000, label: "浏览器断开挂住的那条连接" });

    // 后面的题照常答完，整轮正常收尾
    await waitPanelFinished(panel, PANEL_DONE_WITH_THREE, "后面的题答完、面板收到「完成」");
    equal(await readPageState(page), STATE_FIRST_QUESTION_MISSED, "页面上的作答状态：第 1 题没动，后三题填对");
    equal(kinds(ai.requests), SCAN_THEN_ANSWER, "模拟 AI 收到的请求：分析 1 次、答题 4 次，没有重发");
    equal(answerRequests(ai.requests).map(questionOf), QUESTION_TEXTS, "4 次答题请求问的题目顺序");
    equal(questionOf(ai.hung.request), QUESTION_TEXTS[0], "发一半就挂住的是第 1 题的答题请求");
    equal(
      (await readPanelLog(panel)).filter((item) => item.includes("处理失败")),
      [line],
      "面板日志里「处理失败」只有超时这一行",
    );
  } finally {
    await teardown();
  }
});

test("AT4 AI 请求超时：接口回 401、429 时面板日志里是原来的提示（非 2xx 处理挪进回调后不回归）", async () => {
  for (const [status, message] of ERROR_STATUSES) {
    const server = await startStaticServer();
    const ai = await startLocalAi({
      analyze: ANALYZE_RESULT,
      answers: Array.from({ length: 4 }, () => ({ status })),
    });
    const ext = await launchExtension();
    const page = await openFixturePage(ext.context, `${server.url}/multi.html`);
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, { name: MODEL_NAME, baseUrl: ai.url, apiKey: API_KEY, model: MODEL_ID });
    const teardown = async () => {
      await ext.close();
      await ai.close();
      await server.close();
    };
    try {
      await scanFromPanel(panel);
      await panel.click("#startBtn");
      // 面板一开始就是「已答 0」：先等 4 个答题请求都到了，再等这一轮收尾
      await waitFor(() => answerRequests(ai.requests).length === 4, {
        timeout: 30000,
        label: `接口回 ${status}：4 个答题请求都到了模拟 AI`,
      });
      await waitPanelFinished(panel, PANEL_DONE_WITH_NONE, `接口回 ${status}：四道题都以失败收场`);
      equal(
        await readFailureLines(panel),
        [1, 2, 3, 4].map((index) => [index, message]),
        `接口回 ${status} 时每道题的失败提示`,
      );
      equal(await readPageState(page), STATE_NOTHING_ANSWERED, `接口回 ${status}：页面和答题前一模一样`);
    } finally {
      await teardown();
    }
  }
});
