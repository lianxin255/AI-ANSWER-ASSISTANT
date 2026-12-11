// Content Script - 题目识别和自动答题

(function () {
  "use strict";

  // 一次性加载守卫：面板发现页面没有内容脚本时会按文件再注入一次，重复的那份不能再挂一遍监听
  if (window.__aiAnswerAssistantLoaded) return;
  window.__aiAnswerAssistantLoaded = true;

  // State
  let questions = [];
  let answeredCount = 0;
  let isRunning = false;
  let config = null;
  let answerStrategy = "local_first";
  // 页面标记（高亮当前题、答完打绿框）开不开；跟着存储里的 pageMarks 走
  let pageMarksEnabled = true;
  // 每次重新读开关就加一，用来丢掉过期的读取结果
  let pageMarksVersion = 0;
  // 被标记过的元素 → 动它之前各内联样式的值
  const markedElements = new Map();
  // 快捷键：和面板设置里录的保持一致，改了不用刷新页面
  let hotkeys = { ...AppSettings.DEFAULT_HOTKEYS };
  // 每次重新读快捷键就加一，用来丢掉过期的读取结果
  let hotkeysVersion = 0;
  // 正在扫描：连按快捷键不会并排扫两遍
  let isScanning = false;
  // 运行代际号：每开始一轮加一，暂停也会加一，让还在跑的那一轮作废
  let currentRunId = 0;
  // 还没退完的那一轮答题：暂停后马上又开始时，新的一轮要等它退完
  let activeRunPromise = null;
  // 页面小提示的节点和它的定时器
  let pageToastElement = null;
  let pageToastTimer = null;
  // 本页所在标签页的 id：续答记录按标签页区分，存在 autoNext:<tabId>。
  // 启动时不问（免得每个页面都唤醒后台）：存储里有续答记录要接手、或者翻页要写记录时才问；拿不到就不做续答，也不写记录
  let myTabId = null;
  // 自动答题流程的状态（跨页累计）：不在流程里时是 null；手动暂停或正常结束时清空。
  // 出错停住、核对不过停住时保留：点「开始」从停住的那一页接着走
  let autoFlow = null;
  // 本页这一轮的作答情况：有没有出错、几题没答上、填过几次、翻页前的页面指纹。每页答题开始时重置
  let pageRun = null;
  // 模板系统初始化的那次请求：扫描之前先等它（最多等一小会儿）
  let templateReadyPromise = null;

  // ④ 一页一道题（自动点下一题）的时间参数
  const AUTO_NEXT = {
    MAX_PAGES: 200, // 翻满就停
    PICKUP_MS: 20000, // 点了下一题后，新页面这么久没接手，记录作废
    READY_MS: 15000, // 翻页后最多等这么久让题目出现
    CHANGE_MS: 8000, // 点了下一题后页面这么久没变就停
    BUTTON_MS: 2000, // 答完后最多等这么久让「下一题」变成可点
    NO_BUTTON_MS: 500, // 页面上从头就没有带「下一题」字样的元素时只等这么久（多题页答完不留空等）
    BUTTON_POLL_MS: 200, // 等「下一题」的时候多久看一次
    QUIET_MS: 1500, // 文档这么久没有任何变化，就算渲染完了
    RESCAN_MS: 2000, // 翻过去没扫到题，等这么久再扫一次
    TEMPLATE_WAIT_MS: 2000, // 等模板系统初始化最多这么久，超时照常扫描
    SCAN_WAIT_MS: 5000, // 别的扫描还在跑时最多等它这么久
    POLL_MS: 300, // 等题目出现、等页面变化的时候多久看一次页面
    // 「下一题」按钮的文案，不分大小写；模板自带 nextLabels 时用模板的
    LABELS: ["下一题", "下一道", "下一问", "下一页", "下一步", "next"],
    // 带这些字眼的按钮任何情况下都不点
    FORBIDDEN: /交卷|提交|完成|确定/,
  };
  // 续答记录在 chrome.storage.local 里的键前缀，后面接标签页 id
  const AUTO_SESSION_PREFIX = "autoNext:";
  // 算「可点」的元素：按钮、链接、带 role 的、按钮类的 input
  const CLICKABLE_SELECTOR = 'button, a, [role="button"], input[type="button"], input[type="submit"]';
  // 能在页面上留下作答痕迹的控件
  const ANSWER_CONTROL_SELECTOR =
    'input[type="radio"], input[type="checkbox"], input[type="text"], input[type="number"], textarea';
  // 算题目指纹时不算这些元素里的字：按钮、链接、表单控件上的字（「下一题」「3/40」这类）不是题面，
  // 翻到末页时会多出来少掉，不能因为它们变了就当成换了题
  const FINGERPRINT_SKIP_SELECTOR = "button, a, input, select, textarea, script, style, noscript, template";

  const ANSWER_STRATEGY = {
    LOCAL_FIRST: "local_first",
    AI_ONLY: "ai_only",
    LOCAL_ONLY: "local_only",
  };

  // Question selectors for common exam platforms
  const QUESTION_SELECTORS = [
    // 通用选择器
    ".question",
    ".question-item",
    ".exam-question",
    ".test-question",
    ".quiz-question",
    '[class*="question"]',
    '[class*="Question"]',
    // 题目容器
    ".problem",
    ".problem-item",
    ".exercise",
    ".exercise-item",
    // 表单题目
    "form .item",
    "form .form-item",
    // 列表题目
    ".question-list > li",
    ".question-list > div",
    "ol.questions > li",
    "ul.questions > li",
  ];

  // Option selectors
  const OPTION_SELECTORS = [
    'input[type="radio"]',
    'input[type="checkbox"]',
    ".option",
    ".choice",
    ".answer-option",
    '[class*="option"]',
    '[class*="choice"]',
    "label",
  ];

  // Fill-in-the-blank selectors
  const FILL_SELECTORS = [
    'input[type="text"]',
    "input:not([type])",
    "textarea",
    ".blank",
    ".fill-blank",
    '[class*="blank"]',
    '[contenteditable="true"]',
  ];

  // AI分析得到的选择器缓存
  let aiDetectedSelectors = null;

  // Message listener
  chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
    switch (message.action) {
      case "scan":
        config = message.config;
        handleScan(sendResponse);
        return true; // 保持消息通道开放用于异步响应
      case "start":
        config = message.config;
        startAnswering();
        sendResponse({ success: true });
        break;
      case "stop":
        stopAnswering();
        sendResponse({ success: true });
        break;
      case "getStatus": {
        // isScanning 只在扫描中带上：没在扫描时保持原来的回话形状，
        // 既有用例按 { questionCount, answeredCount, isRunning } 整体比对
        const status = {
          questionCount: questions.length,
          answeredCount,
          isRunning,
        };
        if (isScanning) status.isScanning = true;
        sendResponse(status);
        break;
      }
      case "answerOne":
        // 面板的「答一题」：立刻回话。配置由内容脚本自己读（用的是现在的模型），结果靠状态推送和日志告诉面板
        answerOne().catch((error) => {
          console.warn("[AI答题助手] 面板的「答一题」失败:", error);
        });
        sendResponse({ success: true });
        break;
    }
    return true;
  });

  // 重新读快捷键；读失败就保持现在的，过期的读取结果直接丢掉
  async function refreshHotkeys() {
    const version = ++hotkeysVersion;
    try {
      const stored = await AppSettings.getHotkeys();
      if (version === hotkeysVersion) {
        hotkeys = stored;
      }
    } catch (e) {
      console.warn("[AI答题助手] 读取快捷键失败，保持当前设置:", e);
    }
  }

  // 网页里的快捷键。挂在 window 的捕获阶段，比网站自己的监听先拿到事件
  function onHotkey(event) {
    // 扩展重载 / 更新后，这一份脚本成了孤儿：再调 chrome.* 只会抛
    // "Extension context invalidated"，而且它会先把按键吃掉，新注入的脚本永远收不到。
    // 所以要在拦下按键之前发现，然后自己退场，把快捷键让给新脚本
    if (!chrome.runtime?.id) {
      console.warn("[AI答题助手] 扩展已重载，这份脚本失效，快捷键交给新脚本");
      window.removeEventListener("keydown", onHotkey, true);
      return;
    }

    // 长按重复、输入法组字中，或者焦点在输入框里（那是在打字）：不当快捷键，事件原样放行
    if (AppSettings.isIgnoredEvent(event) || AppSettings.isIgnoredTarget(event.target)) return;

    const scanMatch = AppSettings.matchesHotkey(event, hotkeys.scan);
    const toggleMatch = AppSettings.matchesHotkey(event, hotkeys.toggle);
    const singleMatch = AppSettings.matchesHotkey(event, hotkeys.single);
    if (!scanMatch && !toggleMatch && !singleMatch) return;

    // 这个按键归扩展：网站绑在同一个键上的监听不能被执行
    event.preventDefault();
    event.stopPropagation();
    event.stopImmediatePropagation();

    // 几个键设成一样时：扫描优先，其次是开始 / 暂停，最后是答一题
    if (scanMatch) {
      if (isRunning || isScanning) return;
      // 同上：事件监听里接不到 Promise 的拒绝
      scanOnly().catch((error) => {
        console.warn("[AI答题助手] 快捷键扫描失败:", error);
      });
      return;
    }
    if (toggleMatch) {
      // 事件监听里接不到 Promise 的拒绝：读配置这类步骤出了错，在这里收住
      toggleHotkey().catch((error) => {
        console.warn("[AI答题助手] 快捷键处理失败:", error);
      });
      return;
    }
    // 事件监听里接不到 Promise 的拒绝：读配置这类步骤出了错，在这里收住
    answerOne().catch((error) => {
      console.warn("[AI答题助手] 答一题失败:", error);
    });
  }

  // 开始 / 暂停键：和面板上的那个按钮一个意思
  async function toggleHotkey() {
    if (isRunning) {
      stopAnswering();
      showPageToast("已暂停");
      return;
    }
    if (isScanning) return;

    if (questions.length === 0) {
      // 还没扫描过：先扫再答
      await scanAndAnswer();
      return;
    }

    // 页内换了题（没刷新）：手上的题目列表是上一题的，元素已经不在文档里。先重新扫描再答
    if (!findFirstValidElement(questions[0]) || !findFirstValidElement(questions[0]).isConnected) {
      await scanAndAnswer();
      return;
    }

    // 续答也用当前的模型
    config = await AppSettings.getActiveConfig();
    showPageToast("开始答题");
    startAnswering();
  }

  // 快捷键触发的扫描：只识别，不答题。扫到就报题数，答不答由用户再按开始键决定
  async function scanOnly() {
    // 从读配置起就算「正在扫描」，连按两下不会并排跑两次
    isScanning = true;
    // 一开始就告诉面板：扫描期间它的三个动作按钮都要置灰
    notifyStateChange();
    try {
      config = await AppSettings.getActiveConfig();
      const result = await runScan();
      if (!result.success || result.count === 0) {
        showPageToast("未发现题目");
        return;
      }
      showPageToast(`发现 ${result.count} 道题`);
    } catch (error) {
      console.warn("[AI答题助手] 快捷键扫描失败:", error);
      showPageToast("扫描失败");
    } finally {
      isScanning = false;
      notifyStateChange();
    }
  }

  // 扫描，扫到题就接着答题。开始 / 暂停键在还没扫过的页面上走这里
  async function scanAndAnswer() {
    isScanning = true;
    notifyStateChange();
    try {
      config = await AppSettings.getActiveConfig();
      const result = await runScan();
      if (!result.success || result.count === 0) {
        showPageToast("未发现题目");
        return;
      }
      // 扫描已经结束，接着开始答题：先退出「扫描中」，startAnswering 的守卫才不会把这一轮挡掉
      isScanning = false;
      startAnswering();
    } catch (error) {
      console.warn("[AI答题助手] 快捷键扫描失败:", error);
      showPageToast("扫描失败");
    } finally {
      isScanning = false;
      notifyStateChange();
    }
  }

  // 答一题（⌥Q、面板的「答一题」）：只处理本页第一道没答上的题，答完就停，不翻页。
  // 答的这一道和自动答题走同一个 answerLoop，只是循环只走一步。
  // 它是一轮很短的「运行」：进行中面板显示运行态，能被面板的暂停和开始 / 暂停键打断；结束后回到未运行，不发「完成」，
  // 停住等用户处理的自动流程（出错停住）原样留着
  async function answerOne() {
    // 自动答题运行中、扫描进行中：忽略。
    // 连按两下时第二下也在这里被挡住：第一下在第一次 await 之前就调了 beginRun 占住运行态
    if (isRunning || isScanning) return;

    // 本页的题都答完了、题还在页面上：不用再扫
    if (!scannedQuestionsStale() && questions.every((question) => question.answered)) {
      reportAnswerOne("info", "本页的题都答完了");
      return;
    }

    const runId = beginRun();
    try {
      // 没扫过、或者页内换了题：先扫描（只扫不答）
      if (scannedQuestionsStale()) {
        const scanned = await scanCurrentPage(runId);
        if (!runActive(runId)) return;
        if (!scanned.success || scanned.count === 0) {
          reportAnswerOne("warning", "未发现题目");
          return;
        }
      }

      // 用现在的模型
      config = await AppSettings.getActiveConfig();
      if (!runActive(runId)) return;

      // 刚被暂停的那一轮可能还没退完：等它退完（在途的答案回来照样会填到页面上），免得同一道题答两遍
      const previousRun = activeRunPromise;
      if (previousRun) {
        await previousRun.catch(() => {});
        if (!runActive(runId)) return;
      }

      // 等上一轮的时候页面可能已经换题（选完自动跳题的站点）：等完再判一次，题换了就重新扫描，
      // 免得拿着上一题的列表空转，把眼前没答的新题说成「本页的题都答完了」
      if (scannedQuestionsStale()) {
        const scanned = await scanCurrentPage(runId);
        if (!runActive(runId)) return;
        if (!scanned.success || scanned.count === 0) {
          reportAnswerOne("warning", "未发现题目");
          return;
        }
      }

      let result = null;
      const run = answerLoop(runId, {
        maxAnswers: 1,
        onResult: (value) => {
          result = value;
        },
      });
      activeRunPromise = run;
      const summary = await run;

      // 被暂停、被新一轮顶替：这一轮不再报结果
      if (!runActive(runId)) return;
      if (result && result.answered) {
        reportAnswerOne("success", `已答第 ${result.index + 1} 题`);
      } else if (result && result.answerNotOnPage) {
        reportAnswerOne("warning", `第 ${result.index + 1} 题的答案没有填到页面上，可以再按一次重试`);
      } else if (result) {
        reportAnswerOne("warning", `第 ${result.index + 1} 题没拿到答案，可以再按一次重试`);
      } else if (summary && summary.handled === 0 && summary.skipped > 0) {
        // 这一轮一道题都没处理（有题处理过 onResult 就不会是 null），全是因为「仅题库」里没有：照实说，不提重试
        reportAnswerOne("info", "剩下的题都不在题库里");
      } else {
        // 等上一轮的时候，剩下的题已经被它答完了
        reportAnswerOne("info", "本页的题都答完了");
      }
    } catch (error) {
      console.warn("[AI答题助手] 答一题出错:", error);
      if (runActive(runId)) reportAnswerOne("error", "答一题出错，可以再按一次重试");
    } finally {
      // 没被打断的这一轮自己收尾：回到未运行。autoFlow 不动（停住的流程留着），也不发「完成」
      if (runActive(runId)) {
        isRunning = false;
        notifyStateChange();
      }
    }
  }

  // 答一题的结果：面板日志和页面小提示同一句
  function reportAnswerOne(level, text) {
    sendLog(level, text);
    showPageToast(text);
  }

  // 手上的题目列表还能不能用；不能用的（没扫过、页内换了题）要先扫描
  function scannedQuestionsStale() {
    if (questions.length === 0) return true;
    // 这道题扫到的元素已经全不在文档里（页面原地重画过、或者换了题）
    const detached = (question) => {
      const elements = questionElements(question);
      return elements.length > 0 && elements.every((element) => !element.isConnected);
    };
    // 有没答的题，它的元素已经全不在了：这一道没法答
    if (questions.some((question) => !question.answered && detached(question))) return true;
    if (!questions.every(detached)) return false;
    // 扫到的元素全不在了，但题都答过：页面上的题面还和刚答完时一模一样，是网站答完重画了一遍，不算换题
    const sameQuestions = pageRun && pageRun.fingerprint && pageRun.fingerprint === pageFingerprint();
    return !sameQuestions;
  }

  // 处理面板发来的扫描请求
  async function handleScan(sendResponse) {
    let result;
    try {
      result = await scanExclusively();
    } catch (error) {
      result = { success: false, count: 0, message: error.message };
    }
    sendResponse(result);
  }

  // 同一时间只跑一个扫描：正在扫描时再触发，直接回「正在扫描」
  async function scanExclusively() {
    if (isScanning) {
      return { success: false, count: 0, message: "正在扫描中，请稍候" };
    }
    isScanning = true;
    notifyStateChange();
    try {
      return await runScan();
    } finally {
      isScanning = false;
      notifyStateChange();
    }
  }

  // 扫描一次。扫到题 → { success: true, count }；没扫到 → success false、count 0；
  // 扫描过程出了错 → 记日志后把错误抛出去，由调用方决定怎么收场
  async function runScan() {
    if (!config) {
      return { success: false, count: 0, message: "请先配置API" };
    }

    // 模板是异步加载的：整页跳转刚过来那一下可能还没加载完。先等它一下（最多等 2 秒），超时照常往下走
    if (templateReadyPromise) {
      await Promise.race([templateReadyPromise, sleep(AUTO_NEXT.TEMPLATE_WAIT_MS)]);
    }

    // 步骤1: 尝试匹配站点模板
    sendLog("info", "正在匹配站点模板...");
    const template = window.siteMatcher.matchTemplate(window.location.href);

    if (template) {
      sendLog("info", `已匹配到站点模板: ${template.siteName}`);

      try {
        // 使用模板扫描
        const scanner = new window.EnhancedScanner();
        const result = scanner.scanWithTemplate(template);

        if (result.success && result.count > 0) {
          // 模板扫描成功
          questions = result.questions;
          answeredCount = 0;
          updateStats();

          sendLog("success", `使用模板扫描成功，发现 ${result.count} 道题目`);

          // 更新模板统计
          await window.templateManager.updateStats(template.siteId, "success");

          return { success: true, count: result.count, message: "" };
        } else {
          // 模板扫描失败，回退到AI分析
          sendLog("warning", `模板扫描失败，回退到AI分析...`);
          await window.templateManager.updateStats(template.siteId, "fail");
        }
      } catch (error) {
        sendLog("error", `模板扫描出错: ${error.message}，回退到AI分析`);
        await window.templateManager.updateStats(template.siteId, "fail");
      }
    } else {
      sendLog("info", "未找到匹配的站点模板，使用AI分析...");
    }

    // 步骤2: 使用AI分析（无模板或模板失败时）
    sendLog("info", "正在使用AI分析页面结构，请耐心等待...");

    try {
      const aiResult = await analyzePageWithAI();
      if (aiResult && aiResult.success) {
        aiDetectedSelectors = aiResult.selectors;
        const count = scanWithAISelectors(aiResult);
        if (count > 0) {
          sendLog("success", `AI分析成功，发现 ${count} 道题目`);
          return { success: true, count, message: "" };
        }
        sendLog("warning", "AI分析完成，但未能定位到题目元素");
        return { success: false, count: 0, message: "未能定位到题目元素" };
      }
      sendLog("warning", "AI分析未发现题目");
      return { success: false, count: 0, message: "未发现题目" };
    } catch (error) {
      sendLog("error", `AI分析失败: ${error.message}`);
      throw error;
    }
  }

  // Scan for questions on the page
  function scanQuestions() {
    questions = [];
    answeredCount = 0;

    // Try each selector
    for (const selector of QUESTION_SELECTORS) {
      try {
        const elements = document.querySelectorAll(selector);
        if (elements.length > 0) {
          elements.forEach((el, index) => {
            const question = parseQuestion(el, index);
            if (question) {
              questions.push(question);
            }
          });
          if (questions.length > 0) break;
        }
      } catch (e) {
        console.log("Selector error:", selector, e);
      }
    }

    // If no questions found with selectors, try heuristic detection
    if (questions.length === 0) {
      questions = detectQuestionsHeuristically();
    }

    // Remove duplicates
    questions = removeDuplicates(questions);

    sendLog("info", `扫描完成，发现 ${questions.length} 道题目`);
    updateStats();

    return questions.length;
  }

  // Parse a question element
  function parseQuestion(element, index) {
    const question = {
      index,
      element,
      type: null,
      text: "",
      options: [],
      inputs: [],
      answered: false,
    };

    // Get question text
    const textElements = element.querySelectorAll(
      "p, span, div, h1, h2, h3, h4, h5, h6"
    );
    let questionText = "";

    // Try to find the main question text
    const titleEl = element.querySelector(
      '.title, .question-title, .question-text, .stem, [class*="title"], [class*="stem"]'
    );
    if (titleEl) {
      questionText = titleEl.textContent.trim();
    } else {
      // Get first meaningful text
      for (const el of textElements) {
        const text = el.textContent.trim();
        if (text.length > 10 && !text.match(/^[A-D][\.\、\s]/)) {
          questionText = text;
          break;
        }
      }
    }

    if (!questionText) {
      questionText = element.textContent.trim().substring(0, 500);
    }

    question.text = cleanText(questionText);

    // Detect question type and get options/inputs
    const radios = element.querySelectorAll('input[type="radio"]');
    const checkboxes = element.querySelectorAll('input[type="checkbox"]');
    const textInputs = element.querySelectorAll(
      'input[type="text"], input:not([type]), textarea'
    );

    if (radios.length > 0) {
      question.type = "single";
      question.options = parseOptions(element, radios);
    } else if (checkboxes.length > 0) {
      question.type = "multiple";
      question.options = parseOptions(element, checkboxes);
    } else if (textInputs.length > 0) {
      question.type = "fill";
      question.inputs = Array.from(textInputs);
    } else {
      // Try to detect from text
      if (
        question.text.includes("多选") ||
        question.text.includes("多项选择")
      ) {
        question.type = "multiple";
      } else if (
        question.text.includes("单选") ||
        question.text.includes("单项选择")
      ) {
        question.type = "single";
      } else if (
        question.text.includes("填空") ||
        question.text.includes("____") ||
        question.text.includes("___")
      ) {
        question.type = "fill";
      }

      // Try to find clickable options
      const optionEls = element.querySelectorAll(
        '.option, .choice, [class*="option"], [class*="choice"], li'
      );
      if (optionEls.length >= 2 && optionEls.length <= 8) {
        question.type = question.type || "single";
        question.options = Array.from(optionEls).map((el, i) => ({
          element: el,
          label: String.fromCharCode(65 + i),
          text: el.textContent.trim(),
        }));
      }
    }

    // Skip if no valid type detected
    if (!question.type) {
      return null;
    }

    return question;
  }

  // Parse options from input elements
  function parseOptions(container, inputs) {
    const options = [];

    inputs.forEach((input, index) => {
      const label =
        input.closest("label") ||
        container.querySelector(`label[for="${input.id}"]`) ||
        input.parentElement;

      let optionText = "";
      let optionLabel = String.fromCharCode(65 + index);

      if (label) {
        optionText = label.textContent.trim();
        // Extract label letter if present
        const match = optionText.match(/^([A-Z])[\.\、\s]/);
        if (match) {
          optionLabel = match[1];
          optionText = optionText.substring(match[0].length).trim();
        }
      }

      options.push({
        element: input,
        label: optionLabel,
        text: optionText,
      });
    });

    return options;
  }

  // Heuristic question detection
  function detectQuestionsHeuristically() {
    const detected = [];
    const allElements = document.body.querySelectorAll("*");

    // Look for numbered items that might be questions
    const numberPattern = /^[\d一二三四五六七八九十]+[\.\、\s]/;

    allElements.forEach((el, index) => {
      const text = el.textContent.trim();
      if (text.length > 20 && text.length < 2000 && numberPattern.test(text)) {
        // Check if it has options or inputs
        const hasOptions =
          el.querySelectorAll('input[type="radio"], input[type="checkbox"]')
            .length > 0;
        const hasInputs =
          el.querySelectorAll('input[type="text"], textarea').length > 0;

        if (hasOptions || hasInputs) {
          const question = parseQuestion(el, detected.length);
          if (question) {
            detected.push(question);
          }
        }
      }
    });

    return detected;
  }

  // 统一的DOM精简逻辑，去掉无关属性
  function simplifyElementAttributes(el) {
    const keepAttrs = [
      "class",
      "id",
      "type",
      "name",
      "value",
      "placeholder",
      "for",
      "data-index",
      "data-id",
    ];
    const attrs = Array.from(el.attributes || []);
    attrs.forEach((attr) => {
      if (!keepAttrs.includes(attr.name) && !attr.name.startsWith("data-")) {
        el.removeAttribute(attr.name);
      }
    });
    Array.from(el.children).forEach((child) =>
      simplifyElementAttributes(child)
    );
  }

  // 获取简化的页面HTML用于AI分析（作为候选块不足时的兜底）
  function getSimplifiedHTML() {
    const clone = document.body.cloneNode(true);
    const removeSelectors = [
      "script",
      "style",
      "noscript",
      "iframe",
      "svg",
      "img",
      "video",
      "audio",
      "canvas",
    ];
    removeSelectors.forEach((sel) => {
      clone.querySelectorAll(sel).forEach((el) => el.remove());
    });

    simplifyElementAttributes(clone);

    let html = clone.innerHTML;
    html = html.replace(/\s+/g, " ").replace(/>\s+</g, "><");

    if (html.length > 30000) {
      const mainSelectors = [
        "main",
        "article",
        ".content",
        ".main",
        "#content",
        "#main",
        ".container",
        ".wrapper",
      ];
      for (const sel of mainSelectors) {
        const main = clone.querySelector(sel);
        if (main && main.innerHTML.length > 500) {
          html = main.innerHTML.replace(/\s+/g, " ").replace(/>\s+</g, "><");
          break;
        }
      }
    }

    if (html.length > 30000) {
      html = html.substring(0, 30000) + "... [内容已截断]";
    }

    return html;
  }

  // 构建单个题目块的精简HTML字符串
  function buildSimplifiedBlockHTML(element, maxLength = 1500) {
    const clone = element.cloneNode(true);
    simplifyElementAttributes(clone);
    let html = clone.outerHTML || "";
    html = html.replace(/\s+/g, " ").replace(/>\s+</g, "><");
    if (html.length > maxLength) {
      html = html.substring(0, maxLength) + "... [片段截断]";
    }
    return html;
  }

  // 根据页面内容找出候选题目容器（去重，按出现顺序）。候选题目块和页面指纹都从这里取
  function candidateQuestionElements() {
    const candidateSet = new Set();

    function addCandidate(el) {
      if (!el || candidateSet.has(el)) return;
      candidateSet.add(el);
    }

    const optionInputs = document.querySelectorAll(
      'input[type="radio"], input[type="checkbox"]'
    );
    optionInputs.forEach((input) => {
      const container = findQuestionContainer(input.closest("label") || input);
      if (container) addCandidate(container);
    });

    const fillInputs = document.querySelectorAll(
      'input[type="text"], input[type="number"], textarea'
    );
    fillInputs.forEach((input) => {
      const container = findQuestionContainer(input.closest("label") || input);
      if (container) addCandidate(container);
    });

    if (candidateSet.size < 5) {
      const extraSelectors = [
        ".question",
        ".exam-question",
        ".topic",
        ".subject",
        ".problem",
      ];
      extraSelectors.forEach((sel) => {
        document.querySelectorAll(sel).forEach((el) => addCandidate(el));
      });
    }

    return Array.from(candidateSet);
  }

  // 根据页面内容尝试提取候选题目块，显著减少发送给AI的数据量
  function getCandidateQuestionBlocks(maxBlocks = 40) {
    const candidates = candidateQuestionElements().slice(0, maxBlocks);
    return candidates
      .map((el) => {
        const text = cleanText(el.textContent || "").substring(0, 400);
        return {
          text,
          html: buildSimplifiedBlockHTML(el),
        };
      })
      .filter((block) => block.text);
  }

  // 构建AI分析所需的内容，如果候选块为空则回退到整页HTML
  function buildAIAnalysisPayload() {
    const blocks = getCandidateQuestionBlocks();
    if (blocks.length > 0) {
      const formatted = blocks
        .map((block, index) => {
          return `【题目块${index + 1}】\n文本：${block.text}\nHTML：${
            block.html
          }`;
        })
        .join("\n\n");

      return {
        payload: `以下是筛选后的疑似题目区域（共${blocks.length}块）：\n${formatted}`,
        source: "candidateBlocks",
      };
    }

    return {
      payload: getSimplifiedHTML(),
      source: "fullHTML",
    };
  }

  // 使用AI分析页面结构（只识别题目，不返回答案）
  async function analyzePageWithAI() {
    const { payload, source } = buildAIAnalysisPayload();
    const contentIntro =
      source === "candidateBlocks"
        ? "本次提供的是经过前端筛选的疑似题目块，请基于这些块识别题目结构。"
        : "未找到足够的候选题目块，以下为整页精简HTML。";

    const prompt = `分析以下HTML页面，识别所有题目的结构。

【重要】只需要识别题目结构，不需要给出答案！

请返回JSON格式：
{
  "success": true,
  "questions": [
    {
      "index": 0,
      "type": "single",
      "text": "题目文本内容（完整的题干）",
      "options": [
        {
          "label": "A",
          "text": "选项内容",
          "selector": "精确的CSS选择器"
        }
      ]
    },
    {
      "index": 1,
      "type": "multiple",
      "text": "多选题文本",
      "options": [
        {
          "label": "A",
          "text": "选项内容",
          "selector": "CSS选择器"
        }
      ]
    },
    {
      "index": 2,
      "type": "fill",
      "text": "填空题文本",
      "inputs": [
        { "selector": "第1个输入框的CSS选择器" },
        { "selector": "第2个输入框的CSS选择器" }
      ]
    }
  ]
}

重要说明：
1. type: "single"单选题, "multiple"多选题, "fill"填空题
2. text: 必须包含完整的题干内容，后续需要用这个文本去获取答案
3. selector: 必须是可以直接用document.querySelector()定位到的精确CSS选择器
   - 优先使用id选择器: #elementId
   - 或使用class+nth-child: .option-item:nth-child(2)
   - 或使用属性选择器: input[value="B"], input[name="q1"][value="2"]
   - 对于radio/checkbox，选择器应指向input元素本身
   - 对于可点击的div/label，选择器应指向该可点击元素
4. 仔细分析HTML结构，确保选择器准确无误
5. 【不要返回答案】这一步只需要识别题目结构

${contentIntro}

HTML内容：
${payload}`;

    return new Promise((resolve, reject) => {
      chrome.runtime.sendMessage(
        {
          action: "analyzeHTML",
          config,
          prompt,
        },
        (response) => {
          if (chrome.runtime.lastError) {
            reject(new Error(chrome.runtime.lastError.message));
            return;
          }

          if (!response.success) {
            reject(new Error(response.error));
            return;
          }

          try {
            const result = parseAIResponse(response.data);
            resolve(result);
          } catch (e) {
            reject(new Error("解析AI响应失败: " + e.message));
          }
        }
      );
    });
  }

  // 使用AI分析结果创建题目列表（不含答案，答案在答题阶段逐题获取）
  function scanWithAISelectors(aiResult) {
    questions = [];
    answeredCount = 0;

    if (!aiResult.questions || aiResult.questions.length === 0) {
      return 0;
    }

    // 使用AI返回的题目结构数据（不含答案）
    aiResult.questions.forEach((q, index) => {
      const question = {
        index,
        type: q.type || "single",
        text: q.text || "",
        answer: null, // 答案在答题阶段获取
        explanation: null,
        options: [],
        inputs: [],
        answered: false,
      };

      // 处理选项（单选/多选题）
      if (q.options && q.options.length > 0) {
        question.options = q.options.map((opt) => ({
          label: opt.label,
          text: opt.text,
          selector: opt.selector,
          element: opt.selector ? safeQuerySelector(opt.selector) : null,
        }));
      }

      // 处理填空题输入框
      if (q.type === "fill" && q.inputs && q.inputs.length > 0) {
        question.inputs = q.inputs.map((inp) => ({
          selector: inp.selector,
          element: inp.selector ? safeQuerySelector(inp.selector) : null,
        }));
      }

      questions.push(question);
      console.log(
        `[AI答题助手] 题目${index + 1}:`,
        question.text.substring(0, 50)
      );
    });

    updateStats();
    return questions.length;
  }

  // 安全的querySelector，捕获无效选择器错误
  function safeQuerySelector(selector) {
    if (!selector) return null;
    try {
      return document.querySelector(selector);
    } catch (e) {
      console.warn("[AI答题助手] 无效的选择器:", selector, e);
      return null;
    }
  }

  // Remove duplicate questions
  function removeDuplicates(questions) {
    const seen = new Set();
    return questions.filter((q) => {
      const key = q.text.substring(0, 100);
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  }

  // Clean text
  function cleanText(text) {
    return text
      .replace(/\s+/g, " ")
      .replace(/[\r\n]+/g, " ")
      .trim()
      .substring(0, 1000);
  }

  // Start answering questions：面板的「开始」、快捷键、扫完接着答都走这里
  async function startAnswering() {
    // 面板没挡住时（比如消息赶在状态推送前面）也不在半截的扫描状态上起一轮
    if (isRunning || isScanning) return;

    if (questions.length === 0) {
      sendLog("warning", "请先扫描题目");
      sendComplete();
      return;
    }

    await runAutoAnswering();
  }

  // 这一轮还在不在跑：暂停、被新一轮顶替之后就不算了
  function runActive(runId) {
    return isRunning && runId === currentRunId;
  }

  // 开始一轮：先同步占住「运行中」并换一代运行号（紧接着的暂停、重复开始都以此为准）。返回这一轮的运行号
  function beginRun() {
    isRunning = true;
    const runId = ++currentRunId;
    notifyStateChange();
    return runId;
  }

  // 自动答题流程的入口（面板的「开始」、快捷键都走这里）：从当前页开始一页一页往下答
  async function runAutoAnswering() {
    if (isRunning) return;
    await continueAutoFlow(beginRun());
  }

  // 接着跑自动流程，runId 是 beginRun 发的运行号。续答接手时 autoFlow 已经按记录立好；
  // 出过错停住的流程留着 autoFlow，从停住的那一页接着走；其它的开始都从第 1 页记起
  async function continueAutoFlow(runId) {
    // 暂停后马上又按了开始：上一轮循环可能还在收尾，等它退完再开新的
    const previousRun = activeRunPromise;
    if (previousRun) {
      await previousRun.catch(() => {});
      // 等的过程中又被暂停了：这一轮作废
      if (!runActive(runId)) return;
    }

    if (!autoFlow) autoFlow = createAutoFlow(1, []);
    autoFlow.held = false;

    const run = autoFlowLoop(runId);
    activeRunPromise = run;
    await run;
  }

  // 整个自动流程：答完当前页，能翻就翻到下一页接着答，直到翻不了或被暂停。
  // 「这一轮结束」的处理放在整个流程的末尾，这样每答完一页不会都发一次「完成」
  async function autoFlowLoop(runId) {
    try {
      await answerLoop(runId);
      while (runActive(runId) && (await goToNextPage(runId))) {
        await answerLoop(runId);
      }
    } finally {
      finishAutoFlow(runId);
    }
  }

  // 自动流程结束。被暂停顶替的那一轮不碰状态（归新一轮管）；否则恢复成未运行，并通知面板「完成」。
  // 停住等用户处理的流程（出错、核对不过）留着 autoFlow：点「开始」从这一页接着走
  function finishAutoFlow(runId) {
    if (!runActive(runId)) {
      notifyStateChange();
      return;
    }

    isRunning = false;
    const held = Boolean(autoFlow && autoFlow.held);
    if (!held) autoFlow = null;
    notifyStateChange();
    sendComplete();
  }

  // 新立一个自动流程的状态。
  // pages：当前是第几页；unansweredPages：有题没答上的页号；
  // seen：本流程答过的页面指纹；previousFingerprint：翻页前那一页的指纹；
  // held：停住等用户处理（出错、核对不过）
  function createAutoFlow(page, unansweredPages, previousFingerprint = null) {
    return {
      pages: page,
      unansweredPages,
      answered: 0, // 本流程答上几题
      unanswered: 0, // 有几题没答上就翻过去了
      seen: new Set(previousFingerprint ? [previousFingerprint] : []),
      previousFingerprint,
      held: false,
    };
  }

  // 答完当前这一页，翻到下一页：能翻就返回 true（调用方接着答新一页），不能翻或不该翻就返回 false
  async function goToNextPage(runId) {
    if (!runActive(runId)) return false;
    const flow = autoFlow;

    // 1. 这一页有题出错：停在这一页等用户处理，不翻
    if (pageRun.hadError) {
      holdAutoFlow(`第 ${flow.pages} 题作答出错，停在这一页；处理后点「开始」可继续`);
      return false;
    }

    // 2. 答过的题，答案得真的在页面上
    if (!answersOnPage()) {
      holdAutoFlow("有题目的答案没有填到页面上，停在这一页，不翻页");
      return false;
    }

    // 3. 记下这一页没答上的题
    flow.unanswered += pageRun.unanswered;
    if (pageRun.unanswered > 0 && !flow.unansweredPages.includes(flow.pages)) {
      flow.unansweredPages.push(flow.pages);
    }

    // 4. 选完自动跳题的页面：不用点按钮，页面自己翻过去了
    if (pageMovedOnSinceAnswer()) {
      return enterPage(flow.pages + 1, runId, true);
    }

    // 5. 等「下一题」出现、变成可点
    const button = await waitNextButton(AUTO_NEXT.BUTTON_MS, runId);
    if (!runActive(runId)) return false;
    if (button.state === "ambiguous") {
      sendLog("warning", `找到 ${button.count} 个「${button.label}」，不知道该点哪个，已停止`);
      finishSummary(flow.pages, false);
      return false;
    }
    // 没有按钮、或者置灰了（最后一题）：正常结束
    if (button.state !== "found") {
      finishSummary(flow.pages, true);
      return false;
    }
    if (flow.pages >= AUTO_NEXT.MAX_PAGES) {
      sendLog("warning", `已翻满 ${AUTO_NEXT.MAX_PAGES} 页，停止`);
      return false;
    }

    // 6. 整页跳转的话本文档随即卸载：先把「正在自动答题」落盘，新页面的脚本接着答
    await ensureTabId();
    // 第一次翻页时问标签页 id 要等后台：这期间按了暂停就不落盘（落了的话，之后 20 秒内刷新页面会被接手）
    if (!runActive(runId)) return false;
    await writeAutoSession({
      page: flow.pages + 1,
      unansweredPages: flow.unansweredPages,
      previousFingerprint: pageRun.fingerprint,
      expiresAt: Date.now() + AUTO_NEXT.PICKUP_MS,
      answered: flow.answered,
      unanswered: flow.unanswered,
    });
    if (!runActive(runId)) return false;

    sendLog("info", `已点击「${button.label}」，进入第 ${flow.pages + 1} 题`);
    // 点击之前页面长什么样、这一题的元素是哪些：翻过去以后拿来比
    const before = pageFingerprint();
    const answeredElements = scannedElements();
    singleClick(button.element);
    return enterPage(flow.pages + 1, runId, false, before, answeredElements);
  }

  // 停在这一页等用户处理：流程留着，面板上点「开始」就从这一页接着走
  function holdAutoFlow(text) {
    autoFlow.held = true;
    sendLog("warning", text);
  }

  // 翻到第 page 页：等页面真的变了、等题目渲染出来、重新扫描，都顺了才返回 true（调用方接着答这一页）。
  // alreadyMoved：页面自己跳过去的（选完自动跳题），不用再等变化；
  // before / answeredElements：点按钮之前记下的页面指纹和这一题的元素，用来判断页面变了没有
  async function enterPage(page, runId, alreadyMoved, before = null, answeredElements = []) {
    if (!alreadyMoved) {
      const changed = await waitForChange(before, answeredElements, AUTO_NEXT.CHANGE_MS, runId);
      if (!runActive(runId)) return false;
      if (!changed) {
        // 整页跳转很慢时（旧文档还活着、新文档 9 秒后才到）会走到这里。
        // 记录留给 20 秒的接手窗口，新页面到了还能接上，所以这里不删
        sendLog("warning", "点击「下一题」后页面没有变化，已停止");
        return false;
      }
    }

    // 本文档已经接上，作废落盘的记录
    await clearAutoSession();
    if (!runActive(runId)) return false;
    autoFlow.pages = page;

    await waitForPageReady(AUTO_NEXT.READY_MS, runId);
    if (!runActive(runId)) return false;

    let result = await scanCurrentPage(runId);
    if (!runActive(runId)) return false;
    if (!result.success || result.count === 0) {
      // 有些页面题目出来得晚：等一下再扫一次
      await sleep(AUTO_NEXT.RESCAN_MS);
      if (!runActive(runId)) return false;
      result = await scanCurrentPage(runId);
      if (!runActive(runId)) return false;
    }
    if (!result.success || result.count === 0) {
      sendLog("warning", "新页面没有出现题目，已停止");
      finishSummary(page - 1, false);
      return false;
    }

    // 翻来翻去还是同一道题：停，别无限循环（S4）
    const fingerprint = pageFingerprint();
    if (fingerprint) {
      if (fingerprint === pageRun.fingerprint) {
        sendLog("warning", "翻页后的题目和上一题相同，已停止");
        return false;
      }
      if (autoFlow.seen.has(fingerprint)) {
        sendLog("warning", "翻页后的题目和之前答过的一样，已停止");
        return false;
      }
      autoFlow.seen.add(fingerprint);
    }
    sendLog("info", `已进入第 ${page} 题`);
    return true;
  }

  // 流程正常结束的汇报。S6：只在真的翻过页、或者有题没答上时才打；单页全答上的普通页面日志和以前一样。
  // pages：一共几页；withNoButtonLog：要不要先打一句「没有找到可点的下一题」
  function finishSummary(pages, withNoButtonLog) {
    const flow = autoFlow;
    if (flow.pages <= 1 && flow.unanswered === 0) return;

    if (withNoButtonLog) sendLog("info", "没有找到可点的「下一题」按钮");
    let text = `自动翻页结束：共 ${pages} 页，答上 ${flow.answered} 题，未答 ${flow.unanswered} 题`;
    if (flow.unansweredPages.length > 0) text += `（第 ${flow.unansweredPages.join("、")} 页）`;
    sendLog("info", text);
  }

  // 等页面真的翻过去：页面的指纹变了，或者刚才答的题的元素已经不在文档里了（题一字不差时靠后者）。
  // 到点还没变返回 false；被暂停、被新一轮顶替时也返回 false，由调用方看运行号
  async function waitForChange(before, answeredElements, ms, runId) {
    const deadline = Date.now() + ms;
    for (;;) {
      if (pageFingerprint() !== before) return true;
      if (answeredElements.some((element) => !element.isConnected)) return true;
      if (!runActive(runId) || Date.now() >= deadline) return false;
      await sleep(AUTO_NEXT.POLL_MS);
    }
  }

  // 等新页面的题目渲染出来：页面上有题了、文档 1.5 秒没有任何变化、到点，先到为准
  async function waitForPageReady(ms, runId) {
    if (pageFingerprint()) return;

    const deadline = Date.now() + ms;
    let lastChangeAt = Date.now();
    const observer = new MutationObserver(() => {
      lastChangeAt = Date.now();
    });
    observer.observe(document.documentElement, {
      childList: true,
      subtree: true,
      characterData: true,
    });
    try {
      for (;;) {
        if (pageFingerprint()) return;
        if (!runActive(runId) || Date.now() >= deadline) return;
        if (Date.now() - lastChangeAt >= AUTO_NEXT.QUIET_MS) return;
        await sleep(AUTO_NEXT.POLL_MS);
      }
    } finally {
      observer.disconnect();
    }
  }

  // 在当前页面上扫描一次 → { success, count, message }；扫描过程出了错按「没扫到」处理。
  // 自己占住「正在扫描」：期间面板和快捷键的扫描都会被挡回去
  async function scanCurrentPage(runId) {
    // 别的扫描（用户手动点的）还在跑：等它结束，最多等一小会儿
    const waitDeadline = Date.now() + AUTO_NEXT.SCAN_WAIT_MS;
    while (isScanning && Date.now() < waitDeadline) {
      await sleep(AUTO_NEXT.BUTTON_POLL_MS);
    }
    if (isScanning) return { success: false, count: 0, message: "正在扫描中，请稍候" };
    if (!runActive(runId)) return { success: false, count: 0, message: "已停止" };

    isScanning = true;
    try {
      config = await AppSettings.getActiveConfig();
      return await runScan();
    } catch (error) {
      // runScan 已经把失败打进面板日志了，这里不重复打
      console.warn("[AI答题助手] 自动流程里扫描失败:", error);
      return { success: false, count: 0, message: error.message };
    } finally {
      isScanning = false;
      notifyStateChange();
    }
  }

  // 等「下一题」出现、变成可点：每 200ms 找一次，找到了、或者发现有好几个同名的可点按钮就立刻返回。
  // 页面上从一开始就一个带「下一题」字样的元素都没有 → 等 500ms 收工（多题页答完不留 2 秒空等）；
  // 有置灰的候选才等满。到点返回最后一次找到的样子
  async function waitNextButton(ms, runId) {
    const deadline = Date.now() + ms;
    const noButtonDeadline = Date.now() + AUTO_NEXT.NO_BUTTON_MS;
    let sawLabeled = false;
    let found = { state: "none" };
    for (;;) {
      found = findNextButton();
      if (found.state === "found" || found.state === "ambiguous") return found;
      if (found.state === "disabled") sawLabeled = true;
      if (!sawLabeled && Date.now() >= noButtonDeadline) return found;
      if (Date.now() >= deadline) return found;
      if (!runActive(runId)) return { state: "none" };
      await sleep(AUTO_NEXT.BUTTON_POLL_MS);
    }
  }

  // 找页面上可点的「下一题」。有模板、模板给了 nextSelector 时只在它圈出的范围里找，文案用模板的；
  // 否则全页找，文案用通用的几个词。
  // 返回 { state }：found（恰好一个可点的，带 element、label）、ambiguous（同一个文案有好几个可点的，带 count、label）、
  // disabled（有带文案的元素，但一个都不能点：置灰、看不见）、none（连带「下一题」字样的元素都没有）
  function findNextButton() {
    const template = window.siteMatcher ? window.siteMatcher.matchTemplate(window.location.href) : null;
    const navigation = template && template.navigation ? template.navigation : null;

    let roots = [document.body];
    let labels = AUTO_NEXT.LABELS;
    if (navigation && typeof navigation.nextSelector === "string") {
      let scoped = null;
      try {
        scoped = document.querySelectorAll(navigation.nextSelector);
      } catch (error) {
        console.warn("[AI答题助手] 模板里的 nextSelector 不是合法的选择器:", navigation.nextSelector, error);
      }
      // 选择器合法、这一页却一个元素都没匹配到：模板说了按钮在哪，页面上却没有，更可能是这一页根本没有「下一题」
      // （比如末页把导航整块去掉了）。这时不回落到全页去找，直接当「没有按钮」；只有选择器本身不合法才回落
      if (scoped && scoped.length === 0) return { state: "none" };
      if (scoped && scoped.length > 0) {
        roots = Array.from(scoped);
        if (Array.isArray(navigation.nextLabels) && navigation.nextLabels.length > 0) {
          labels = navigation.nextLabels.map(String);
        }
      }
    }

    // 带文案的元素 → 它的文案。文案取文字节点或 input 的 value，归一以后要和某个文案完全相等
    const wanted = new Map(labels.map((label) => [normalizeButtonText(label), label]));
    const labeled = new Map();
    const remember = (element, text) => {
      if (element && !labeled.has(element)) labeled.set(element, wanted.get(text));
    };

    for (const root of roots) {
      if (!root || root.nodeType !== Node.ELEMENT_NODE) continue;
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const parent = node.parentElement;
        if (!parent || parent.closest("script, style, noscript, template")) continue;
        const text = normalizeButtonText(node.nodeValue);
        if (wanted.has(text)) remember(parent, text);
      }
      if (root.matches('input[type="button"], input[type="submit"]')) {
        const text = normalizeButtonText(root.value);
        if (wanted.has(text)) remember(root, text);
      } else {
        root.querySelectorAll('input[type="button"], input[type="submit"]').forEach((input) => {
          const text = normalizeButtonText(input.value);
          if (wanted.has(text)) remember(input, text);
        });
      }
    }

    // 按文案顺序看，第一个有可点候选的文案说了算
    for (const label of labels) {
      const candidates = new Set();
      let sawLabeled = false;
      for (const [element, text] of labeled) {
        if (text !== label) continue;
        sawLabeled = true;
        // 文字在内层的，归并到最近的可点祖先（或它自己）；同一元素只算一个候选
        const clickable = clickableAncestor(element);
        if (!clickable || isForbiddenControl(clickable)) continue;
        if (isNextButtonEnabled(clickable)) candidates.add(clickable);
      }
      if (candidates.size === 1) return { state: "found", element: Array.from(candidates)[0], label };
      if (candidates.size > 1) return { state: "ambiguous", count: candidates.size, label };
      if (sawLabeled) return { state: "disabled", label };
    }
    return { state: "none" };
  }

  // 元素自己或者它最近的可点祖先（按钮、链接、带 role 的、按钮类的 input）
  function clickableAncestor(element) {
    for (let current = element; current && current !== document.body; current = current.parentElement) {
      if (current.matches(CLICKABLE_SELECTOR)) return current;
    }
    return null;
  }

  // 带「交卷 / 提交 / 完成 / 确定」字眼的，任何情况下都不点
  // 文字里的空白先去掉再比：「提 交」这种拆在几段里的写法也算
  function isForbiddenControl(element) {
    const raw = element.tagName === "INPUT" ? element.value : element.textContent;
    const text = normalizeButtonText(raw).replace(/\s+/g, "");
    return AUTO_NEXT.FORBIDDEN.test(text);
  }

  // 按钮文案归一：折叠空白、去掉末尾的「(3/40)」这类计数和「> › → »」这类箭头、不分大小写
  function normalizeButtonText(text) {
    let result = String(text || "").replace(/\s+/g, " ").trim();
    for (;;) {
      const shorter = result
        .replace(/(?:^|\s)[>›→»]+$/, "")
        .replace(/\(?\s*\d+\s*\/\s*\d+\s*\)?$/, "")
        .trim();
      if (shorter === result) break;
      result = shorter;
    }
    return result.toLowerCase();
  }

  // 置灰判断（R12）：disabled 属性、aria-disabled="true"、class 里有 dis / disabled / is-disabled 这一个；
  // 另外要在文档里、看得见、占位不为零
  function isNextButtonEnabled(element) {
    if (element.disabled || element.hasAttribute("disabled")) return false;
    if ((element.getAttribute("aria-disabled") || "").toLowerCase() === "true") return false;
    for (const name of element.classList) {
      const plain = name.toLowerCase().replace(/-/g, "");
      if (plain === "dis" || plain === "disabled" || plain === "isdisabled") return false;
    }
    if (!element.isConnected) return false;
    const rects = Array.from(element.getClientRects());
    return rects.some((rect) => rect.width > 0 && rect.height > 0);
  }

  // 这一页「看得见的题」的指纹：每道题取「容器里 input 的 name#id#type 排序后的签名」+「容器文字前 150 字」。
  // 用来判断翻页后题目变了没有，所以只算看得见的题；页面上没有题 → ""
  function pageFingerprint() {
    const containers = candidateQuestionElements().filter(isVisible);
    if (containers.length === 0) {
      // 没有看得见的候选容器：退回用这次扫描到的题的首个有效元素所在的容器
      const firstElement = questions.length > 0 ? findFirstValidElement(questions[0]) : null;
      const container = firstElement && isVisible(firstElement) ? findQuestionContainer(firstElement) : null;
      if (!container) return "";
      containers.push(container);
    }
    return containers.map(fingerprintOfContainer).join("\n");
  }

  function fingerprintOfContainer(container) {
    const inputs = Array.from(
      container.querySelectorAll('input[type="radio"], input[type="checkbox"]')
    )
      .map((input) => `${input.name}#${input.id}#${input.type}`)
      .sort();
    return `${inputs.join(",")}|${questionTextOf(container).slice(0, 150)}`;
  }

  // 容器里的题面文字：按钮、链接、表单控件里的字不算
  function questionTextOf(container) {
    const walker = document.createTreeWalker(
      container,
      NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT,
      {
        acceptNode(node) {
          if (node.nodeType !== Node.ELEMENT_NODE) return NodeFilter.FILTER_ACCEPT;
          return node.matches(FINGERPRINT_SKIP_SELECTOR)
            ? NodeFilter.FILTER_REJECT
            : NodeFilter.FILTER_ACCEPT;
        },
      }
    );
    const parts = [];
    while (walker.nextNode()) parts.push(walker.currentNode.nodeValue);
    return cleanText(parts.join(" "));
  }

  function isVisible(element) {
    return Boolean(element) && element.isConnected && element.getClientRects().length > 0;
  }

  // 一道题扫到的元素（选项的、输入框的）
  function questionElements(question) {
    const elements = [];
    for (const option of question.options || []) {
      if (option.element) elements.push(option.element);
    }
    for (const input of question.inputs || []) {
      if (input.element) elements.push(input.element);
    }
    return elements;
  }

  // 这次扫描到的题用到的元素（选项的、输入框的）
  function scannedElements() {
    return questions.flatMap(questionElements);
  }

  // 本页答过题之后，页面是不是自己已经跳到下一题了（选完自动跳题的站点）。两种情况算跳走：
  // 1. 答题前看得见的那些题的元素，现在全不在看得见的文档里了（被换掉或被隐藏），并且题面变了；
  // 2. 这一轮确实点过答案，可这次扫描到的题自己的控件里，看不到任何选中的、填了字的。
  // 只满足「文字变了」不算：选完后在题目里插解析文字的网站不能被误判成跳题
  function pageMovedOnSinceAnswer() {
    if (
      pageRun.visibleAtStart.length > 0 &&
      pageRun.visibleAtStart.every((element) => !isVisible(element))
    ) {
      return pageFingerprint() !== pageRun.fingerprint;
    }

    if (pageRun.filled === 0) return false;
    const controls = [];
    for (const element of scannedElements()) {
      if (!isVisible(element)) continue;
      if (element.matches(ANSWER_CONTROL_SELECTOR)) controls.push(element);
      element.querySelectorAll(ANSWER_CONTROL_SELECTOR).forEach((control) => {
        if (isVisible(control)) controls.push(control);
      });
    }
    return controls.length > 0 && !controls.some(isShowingAnswer);
  }

  function isShowingAnswer(control) {
    if (control.type === "radio" || control.type === "checkbox") return control.checked;
    return control.value.trim() !== "";
  }

  // 翻页之前逐题核对：答过的题，答案是不是真的在页面上（S2）。只核对能核对的。
  // 核对不过的题改回「没答上」（点「开始」续跑时会重新答这一题）；有一题不过就返回 false
  function answersOnPage() {
    let allOnPage = true;
    questions.forEach((question) => {
      // 答完就没核对过的（答案压根没填到页面上）：本来就没算已答，别再按「已答的题回退」扣一次数
      if (question.answerNotOnPage) {
        if (!answerIsOnPage(question)) allOnPage = false;
        return;
      }
      if (!question.answered || answerIsOnPage(question)) return;
      allOnPage = false;
      question.answered = false;
      question.answer = null;
      answeredCount = Math.max(0, answeredCount - 1);
      autoFlow.answered = Math.max(0, autoFlow.answered - 1);
    });
    if (!allOnPage) updateStats();
    return allOnPage;
  }

  function answerIsOnPage(question) {
    if (question.type === "fill") {
      const target = question.inputs
        .map((input) => input.element || (input.selector ? safeQuerySelector(input.selector) : null))
        .find(Boolean);
      return Boolean(target) && String(target.value).trim() !== "";
    }
    const letters = answerLetters(question);
    // 答案对不上任何一个选项（比如模型回了一句话）：不可能是「填到了页面上」
    if (letters.length === 0) return false;
    return letters.every((letter) => {
      const option = question.options.find((item) => String(item.label).toUpperCase() === letter);
      return Boolean(option) && optionIsSelected(option);
    });
  }

  // 一道题的答案对应哪几个选项字母
  function answerLetters(question) {
    const answer = question.answer;
    if (Array.isArray(answer)) return answer.map((item) => String(item).toUpperCase());
    const text = String(answer).toUpperCase();
    if (question.type === "multiple") return text.split("").filter((letter) => /^[A-Z]$/.test(letter));
    return [text];
  }

  // 答案里的这个选项，在页面上是不是选中了。
  // radio / checkbox（选项元素本身或里面包着的）→ 必须是勾上的；
  // 没有 input 的自定义选项 → 模板说了选中态是哪个 class，就认这个 class；模板没说就核对不了，按已填
  function optionIsSelected(option) {
    const element = option.element;
    const input = element
      ? isChoiceInput(element)
        ? element
        : element.querySelector('input[type="radio"], input[type="checkbox"]')
      : null;
    if (input) return input.checked;

    const selectedClass = getOptionSelectedClass();
    if (!element || !selectedClass) return true;
    if (element.isConnected) return element.classList.contains(selectedClass);
    // 选完以后整块重新渲染了（考试宝这类）：题面没变，按选择器找回同一个位置的元素核对；题面变了就核对不了
    if (pageFingerprint() !== pageRun.fingerprint) return true;
    const current = option.selector ? safeQuerySelector(option.selector) : null;
    return current ? current.classList.contains(selectedClass) : true;
  }

  function isChoiceInput(element) {
    return element.tagName === "INPUT" && ["radio", "checkbox"].includes(element.type?.toLowerCase());
  }

  // 当前站点的模板里，选项没有 input 时表示「选中」的 class；没有模板或模板没说 → null
  function getOptionSelectedClass() {
    const template = window.siteMatcher ? window.siteMatcher.matchTemplate(window.location.href) : null;
    return (template && template.optionSelectedClass) || null;
  }

  // 翻页只点一次：有 click 方法就用它，没有就派发一个可冒泡的 click。
  // 不用 clickElement：那是给选项用的，还会补派发别的鼠标事件。
  // 自己也挡一道「交卷 / 提交 / 完成 / 确定」：findNextButton 已经挡过，这里是第二道，以后多一个调用方也点不到
  function singleClick(element) {
    if (isForbiddenControl(element)) {
      sendLog("warning", `「${normalizeButtonText(element.textContent)}」带着提交一类的字样，没有点`);
      return false;
    }
    if (typeof element.click === "function") {
      element.click();
      return true;
    }
    element.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, view: window }));
    return true;
  }

  // 答当前这一页的主循环。runId 是这一轮的运行号：暂停会让它过期，过期的那一轮不做收尾
  // options.maxAnswers：这一轮最多处理几道题（答一题是 1）；不传就是整页，和以前一样
  // options.onResult：每处理完一道调一次，带上 { index, answered }（答一题靠它决定提示什么）
  async function answerLoop(runId, options = {}) {
    const maxAnswers = options.maxAnswers ?? Infinity;
    const onResult = options.onResult ?? null;
    let handled = 0; // 这一轮已经处理了几道
    let skipped = 0; // 这一轮因为「仅题库」没匹配而跳过的题数

    // 本页这一轮的作答情况重新记：进这一页时的题面指纹、答题前看得见的题的元素。
    // 指纹先留着上一轮的：这一轮一道题都没处理时不能覆盖它（答一题在选完自动跳题的页面上
    // 会等上一轮退完，上一轮可能已经翻到下一题；覆盖了会把眼前的新题误判成「刚答完的那一页」）。
    // 真正开始处理第一道题时，再把指纹落定成进这一页时的题面，optionIsSelected 核对时要用
    const previousFingerprint = pageRun ? pageRun.fingerprint : null;
    const startFingerprint = pageFingerprint();
    let fingerprintSettled = false;
    pageRun = {
      hadError: false,
      unanswered: 0,
      filled: 0,
      fingerprint: previousFingerprint,
      visibleAtStart: scannedElements().filter(isVisible),
    };
    // 这一页的题面记进本流程答过的页面里（S4：翻回这道题就停）
    if (autoFlow && startFingerprint) autoFlow.seen.add(startFingerprint);

    await refreshPageMarksEnabled();
    answerStrategy = await loadAnswerStrategy();
    sendLog("info", `开始答题，共 ${questions.length} 道题目`);
    sendLog("info", `答题策略：${getStrategyLabel(answerStrategy)}`);

    // 加载关联题库（策略允许时）
    if (answerStrategy !== ANSWER_STRATEGY.AI_ONLY) {
      try {
        const url = window.location.href;
        const binding = await QuestionBankManager.findBindingByUrl(url);
        if (binding && binding.activeBankIds && binding.activeBankIds.length > 0) {
          await window.questionBankMatcher.loadBanks(binding.activeBankIds);
          sendLog("info", `已加载本地题库（${window.questionBankMatcher.questionCount} 题），优先本地匹配`);
        }
      } catch (e) {
        console.warn("[AI答题助手] 题库加载失败，将全部使用 AI:", e);
      }
    } else if (window.questionBankMatcher) {
      window.questionBankMatcher.unload();
    }

    for (let i = 0; i < questions.length; i++) {
      // 只处理一道的那一轮：上一道处理完就停，不进下一道
      if (handled >= maxAnswers) break;
      if (!isRunning || runId !== currentRunId) {
        sendLog("warning", "答题已停止");
        break;
      }

      const question = questions[i];

      if (question.answered) {
        continue;
      }

      // 「仅题库」先看本地题库有没有这一道。整页自动答题（名额无限）保持原来的行为：
      // 没匹配也照旧算处理过、打日志跳过；「答一题」这一轮名额有限，没匹配的不占名额，跳过去答下一道
      const onlyLocal = answerStrategy === ANSWER_STRATEGY.LOCAL_ONLY;
      let localMatch = null;
      if (onlyLocal && window.questionBankMatcher && window.questionBankMatcher.isLoaded()) {
        localMatch = window.questionBankMatcher.match(question);
      }
      if (onlyLocal && !localMatch && Number.isFinite(maxAnswers)) {
        skipped += 1;
        sendLog("warning", `第 ${i + 1} 题本地未匹配，按策略跳过`);
        continue;
      }

      // 真正开始处理第一道题：把这一页的题面指纹落定（optionIsSelected 核对时要用）
      if (!fingerprintSettled) {
        pageRun.fingerprint = startFingerprint;
        fingerprintSettled = true;
      }
      handled += 1;

      // 找到第一个有效的选项元素用于滚动定位和高亮
      const firstElement = findFirstValidElement(question);
      const questionContainer = firstElement ? findQuestionContainer(firstElement) : null;

      if (firstElement) {
        // 滚动到题目位置
        scrollToElement(firstElement);
        await sleep(300);

        // 高亮当前题目区域
        if (questionContainer) {
          highlightElement(questionContainer);
        }
      }

      sendLog(
        "info",
        `正在处理第 ${i + 1}/${questions.length} 题: ${question.text.substring(
          0,
          30
        )}...`
      );

      try {
        let answer = null;
        let isLocalMatch = false;
        let candidate = null;

        if (window.questionBankMatcher && window.questionBankMatcher.isLoaded()) {
          candidate = window.questionBankMatcher.suggest(question);
        }

        if (onlyLocal) {
          if (localMatch) {
            answer = convertBankAnswer(localMatch.question, question);
            isLocalMatch = true;
            sendLog("success", `第 ${i + 1} 题本地匹配成功（级别${localMatch.level}，相似度${(localMatch.score * 100).toFixed(0)}%）`);
          }
          if (!answer) {
            sendLog("warning", `第 ${i + 1} 题本地未匹配，按策略跳过`);
            finishQuestion(question, questionContainer);
            if (onResult) onResult({ index: i, answered: false });
            continue;
          }
        } else {
          if (candidate) {
            sendLog("info", `已找到相似题库候选（相似度${(candidate.score * 100).toFixed(0)}%），交给AI判断`);
          }
          sendLog("info", `正在获取第 ${i + 1} 题的答案...`);
          try {
            answer = await getAIAnswerForQuestion(question, { bankCandidate: candidate });
          } catch (e) {
            if (candidate) {
              answer = convertBankAnswer(candidate.question, question);
              isLocalMatch = true;
              sendLog("warning", `AI 失败，已回退使用题库答案`);
            } else {
              throw e;
            }
          }
        }

        if (answer && answer.answer) {
          question.answer = answer.answer;
          question.explanation = answer.explanation;
          // 答案格式不标准（如「B. 巴黎」）先归一成选项字母；对不上任何选项的乱答案保持原样
          normalizeAnswerForQuestion(question, i);
          // 上一次没填上的痕迹先清掉，这一次以页面核对为准
          question.answerNotOnPage = false;
          await applyAnswerDirectly(question);

          // 答案真的落到页面上了才算答上：选项没点上、输入框没填上都照实记成没答上
          if (answerIsOnPage(question)) {
            question.answered = true;
            answeredCount++;
            pageRun.filled += 1;
            // 暂停的时候自动流程已经清空：路上的答案回来照样填到页面上（和以前一样），只是没有流程可计数
            if (autoFlow) autoFlow.answered += 1;
            // 更新统计
            updateStats();

            // 发送统计
            chrome.runtime.sendMessage({
              action: "trackStats",
              event: "question_answered",
            });
            sendLog(
              "success",
              `第 ${i + 1} 题已完成${isLocalMatch ? '(本地)' : '(AI)'}，答案: ${JSON.stringify(question.answer)}`
            );
          } else {
            // 不标已答、不加已答数、不加 pageRun.filled：翻页前的 answersOnPage 会因此停在这一页
            question.answerNotOnPage = true;
            sendLog("warning", `第 ${i + 1} 题的答案没有填到页面上`);
          }
        } else {
          sendLog("warning", `第 ${i + 1} 题未能获取答案`);
        }
      } catch (error) {
        pageRun.hadError = true;
        sendLog("error", `第 ${i + 1} 题处理失败: ${error.message}`);
        console.error("[AI答题助手] 答题错误:", error);
      }

      // 撤掉高亮；答上了才打绿框
      finishQuestion(question, questionContainer);
      // 这一道处理完了：告诉调用方结果（answerNotOnPage：拿到了答案但没填到页面上）
      if (onResult)
        onResult({
          index: i,
          answered: Boolean(question.answered),
          answerNotOnPage: Boolean(question.answerNotOnPage),
        });

      // Wait before next question（只处理一道的那一轮到此为止，不用再等）
      if (handled < maxAnswers) await sleep(500);
    }

    // 本页没答上的题数：跳过的、没拿到答案的、出错的、答案没填到页面上的都算
    pageRun.unanswered = questions.filter((question) => !question.answered).length;

    // 批量更新题库匹配统计
    if (window.questionBankMatcher && window.questionBankMatcher.isLoaded()) {
      try {
        const stats = window.questionBankMatcher.getMatchStats();
        for (const [bankId, count] of Object.entries(stats)) {
          if (count > 0) {
            await QuestionBankManager.updateBankStats(bankId, count);
          }
        }
      } catch (_e) { /* 统计更新失败不影响主流程 */ }
    }

    // 调用方（答一题）靠这两个数区分「题都答完了」和「剩下的题都不在题库里」
    return { handled, skipped };
  }

  // 找到题目中第一个有效的元素用于定位
  function findFirstValidElement(question) {
    if (question.options && question.options.length > 0) {
      for (const opt of question.options) {
        if (opt.element) return opt.element;
        // 尝试重新查询
        if (opt.selector) {
          const el = safeQuerySelector(opt.selector);
          if (el) return el;
        }
      }
    }
    if (question.inputs && question.inputs.length > 0) {
      for (const inp of question.inputs) {
        if (inp.element) return inp.element;
        if (inp.selector) {
          const el = safeQuerySelector(inp.selector);
          if (el) return el;
        }
      }
    }
    return null;
  }

  async function loadAnswerStrategy() {
    try {
      const result = await chrome.storage.sync.get(["answerStrategy"]);
      const value = result.answerStrategy;
      if (Object.values(ANSWER_STRATEGY).includes(value)) {
        return value;
      }
    } catch (_e) {
      // ignore
    }
    return ANSWER_STRATEGY.LOCAL_FIRST;
  }

  function getStrategyLabel(strategy) {
    switch (strategy) {
      case ANSWER_STRATEGY.AI_ONLY:
        return "仅 AI";
      case ANSWER_STRATEGY.LOCAL_ONLY:
        return "仅题库";
      default:
        return "AI 参考题库决策";
    }
  }

  // 根据选项元素向上查找题目容器（精确定位到单道题）
  function findQuestionContainer(element) {
    if (!element) return null;

    // 优先使用腾讯问卷的精确容器选择器
    const tencentContainer = element.closest(
      "section.question[data-question-id]"
    );
    if (tencentContainer) {
      return tencentContainer;
    }

    // 先找到这个选项所属的所有同级选项（同一道题的选项）
    const elementInput =
      element.tagName === "INPUT" ? element : element.querySelector("input");
    const inputName = elementInput?.name;

    let current = element.parentElement;
    let bestContainer = null;
    let depth = 0;
    const maxDepth = 4; // 限制层数，只找最近的容器

    while (current && current !== document.body && depth < maxDepth) {
      // 检查当前容器内有多少组选项（通过不同的 name 判断）
      const allInputs = current.querySelectorAll(
        'input[type="radio"], input[type="checkbox"]'
      );
      const names = new Set();
      allInputs.forEach((inp) => {
        if (inp.name) names.add(inp.name);
      });

      // 如果这个容器只包含一道题的选项（1个name），就是我们要的
      if (names.size === 1 && allInputs.length >= 2) {
        bestContainer = current;
        // 继续向上找一层，看看父元素是否也只包含这一道题
        // 但不要找太多层
      } else if (names.size > 1) {
        // 包含多道题了，停止，使用上一个找到的容器
        break;
      }

      // 如果没有 input，检查是否有可点击的选项元素
      if (allInputs.length === 0) {
        const options = current.querySelectorAll(
          '.option, [class*="option"], [class*="choice"]'
        );
        if (options.length >= 2 && options.length <= 6) {
          bestContainer = current;
        }
      }

      current = current.parentElement;
      depth++;
    }

    // 如果没找到，返回选项的直接父元素的父元素
    return (
      bestContainer ||
      element.parentElement?.parentElement ||
      element.parentElement ||
      element
    );
  }

  // 一道题处理完的收尾：撤掉高亮；答上了才打绿框
  function finishQuestion(question, questionContainer) {
    if (!questionContainer) return;
    removeHighlight(questionContainer);
    if (question.answered) {
      markAsCompleted(questionContainer);
    }
  }

  // 标记题目为已完成（绿框）。重复打是幂等的，所以重新扫描后再答一遍也不会丢绿框
  function markAsCompleted(element) {
    if (!pageMarksEnabled || !element) return;

    removeHighlight(element);
    rememberInlineStyles(element);
    element.style.outline = "2px solid #22c55e";
    element.style.outlineOffset = "2px";
  }

  // 答案格式归一：AI 有时回「B. 巴黎」「B、巴黎」「b．巴黎」，而不是光秃秃的选项字母。
  // 先用整个答案精确对一遍选项，对得上就绝不归一；对不上时只取开头的字母，而且这个字母必须是本题的选项 label。
  // 单选 / 判断按整串；多选的数组逐项处理，整串按「A. 文字，C. 文字」这种写法里出现的字母取。返回是否归一过
  function normalizeAnswerForQuestion(question, index) {
    const labels = new Set((question.options || []).map((option) => String(option.label).toUpperCase()));
    if (labels.size === 0 || question.answer == null) return false;

    const exact = (item) => labels.has(String(item).trim().toUpperCase());
    // 「B. 巴黎」「B、巴黎」「b．巴黎」：字母后面紧跟标点，才当成「字母 + 选项文字」
    const leadingLetter = (text) => {
      const match = String(text).trim().match(/^([A-Za-z])\s*[.．、,:：)）]/);
      if (!match) return null;
      const letter = match[1].toUpperCase();
      return labels.has(letter) ? letter : null;
    };

    let changed = false;
    if (question.type === "multiple") {
      if (Array.isArray(question.answer)) {
        const normalized = question.answer.map((item) => {
          if (exact(item)) return item;
          const letter = leadingLetter(item);
          if (!letter) return item;
          changed = true;
          return letter;
        });
        if (changed) question.answer = normalized;
      } else {
        const text = String(question.answer).trim();
        // 光秃秃的字母串（"AC"）：applyMultipleAnswerDirectly 会按字母拆，精确对得上就不动
        const letters = text
          .toUpperCase()
          .split("")
          .filter((letter) => /^[A-Z]$/.test(letter));
        if (!(letters.length > 0 && letters.every((letter) => labels.has(letter)))) {
          const found = [];
          const pattern = /(?:^|[\s，,、;；])([A-Za-z])\s*[.．、,:：)）]/g;
          let match;
          while ((match = pattern.exec(text))) found.push(match[1].toUpperCase());
          if (found.length > 0 && found.every((letter) => labels.has(letter))) {
            question.answer = found;
            changed = true;
          }
        }
      }
    } else {
      const text = String(question.answer).trim();
      if (!exact(text)) {
        const letter = leadingLetter(text);
        if (letter) {
          question.answer = letter;
          changed = true;
        }
      }
    }

    if (changed) {
      sendLog(
        "info",
        `第 ${index + 1} 题的答案不是标准选项字母，已按开头的字母填写（现在填 ${JSON.stringify(question.answer)}）`
      );
    }
    return changed;
  }

  // 直接应用答案（使用AI返回的选择器）
  async function applyAnswerDirectly(question) {
    switch (question.type) {
      case "single":
      case "judge":
        await applySingleAnswerDirectly(question);
        break;
      case "multiple":
        await applyMultipleAnswerDirectly(question);
        break;
      case "fill":
        await applyFillAnswerDirectly(question);
        break;
    }
  }

  // 单选题 - 直接点击对应选项
  async function applySingleAnswerDirectly(question) {
    const answerLetter = String(question.answer).toUpperCase();

    for (const option of question.options) {
      if (option.label.toUpperCase() === answerLetter) {
        // 点击落点：模板指定了 clickTarget 就用它（问卷星的处理器在 .ui-radio 上，
        // 直接点隐藏 input 会被 preventDefault 回滚）；否则点选项元素本身
        let element = option.clickElement || option.element;

        // 如果element无效，尝试重新查询
        if (!element && option.selector) {
          element = safeQuerySelector(option.selector);
        }

        if (element) {
          await clickElement(element);
          console.log(`[AI答题助手] 单选已点击: ${option.label}`);
        } else {
          console.warn(
            `[AI答题助手] 找不到选项元素: ${option.label}, selector: ${option.selector}`
          );
        }
        break;
      }
    }
  }

  // 多选题 - 点击所有正确选项
  async function applyMultipleAnswerDirectly(question) {
    let answers = question.answer;

    // 确保answers是数组
    if (typeof answers === "string") {
      answers = answers
        .split("")
        .filter((c) => /[A-Z]/i.test(c))
        .map((c) => c.toUpperCase());
    } else if (Array.isArray(answers)) {
      answers = answers.map((a) => String(a).toUpperCase());
    }

    console.log(`[AI答题助手] 多选答案:`, answers, `| 题目: ${question.text.substring(0, 30)}`);
    console.log(`[AI答题助手] 可用选项:`, question.options.map(o => `${o.label}=${o.text}`));

    for (const option of question.options) {
      if (answers.includes(option.label.toUpperCase())) {
        // 点击落点和单选一样：模板指定了 clickTarget 就用它
        let element = option.clickElement || option.element;

        if (!element && option.selector) {
          element = safeQuerySelector(option.selector);
        }

        if (element) {
          await clickElement(element);
          console.log(`[AI答题助手] 多选已点击: ${option.label}`);
          await sleep(200);
        } else {
          console.warn(
            `[AI答题助手] 找不到选项元素: ${option.label}, selector: ${option.selector}`
          );
        }
      }
    }
  }

  // 填空题 - 填写答案
  async function applyFillAnswerDirectly(question) {
    let answers = question.answer;

    // 确保answers是数组
    if (!Array.isArray(answers)) {
      answers = [answers];
    }

    // 获取第一个输入框
    let inputElement = null;

    for (const inputInfo of question.inputs) {
      let element = inputInfo.element;
      if (!element && inputInfo.selector) {
        element = safeQuerySelector(inputInfo.selector);
      }
      if (element) {
        inputElement = element;
        break;
      }
    }

    if (!inputElement) {
      console.warn(`[AI答题助手] 找不到填空题输入框`);
      return;
    }

    // 将所有答案合并为一个字符串填入同一个输入框
    // 如果只有一个答案，直接使用；多个答案用中文分号 "；" 分隔
    const combinedAnswer =
      answers.length === 1
        ? String(answers[0])
        : answers.map((a) => String(a)).join("；");

    await fillInput(inputElement, combinedAnswer);
    console.log(`[AI答题助手] 填空已填写: ${combinedAnswer}`);
  }

  // 填写输入框
  async function fillInput(element, value) {
    element.focus();
    await sleep(50);

    // 清空现有值
    element.value = "";

    // 设置新值
    element.value = value;

    // 触发各种事件确保框架能检测到变化
    element.dispatchEvent(new Event("input", { bubbles: true }));
    element.dispatchEvent(new Event("change", { bubbles: true }));
    element.dispatchEvent(new KeyboardEvent("keyup", { bubbles: true }));
    element.dispatchEvent(new KeyboardEvent("keydown", { bubbles: true }));

    element.blur();
  }

  // Stop answering：在途的那一题做完就停，不再发新的答题请求
  function stopAnswering() {
    isRunning = false;
    // 让还在跑的那一轮作废：它的收尾不归它管，免得把下一轮误杀
    currentRunId++;
    // 手动暂停：自动流程和落盘的续答记录一起清掉
    autoFlow = null;
    clearAutoSession().catch((error) => {
      console.warn("[AI答题助手] 清除续答记录失败:", error);
    });
    notifyStateChange();
  }

  // ---- 续答会话 ----
  // 点了「下一题」整页跳转时，本文档随即卸载，答题状态全丢。所以翻页前把「正在自动答题」落盘，
  // 新页面的脚本启动时读到记录就接着答。记录存在 chrome.storage.local 的 autoNext:<tabId>：
  // { tabId, origin, page, unansweredPages, previousFingerprint, clickedAt, expiresAt, answered, unanswered }

  // 读这个标签页的续答记录。不是给这个标签页的、不是这个站点的、过期了的、格式不对的，一律当没有
  async function readAutoSession() {
    if (myTabId === null) return null;
    const key = AUTO_SESSION_PREFIX + myTabId;
    const record = (await chrome.storage.local.get(key))[key];
    if (!record || typeof record !== "object") return null;
    if (record.tabId !== myTabId) return null;
    if (record.origin !== window.location.origin) return null;
    if (!(Date.now() < record.expiresAt)) return null;
    if (!Number.isInteger(record.page) || record.page < 1) return null;
    if (!Array.isArray(record.unansweredPages)) return null;
    return record;
  }

  // 落盘续答记录（翻页前用），等新页面的脚本接手。answered / unanswered：到这一页为止答上几题、几题没答上，
  // 新页面接着数，流程结束时的汇报才对
  async function writeAutoSession({
    page,
    unansweredPages,
    previousFingerprint,
    expiresAt,
    answered = 0,
    unanswered = 0,
  }) {
    if (myTabId === null) return;
    await chrome.storage.local.set({
      [AUTO_SESSION_PREFIX + myTabId]: {
        tabId: myTabId,
        origin: window.location.origin,
        page,
        unansweredPages,
        previousFingerprint,
        clickedAt: Date.now(),
        expiresAt,
        answered,
        unanswered,
      },
    });
  }

  // 清掉本标签页的续答记录。还不知道自己在哪个标签页的时候（普通页面启动不问标签页 id）：
  // 先看存储里有没有续答记录，一条都没有就不用问；有才问一次标签页 id，再清自己的那一条
  async function clearAutoSession() {
    if (myTabId === null) {
      let keys;
      try {
        keys = await chrome.storage.local.getKeys();
      } catch (error) {
        console.warn("[AI答题助手] 读不到存储，这次不清续答记录:", error);
        return;
      }
      if (!keys.some((key) => key.startsWith(AUTO_SESSION_PREFIX))) return;
      await ensureTabId();
      if (myTabId === null) return;
    }
    await chrome.storage.local.remove(AUTO_SESSION_PREFIX + myTabId);
  }

  // 问一次 background：本页在哪个标签页里。拿不到（不是标签页环境）就 resolve(null)
  function requestTabId() {
    return new Promise((resolve) => {
      chrome.runtime.sendMessage({ action: "getTabId" }, (response) => {
        if (chrome.runtime.lastError) {
          console.warn("[AI答题助手] 取不到标签页 id，不做续答:", chrome.runtime.lastError.message);
          resolve(null);
        } else {
          resolve(response && Number.isInteger(response.tabId) ? response.tabId : null);
        }
      });
    });
  }

  // 用得着标签页 id 的时候才去问（接手记录之前、翻页写记录之前）；拿不到就一直是 null：不做续答，也不写记录
  async function ensureTabId() {
    if (myTabId !== null) return;
    myTabId = await requestTabId();
  }

  // 脚本启动时调用。先只读存储（不唤醒后台）：一条 autoNext: 开头的键都没有，或者都过期了，就不去问标签页 id；
  // 存储里有没过期的记录才问，是给这个标签页的才接手
  async function initAutoNext() {
    // 页面刚初始化（尤其是整页跳转过来）时，不管接没接上续答记录，都至少告诉面板一次现在没在答题，
    // 面板才不会停在旧的「答题中」
    let keys;
    try {
      keys = await chrome.storage.local.getKeys();
    } catch (error) {
      console.warn("[AI答题助手] 读不到存储，不做续答:", error);
      notifyStateChange();
      return;
    }
    const sessionKeys = keys.filter((key) => key.startsWith(AUTO_SESSION_PREFIX));
    if (sessionKeys.length === 0) {
      notifyStateChange();
      return;
    }

    const stored = await chrome.storage.local.get(sessionKeys);
    const live = sessionKeys.some((key) => {
      const record = stored[key];
      return (
        Boolean(record) &&
        typeof record === "object" &&
        Number.isFinite(record.expiresAt) &&
        Date.now() < record.expiresAt
      );
    });
    if (!live) {
      notifyStateChange();
      return;
    }

    myTabId = await requestTabId();
    if (myTabId !== null) {
      await resumeAutoSession();
    } else {
      notifyStateChange();
    }
  }

  // 这个标签页上有没接上的续答记录就接手，接着自动答这一页。
  // 接手就占住「运行中」：等题目的时候面板上的「暂停」、网页里的开始 / 暂停键都能打断。
  // 没进答题流程就退出来的那些收场（没扫到题、被打断）在 finally 里把「运行中」复位
  async function resumeAutoSession() {
    const record = await readAutoSession();
    if (!record) {
      // 记录在这期间过期了、或者不是给这个标签页的：告诉面板现在没在答题
      notifyStateChange();
      return;
    }

    // 接手前先把记录删掉：这份记录只会被接一次
    await clearAutoSession();
    const resumeRunId = beginRun();
    let entered = false;
    try {
      sendLog("info", `已进入第 ${record.page} 题，继续自动答题`);

      // 整页跳转过来的页面可能还在渲染：等题目出现
      await waitForQuestions(AUTO_NEXT.READY_MS, resumeRunId);
      if (!runActive(resumeRunId)) return;

      const result = await scanCurrentPage(resumeRunId);
      if (!runActive(resumeRunId)) return;
      if (!result.success || result.count === 0) {
        sendLog("warning", `进入第 ${record.page} 题后没找到题目，已停止`);
        return;
      }

      // 和翻页前那一页一字不差：不答（S4）
      const fingerprint = pageFingerprint();
      if (fingerprint && fingerprint === record.previousFingerprint) {
        sendLog("warning", "翻页后的题目和上一题相同，已停止");
        return;
      }

      // 进流程的前一刻才把 autoFlow 立好：等题目、扫描期间用户手动开始的一轮不会错拿续答的页号
      autoFlow = createAutoFlow(record.page, record.unansweredPages, record.previousFingerprint);
      autoFlow.answered = Number.isInteger(record.answered) ? record.answered : 0;
      autoFlow.unanswered = Number.isInteger(record.unanswered) ? record.unanswered : 0;
      entered = true;
      await continueAutoFlow(resumeRunId);
    } finally {
      // 没进答题流程就退出来的：不算「完成」，只把「运行中」复位；被暂停、被新一轮顶替的那一轮不碰状态
      if (!entered && runActive(resumeRunId)) {
        isRunning = false;
        autoFlow = null;
        notifyStateChange();
      }
    }
  }

  // 等题目出现：每 300ms 看一次页面上有没有题。等到了、到点、被打断都返回，由调用方分辨
  async function waitForQuestions(ms, resumeRunId) {
    const deadline = Date.now() + ms;
    for (;;) {
      if (hasOptionQuestion()) return;
      if (!runActive(resumeRunId) || Date.now() >= deadline) return;
      await sleep(AUTO_NEXT.POLL_MS);
    }
  }

  // 页面上有没有「选项型」的题：候选题目容器里有 radio / checkbox，或者认得的题目容器里有选项样式的元素（至少两个）。
  // 只有文本框的候选不算有题：搜索框、登录框也是文本框，题目可能还没渲染出来。
  // 填空为主的页面（没有选项）要等满 15 秒才按「没找到题目」收尾
  function hasOptionQuestion() {
    const template = window.siteMatcher ? window.siteMatcher.matchTemplate(window.location.href) : null;
    const containerSelector = [
      ".question",
      ".exam-question",
      ".topic",
      ".subject",
      ".problem",
      template && template.selectors ? template.selectors.questionContainer : null,
    ]
      .filter(Boolean)
      .join(", ");
    return candidateQuestionElements().some((container) =>
      optionQuestionInside(container, templateOptionSelector(template), containerSelector)
    );
  }

  function optionQuestionInside(container, optionSelector, containerSelector) {
    if (container.querySelector('input[type="radio"], input[type="checkbox"]')) return true;
    if (!container.matches(containerSelector)) return false;
    return container.querySelectorAll(optionSelector).length >= 2;
  }

  // 选项元素的选择器：模板里各题型给了 optionItem 就用它们的；没有模板就用通用的选项样式
  function templateOptionSelector(template) {
    const types = template && template.selectors ? template.selectors.questionTypes : null;
    const selectors = Object.values(types || {})
      .filter((type) => type && typeof type === "object" && typeof type.optionItem === "string")
      .map((type) => type.optionItem);
    return selectors.length > 0 ? selectors.join(", ") : ".option, [class*=\"option\"], [class*=\"choice\"]";
  }

  // 逐题获取AI答案（只发送单道题目，不发送整页HTML）
  async function getAIAnswerForQuestion(question, context = {}) {
    let prompt = `请回答以下${getTypeLabel(question.type)}：\n\n`;
    prompt += `题目：${question.text}\n\n`;

    if (question.options && question.options.length > 0) {
      prompt += "选项：\n";
      question.options.forEach((opt) => {
        prompt += `${opt.label}. ${opt.text}\n`;
      });
      prompt += "\n";
    }

    if (
      question.type === "fill" &&
      question.inputs &&
      question.inputs.length > 1
    ) {
      prompt += `（共有 ${question.inputs.length} 个空需要填写）\n\n`;
    }

    if (context && context.bankCandidate) {
      const cand = context.bankCandidate;
      const c = cand.question || {};
      const score = typeof cand.score === "number" ? (cand.score * 100).toFixed(0) + "%" : "未知";
      prompt += `以下是本地题库中最相似的一道题（仅供参考，可能不完全一致）：\n`;
      prompt += `相似度：${score}\n`;
      prompt += `题库题目：${c.stem || ""}\n`;
      if (c.options && c.options.length > 0) {
        prompt += "题库选项：\n";
        c.options.forEach((opt) => {
          prompt += `${opt.label}. ${opt.text}\n`;
        });
      }
      if (c.answer !== undefined && c.answer !== null) {
        prompt += `题库答案：${Array.isArray(c.answer) ? c.answer.join(",") : c.answer}\n`;
      }
      if (c.analysis) {
        prompt += `题库解析：${c.analysis}\n`;
      }
      prompt += `请综合判断并输出最终答案。\n\n`;
    }

    prompt += `请严格按照JSON格式返回答案：
{
  "type": "${question.type}",
  "answer": ${
    question.type === "single"
      ? '"选项字母如B"'
      : question.type === "multiple"
      ? '["A", "C"]'
      : '["答案1", "答案2"]'
  },
  "explanation": "简短解释"
}

注意：
- 单选题answer为单个字母，如 "B"
- 多选题answer为字母数组，如 ["A", "C"]
- 填空题answer为答案数组，如 ["答案1"] 或 ["答案1", "答案2"]
- 只返回JSON，不要其他内容`;

    return new Promise((resolve, reject) => {
      chrome.runtime.sendMessage(
        {
          action: "callAI",
          config,
          prompt,
        },
        (response) => {
          if (chrome.runtime.lastError) {
            reject(new Error(chrome.runtime.lastError.message));
            return;
          }

          if (!response.success) {
            reject(new Error(response.error));
            return;
          }

          try {
            const answer = parseAIResponse(response.data);
            resolve(answer);
          } catch (e) {
            reject(new Error("解析AI响应失败: " + e.message));
          }
        }
      );
    });
  }

  // Get AI answer for a question (legacy, kept for compatibility)
  async function getAIAnswer(question) {
    return getAIAnswerForQuestion(question);
  }

  // Build prompt for AI
  function buildPrompt(question) {
    let prompt = `题目类型: ${getTypeLabel(question.type)}\n\n`;
    prompt += `题目: ${question.text}\n\n`;

    if (question.options.length > 0) {
      prompt += "选项:\n";
      question.options.forEach((opt) => {
        prompt += `${opt.label}. ${opt.text}\n`;
      });
    }

    if (question.type === "fill") {
      prompt += `\n这是一道填空题，请给出填空的答案。`;
      if (question.inputs.length > 1) {
        prompt += `共有 ${question.inputs.length} 个空需要填写。`;
      }
    }

    return prompt;
  }

  // Get type label
  /**
   * 将题库匹配结果转换为可应用的答案格式
   * 处理: 判断题→单选转换、选项文本回退匹配、填空题直接传递
   */
  function convertBankAnswer(bankQuestion, scannedQuestion) {
    const bankType = bankQuestion.type;
    const scanType = scannedQuestion.type;
    const rawAnswer = bankQuestion.answer ?? '';

    const parseLetterArray = (val) => {
      if (Array.isArray(val)) return val;
      if (typeof val !== 'string') return [];
      const letters = val
        .toUpperCase()
        .replace(/[，,；;、\s]/g, '')
        .match(/[A-F]/g);
      return letters ? [...new Set(letters)] : [];
    };

    const bankAnswerArray = Array.isArray(rawAnswer)
      ? rawAnswer
      : (bankQuestion.answerArray || []);

    // 1. 填空题：直接使用答案文本
    if (scanType === 'fill') {
      const fillAnswers = Array.isArray(rawAnswer)
        ? rawAnswer
        : (rawAnswer ? [rawAnswer] : []);
      return {
        success: true,
        type: 'fill',
        answer: fillAnswers.length > 0 ? fillAnswers : bankAnswerArray,
        explanation: '[本地题库]'
      };
    }

    // 2. 判断题→单选转换：题库答案是"对/错"，需要匹配页面选项
    if (bankType === 'judge' && scanType === 'single') {
      const rawText = String(rawAnswer || '');
      const isCorrect = /^[对是√正确true✓]+$/i.test(rawText.replace(/[,;、，；\s]/g, ''));
      const isWrong = /^[错否×不正确false✗]+$/i.test(rawText.replace(/[,;、，；\s]/g, ''));

      if (isCorrect || isWrong) {
        // 尝试通过选项文本匹配
        for (const opt of (scannedQuestion.options || [])) {
          const optText = (opt.text || '').trim();
          if (isCorrect && /^[对是正确√✓]/.test(optText)) {
            return { success: true, type: 'single', answer: opt.label, explanation: '[本地题库-判断]' };
          }
          if (isWrong && /^[错否不正确×✗]/.test(optText)) {
            return { success: true, type: 'single', answer: opt.label, explanation: '[本地题库-判断]' };
          }
        }
        // 常见约定：A=对/正确, B=错/不正确
        return { success: true, type: 'single', answer: isCorrect ? 'A' : 'B', explanation: '[本地题库-判断]' };
      }
    }

    // 3. 选择题：答案已经是字母格式
    const letterArray = bankAnswerArray.length > 0 ? bankAnswerArray : parseLetterArray(rawAnswer);
    if (letterArray.length > 0 && letterArray.every(a => /^[A-Z]$/i.test(a))) {
      const answer = scanType === 'single'
        ? letterArray[0].toUpperCase()
        : letterArray.map(a => a.toUpperCase());
      return { success: true, type: scanType, answer, explanation: '[本地题库]' };
    }

    // 4. 答案是文本而非字母 - 通过选项文本匹配找到对应字母
    if (bankAnswerArray.length > 0 && scannedQuestion.options && scannedQuestion.options.length > 0) {
      const matchedLabels = [];
      for (const bankAns of bankAnswerArray) {
        const norm = (bankAns || '').replace(/[^a-z0-9\u4e00-\u9fff]/gi, '').toLowerCase();
        for (const opt of scannedQuestion.options) {
          const optNorm = (opt.text || '').replace(/[^a-z0-9\u4e00-\u9fff]/gi, '').toLowerCase();
          if (optNorm === norm || optNorm.includes(norm) || norm.includes(optNorm)) {
            matchedLabels.push(opt.label.toUpperCase());
            break;
          }
        }
      }
      if (matchedLabels.length > 0) {
        const answer = scanType === 'single' ? matchedLabels[0] : matchedLabels;
        return { success: true, type: scanType, answer, explanation: '[本地题库-文本匹配]' };
      }
    }

    // 5. 兜底：直接使用原始答案
    const finalAnswer = bankAnswerArray.length === 1 ? bankAnswerArray[0] : bankAnswerArray;
    return {
      success: true,
      type: scanType,
      answer: finalAnswer,
      explanation: '[本地题库]'
    };
  }

  function getTypeLabel(type) {
    const labels = {
      single: "单选题",
      multiple: "多选题",
      fill: "填空题",
    };
    return labels[type] || type;
  }

  // Parse AI response
  function parseAIResponse(responseText) {
    // Try to extract JSON from response
    let jsonStr = responseText;

    // Handle markdown code blocks
    const jsonMatch = responseText.match(/```(?:json)?\s*([\s\S]*?)```/);
    if (jsonMatch) {
      jsonStr = jsonMatch[1];
    }

    // Try to find JSON object
    const objMatch = jsonStr.match(/\{[\s\S]*\}/);
    if (objMatch) {
      jsonStr = objMatch[0];
    }

    jsonStr = jsonStr.trim();

    // 1. 直接解析
    try {
      return JSON.parse(jsonStr);
    } catch (e) {
      // continue to fallback
    }

    // 2. 修复常见 JSON 问题后重试
    try {
      let fixed = jsonStr
        .replace(/,\s*([}\]])/g, "$1")           // 移除尾逗号
        .replace(/'/g, '"')                       // 单引号→双引号
        .replace(/[\r\n]+/g, " ")                 // 换行→空格
        .replace(/\t/g, " ");                     // Tab→空格
      return JSON.parse(fixed);
    } catch (e) {
      // continue to fallback
    }

    // 3. 只提取 answer 字段（核心数据），跳过容易出错的 explanation
    try {
      // 匹配 "answer": "X" 或 "answer": ["A","B"]
      const answerMatch = jsonStr.match(/"answer"\s*:\s*("(?:[^"\\]|\\.)*"|\[[\s\S]*?\])/);
      const typeMatch = jsonStr.match(/"type"\s*:\s*"(single|multiple|fill)"/);
      if (answerMatch) {
        const answerValue = JSON.parse(answerMatch[1]);
        return {
          type: typeMatch ? typeMatch[1] : "single",
          answer: answerValue,
          explanation: ""
        };
      }
    } catch (e) {
      // continue to fallback
    }

    // 4. 最后兜底：直接从文本提取答案字母
    const letterMatch = jsonStr.match(/"answer"\s*:\s*"([A-Z])"/);
    if (letterMatch) {
      return { type: "single", answer: letterMatch[1], explanation: "" };
    }
    const arrayMatch = jsonStr.match(/"answer"\s*:\s*\[\s*"([A-Z])"(?:\s*,\s*"([A-Z])")*\s*\]/);
    if (arrayMatch) {
      const letters = arrayMatch[0].match(/"([A-Z])"/g).map(s => s.replace(/"/g, ""));
      return { type: "multiple", answer: letters, explanation: "" };
    }

    throw new Error("无法从AI响应中提取答案: " + jsonStr.substring(0, 100));
  }

  // Apply answer to question
  async function applyAnswer(question, answer) {
    switch (question.type) {
      case "single":
        await applySingleAnswer(question, answer);
        break;
      case "multiple":
        await applyMultipleAnswer(question, answer);
        break;
      case "fill":
        await applyFillAnswer(question, answer);
        break;
    }
  }

  // Apply single choice answer
  async function applySingleAnswer(question, answer) {
    const answerLetter = String(answer.answer).toUpperCase();

    for (const option of question.options) {
      if (option.label === answerLetter) {
        await clickElement(option.element);
        break;
      }
    }
  }

  // Apply multiple choice answer
  async function applyMultipleAnswer(question, answer) {
    let answers = answer.answer;
    if (typeof answers === "string") {
      answers = answers.split("").filter((c) => /[A-Z]/.test(c));
    }

    for (const option of question.options) {
      if (answers.includes(option.label)) {
        await clickElement(option.element);
        await sleep(200);
      }
    }
  }

  // Apply fill-in-the-blank answer
  async function applyFillAnswer(question, answer) {
    let answers = answer.answer;
    if (!Array.isArray(answers)) {
      answers = [answers];
    }

    for (let i = 0; i < Math.min(answers.length, question.inputs.length); i++) {
      const input = question.inputs[i];
      const value = String(answers[i]);

      // Focus and fill
      input.focus();
      await sleep(100);

      // Clear existing value
      input.value = "";

      // Set new value
      input.value = value;

      // Trigger events
      input.dispatchEvent(new Event("input", { bubbles: true }));
      input.dispatchEvent(new Event("change", { bubbles: true }));
      input.dispatchEvent(new KeyboardEvent("keyup", { bubbles: true }));

      await sleep(100);
    }
  }

  // 点击选项并让它选中：每个目标只点一次，已经选中的不再点
  async function clickElement(element) {
    if (!element) {
      console.warn("[AI答题助手] clickElement: element为空");
      return;
    }

    console.log("[AI答题助手] 点击元素:", element.tagName, element.className);

    const isChoiceInput =
      element.tagName === "INPUT" &&
      ["radio", "checkbox"].includes(element.type?.toLowerCase());

    // 1. 目标是 radio / checkbox，或者里面包着一个：已经选中就不再点
    const choiceInput = isChoiceInput
      ? element
      : element.querySelector('input[type="radio"], input[type="checkbox"]');
    if (choiceInput?.checked) {
      console.log("[AI答题助手] 已经选中，不再点击");
      return;
    }
    // 没有 input 的自定义选项（考试宝这类）：模板说了选中态是哪个 class，已经带上了也不再点
    const selectedClass = !choiceInput && getOptionSelectedClass();
    if (selectedClass && element.classList.contains(selectedClass)) {
      console.log("[AI答题助手] 已经选中，不再点击");
      return;
    }

    // 2. radio / checkbox：点一次，让它变成选中
    if (isChoiceInput) {
      // 优先点击关联的label（腾讯问卷需要这样）
      if (element.id) {
        const label = document.querySelector(`label[for="${element.id}"]`);
        if (label) {
          console.log("[AI答题助手] 找到关联label，点击label");
          label.click();
          await sleep(50);
          if (element.checked) {
            console.log("[AI答题助手] 通过label点击成功");
            return;
          }
        }
      }

      // 点击 Vue / React 组件包装器（如 .ws-checkbox, .ws-radio 等）
      const wrapper = element.closest(
        '.ws-checkbox, .ws-radio, [role="checkbox"], [role="radio"]'
      );
      if (wrapper) {
        console.log("[AI答题助手] 找到组件包装器，点击wrapper:", wrapper.className);
        wrapper.click();
        await sleep(50);
        return;
      }

      // input.click() 自己会切换选中状态，并派发 click / input / change 各一次
      element.click();
      return;
    }

    // 3. 其他 input：只派发事件
    if (element.tagName === "INPUT") {
      element.dispatchEvent(
        new MouseEvent("click", { bubbles: true, cancelable: true })
      );
      element.dispatchEvent(new Event("change", { bubbles: true }));
      element.dispatchEvent(new Event("input", { bubbles: true }));
      return;
    }

    // 4. 没有 input 的选项（或者里面包着没选中的 input）：只点一次
    if (typeof element.click === "function") {
      element.click();
    } else {
      element.dispatchEvent(
        new MouseEvent("click", { bubbles: true, cancelable: true, view: window })
      );
    }

    // 5. 对于某些框架，可能需要触发mousedown/mouseup
    element.dispatchEvent(new MouseEvent("mousedown", { bubbles: true }));
    await sleep(50);
    element.dispatchEvent(new MouseEvent("mouseup", { bubbles: true }));

    // 6. 点的是外层、里面包着原生 radio / checkbox 的：点外层不会激活它（选择器指向包着 input 的 li、div 时就是这样）。
    //    等一小会儿让外层自己的处理器先跑，还没选中就给里面的 input 补点一次。
    //    没有原生 input 的选项（考试宝这类）到这就结束；外层已经把里面勾上的也不再点
    const innerChoice = nativeChoiceInside(element);
    if (innerChoice && !innerChoice.checked) {
      await sleep(100);
      if (!innerChoice.checked) {
        console.log("[AI答题助手] 外层点完了，里面的选项还没选中，补点一次");
        innerChoice.click();
      }
    }
  }

  // 目标里面包着的那个原生 radio / checkbox；目标是没有包住 input 的 label 时，看它 for 指向的那个。没有就返回 null
  function nativeChoiceInside(element) {
    if (typeof element.querySelector !== "function") return null;
    const inner = element.querySelector('input[type="radio"], input[type="checkbox"]');
    if (inner) return inner;
    const linked = element instanceof HTMLLabelElement ? element.control : null;
    return linked && isChoiceInput(linked) ? linked : null;
  }

  // Scroll to element
  function scrollToElement(element) {
    if (!element) return;
    element.scrollIntoView({ behavior: "smooth", block: "center" });
  }

  // Highlight element - 高亮当前正在处理的题目（绿色流动光效）
  function highlightElement(element) {
    if (!pageMarksEnabled || !element) return;

    // 记下原来的内联样式，撤高亮时原样还原
    rememberInlineStyles(element);

    // 确保元素有定位以便添加伪元素
    if (getComputedStyle(element).position === "static") {
      element.style.position = "relative";
    }

    // 添加流动光效样式（如果还没添加）
    if (!document.getElementById("ai-answer-highlight-style")) {
      const style = document.createElement("style");
      style.id = "ai-answer-highlight-style";
      style.textContent = `
        @keyframes ai-border-flow {
          0% { background-position: 0% 50%; }
          50% { background-position: 100% 50%; }
          100% { background-position: 0% 50%; }
        }
        .ai-answer-processing {
          position: relative !important;
        }
        .ai-answer-processing::before {
          content: '';
          position: absolute;
          top: -3px;
          left: -3px;
          right: -3px;
          bottom: -3px;
          background: linear-gradient(90deg, #3b82f6, #6366f1, #8b5cf6, #6366f1, #3b82f6);
          background-size: 300% 100%;
          border-radius: 8px;
          z-index: -1;
          animation: ai-border-flow 2s ease infinite;
        }
        .ai-answer-processing::after {
          content: '';
          position: absolute;
          top: 0;
          left: 0;
          right: 0;
          bottom: 0;
          background: white;
          border-radius: 6px;
          z-index: -1;
        }
      `;
      document.head.appendChild(style);
    }

    // 应用高亮样式
    element.style.boxShadow = "0 0 20px rgba(59, 130, 246, 0.5)";
    element.style.transition = "all 0.3s ease";
    element.style.zIndex = "1";

    // 添加动画类
    element.classList.add("ai-answer-processing");
  }

  // Remove highlight - 移除高亮（记录留着，关掉开关清标记时还要用它还原）
  function removeHighlight(element) {
    if (!element) return;

    // 没记录就说明没动过它的内联样式
    const saved = markedElements.get(element);
    if (saved) {
      restoreInlineStyles(element, saved);
    }

    // 移除动画类
    element.classList.remove("ai-answer-processing");
  }

  // 记下元素当前的内联样式；已经记过的不覆盖（要的是动它之前的值）
  function rememberInlineStyles(element) {
    if (markedElements.has(element)) return;
    markedElements.set(element, {
      outline: element.style.outline,
      outlineOffset: element.style.outlineOffset,
      boxShadow: element.style.boxShadow,
      position: element.style.position,
      zIndex: element.style.zIndex,
      transition: element.style.transition,
    });
  }

  // 把内联样式写回记下的值；全空的话 style 属性整个去掉
  function restoreInlineStyles(element, saved) {
    element.style.outline = saved.outline;
    element.style.outlineOffset = saved.outlineOffset;
    element.style.boxShadow = saved.boxShadow;
    element.style.position = saved.position;
    element.style.zIndex = saved.zIndex;
    element.style.transition = saved.transition;
    if (element.style.length === 0) {
      // 直接 removeAttribute("style") 不够：刚用脚本改过内联样式的元素上，属性会被写回成 style=""。
      // 先显式写成空串，让浏览器把内联样式表和属性对齐，再移除才真的移掉
      element.setAttribute("style", "");
      element.removeAttribute("style");
    }
  }

  // 关掉页面标记时：动过的元素全部还原，注入的样式也拿掉，小提示也撤掉
  function clearPageMarks() {
    for (const [element, saved] of markedElements) {
      restoreInlineStyles(element, saved);
      element.classList.remove("ai-answer-processing");
    }
    markedElements.clear();
    document.getElementById("ai-answer-highlight-style")?.remove();
    removePageToast();
  }

  // 页面底部居中的小提示，2 秒后自己消失；2 秒内再提示就原地换文字、重新计时。
  // 页面标记关着就不建节点：页面上不留任何东西
  function showPageToast(text) {
    if (!pageMarksEnabled || !document.body) return;

    if (pageToastElement && pageToastElement.isConnected) {
      pageToastElement.textContent = text;
    } else {
      const toast = document.createElement("div");
      toast.id = "ai-answer-page-toast";
      toast.textContent = text;
      toast.style.cssText =
        "position:fixed;left:50%;bottom:24px;transform:translateX(-50%);z-index:2147483647;pointer-events:none;" +
        'max-width:80vw;padding:10px 18px;border-radius:999px;background:rgba(17,24,39,0.92);color:#fff;' +
        'font:14px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;' +
        "white-space:nowrap;text-align:center;box-shadow:0 6px 20px rgba(0,0,0,0.25)";
      document.body.appendChild(toast);
      pageToastElement = toast;
    }

    clearTimeout(pageToastTimer);
    pageToastTimer = setTimeout(removePageToast, 2000);
  }

  function removePageToast() {
    clearTimeout(pageToastTimer);
    pageToastTimer = null;
    if (pageToastElement) {
      pageToastElement.remove();
      pageToastElement = null;
    }
  }

  function setPageMarksEnabled(enabled) {
    if (enabled === pageMarksEnabled) return;
    pageMarksEnabled = enabled;
    if (!enabled) {
      clearPageMarks();
    }
  }

  // 重新读一次开关；读取失败就保持现在的值。
  // 版本号：期间又有新的读取或存储变更事件时，这次的结果已经过时，丢掉
  async function refreshPageMarksEnabled() {
    const version = ++pageMarksVersion;
    let enabled;
    try {
      enabled = await AppSettings.getPageMarksEnabled();
    } catch (e) {
      console.warn("[AI答题助手] 读取页面标记开关失败，保持当前设置:", e);
      return;
    }
    if (version === pageMarksVersion) {
      setPageMarksEnabled(enabled);
    }
  }

  // 面板没开时这些消息没人收；回调里读一下 lastError，控制台就不会冒出未捕获的错误
  const ignoreLastError = () => {
    void chrome.runtime.lastError;
  };

  // 扩展重新加载后这份脚本成了孤儿，sendMessage 会直接抛 "Extension context invalidated"。
  // 状态类消息发不出去不值得让页面报错，收住并留一行日志
  function sendToBackground(message) {
    try {
      chrome.runtime.sendMessage(message, ignoreLastError);
    } catch (error) {
      console.warn("[AI答题助手] 消息发不出去（扩展可能已经重新加载）:", error.message);
    }
  }

  // Send log to popup
  function sendLog(level, text) {
    sendToBackground({ type: "log", level, text });
  }

  // Update stats in popup
  function updateStats() {
    sendToBackground({
      type: "updateStats",
      questionCount: questions.length,
      answeredCount,
    });
  }

  // Send complete message
  function sendComplete() {
    sendToBackground({ type: "complete", answeredCount });
  }

  // 把当前状态推给面板：扫描结束、开始答题、暂停、答完的时候各发一次，
  // 这样在网页里按快捷键做的操作，面板上的数字和按钮也跟着变
  function notifyStateChange() {
    sendToBackground({
      type: "stateChange",
      isRunning,
      isScanning,
      questionCount: questions.length,
      answeredCount,
    });
  }

  // Sleep utility
  function sleep(ms) {
    return new Promise((resolve) => setTimeout(resolve, ms));
  }

  // Initialize
  console.log("AI自动答题助手已加载");

  // 页面标记开关：启动时读一次，之后跟着存储里的变化走
  refreshPageMarksEnabled();
  // 快捷键也是：启动时读一次，设置里改了立刻生效
  refreshHotkeys();
  AppSettings.onChange((changes) => {
    if (changes.pageMarks) {
      pageMarksVersion++;
      setPageMarksEnabled(changes.pageMarks.newValue !== false);
    }
    if (changes.hotkeys) {
      refreshHotkeys();
    }
  });

  // 网页里的快捷键：面板没开也能扫描、开始 / 暂停
  window.addEventListener("keydown", onHotkey, true);

  // 续答：上一页答完点了「下一题」整页跳到这里的，接着自动答这一页
  initAutoNext().catch((error) => {
    console.warn("[AI答题助手] 续答接手失败:", error);
    // 接手过程出了意外：至少让面板知道这次没有进入答题
    notifyStateChange();
  });

  // 初始化模板系统。这次初始化的请求留给扫描：整页跳转刚过来那一下模板可能还没加载完，扫描前先等它就绪
  if (window.templateManager) {
    templateReadyPromise = window.templateManager.init();
    templateReadyPromise
      .then(() => {
        console.log("模板系统初始化完成");
      })
      .catch((error) => {
        console.error("模板系统初始化失败:", error);
      });
  }
})();
