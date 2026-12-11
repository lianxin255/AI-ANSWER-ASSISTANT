// Background Service Worker
// Handles API calls to avoid CORS issues

// AI 请求的超时时长（毫秒），默认 90 秒：接口到点还不回包，这次请求就按失败处理（见 fetchWithTimeout）。
// 这不是给用户的功能：没有设置界面，也不写进存储。它挂在 service worker 的全局上，
// 是为了让验证脚本（tests/specs/ai-timeout.spec.mjs）把它改短后跑用例；每次请求时读它。
// service worker 每次重新启动都会重跑这一行，所以改短的值不会留到下一次启动。
self.aiRequestTimeoutMs = 90000;

// 初始化
chrome.runtime.onInstalled.addListener(() => {
  // 设置侧边栏行为：点击图标时打开侧边栏
  chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: true });
});

// 点击插件图标时打开侧边栏
chrome.action.onClicked.addListener((tab) => {
  chrome.sidePanel.open({ tabId: tab.id });
});

// 统一消息监听器
chrome.runtime.onMessage.addListener((request, sender, sendResponse) => {
  switch (request.action) {
    case 'callAI':
      callAI(request.config, request.prompt, request.mode || 'answer')
        .then(response => sendResponse({ success: true, data: response }))
        .catch(error => sendResponse({ success: false, error: error.message }));
      return true;

    case 'analyzeHTML':
      callAI(request.config, request.prompt, 'analyze')
        .then(response => sendResponse({ success: true, data: response }))
        .catch(error => sendResponse({ success: false, error: error.message }));
      return true;

    case 'getBindingForUrl':
      handleGetBinding(request, sendResponse);
      return true;

    case 'setActiveBanks':
      handleSetActiveBanks(request, sendResponse);
      return true;

    case 'trackStats':
      sendStats(request.event).then(() => sendResponse({ success: true }));
      return true;

    // 内容脚本启动时问自己在哪个标签页里：续答记录按标签页区分
    case 'getTabId':
      sendResponse({ tabId: sender.tab ? sender.tab.id : null });
      break;

    // 面板点「暂停」时用：整页跳转进行中，页面上的脚本可能已经卸载，续答记录只能由这里清
    case 'clearAutoNextSession':
      removeAutoNextSession(request.tabId)
        .then(() => sendResponse({ success: true }))
        .catch(error => sendResponse({ success: false, error: error.message }));
      return true;
  }
});

// ============ 续答会话记录 ============
// 存在 chrome.storage.local 的 autoNext:<tabId>

async function removeAutoNextSession(tabId) {
  await chrome.storage.local.remove('autoNext:' + tabId);
}

// 标签页关掉时把它的续答记录清掉
chrome.tabs.onRemoved.addListener((tabId) => {
  removeAutoNextSession(tabId).catch((error) => {
    console.warn('[AI答题助手] 清除续答记录失败:', error);
  });
});

// ============ 题库管理消息处理 ============

async function handleGetBinding(request, sendResponse) {
  try {
    const result = await chrome.storage.local.get('bankSiteBindings');
    const bindings = result.bankSiteBindings || {};
    const hostname = new URL(request.url).hostname;
    let binding = null;

    // 精确域名匹配
    for (const [pattern, b] of Object.entries(bindings)) {
      if (hostname === pattern || hostname.endsWith('.' + pattern)) {
        binding = { pattern, ...b };
        break;
      }
      // 通配符匹配
      if (pattern.startsWith('*.')) {
        const base = pattern.slice(2);
        if (hostname === base || hostname.endsWith('.' + base)) {
          binding = { pattern, ...b };
          break;
        }
      }
    }

    // 附加题库名称信息
    if (binding && binding.boundBankIds) {
      const banksResult = await chrome.storage.local.get('questionBanks');
      const banks = banksResult.questionBanks || {};
      binding.banks = binding.boundBankIds.map(id => ({
        id,
        name: banks[id]?.name || id,
        questionCount: banks[id]?.questionCount || 0
      }));
    }

    sendResponse({ success: true, binding });
  } catch (e) {
    sendResponse({ success: false, error: e.message });
  }
}

async function handleSetActiveBanks(request, sendResponse) {
  try {
    const result = await chrome.storage.local.get('bankSiteBindings');
    const bindings = result.bankSiteBindings || {};
    if (bindings[request.sitePattern]) {
      bindings[request.sitePattern].activeBankIds = request.activeBankIds;
      await chrome.storage.local.set({ bankSiteBindings: bindings });
    }
    sendResponse({ success: true });
  } catch (e) {
    sendResponse({ success: false, error: e.message });
  }
}

// ============ AI API 调用 ============

/** 发 AI 请求，最多等 timeoutMs 毫秒：到点还没回包、或者响应体还没读完，就中止（abort）这次请求，
 *  换成看得懂的超时错误抛出；其它失败（断网等）原样抛出。
 *  响应头到了以后交给 readResponse(response) 读响应体，还在同一个计时器里；它的返回值就是本函数的返回值 */
async function fetchWithTimeout(url, options, timeoutMs, readResponse) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);

  try {
    const response = await fetch(url, { ...options, signal: controller.signal });
    return await readResponse(response);
  } catch (error) {
    // 不是超时触发的中止：原样抛出
    if (!controller.signal.aborted) throw error;

    console.error('[AI答题助手] API请求超时:', { url: url, timeoutMs: timeoutMs });
    throw new Error(`请求超时（${timeoutMs / 1000} 秒内没有响应），请检查网络或接口地址`);
  } finally {
    clearTimeout(timer);
  }
}

async function callAI(config, prompt, mode = 'answer') {
  const { baseUrl, apiKey, model } = config;

  // 如果baseUrl不包含完整路径，添加/chat/completions
  let url = baseUrl.replace(/\/$/, '');
  if (!url.endsWith('/chat/completions')) {
    url += '/chat/completions';
  }

  // 根据模式选择不同的系统提示
  const systemPrompts = {
    answer: `你是一个专业的答题助手。用户会给你题目，你需要分析题目并给出正确答案。

请严格按照以下JSON格式返回答案：
{
  "type": "single|multiple|fill",
  "answer": "答案内容",
  "explanation": "简短解释"
}

对于不同题型的答案格式：
- 单选题(single): answer为选项字母，如 "A" 或 "B"
- 多选题(multiple): answer为选项字母数组，如 ["A", "B", "C"]
- 填空题(fill): answer为填空内容，如果有多个空，用数组表示 ["答案1", "答案2"]

注意：
1. 只返回JSON，不要有其他内容
2. 确保JSON格式正确
3. 答案要准确`,

    analyze: `你是一个专业的网页结构分析助手。你需要分析HTML页面结构，识别其中的题目结构（单选题、多选题、填空题）。

【重要】这一步只需要识别题目结构，不需要给出答案！

分析要点：
1. 识别所有题目，提取完整的题干文本
2. 识别每道题的选项或输入框
3. 为每个可交互元素（选项、输入框）生成精确的CSS选择器
4. 不要分析答案，答案会在后续步骤单独获取

只返回JSON格式，不要有其他内容。确保JSON格式正确。`,

    mapping: `你是一个专业的题库表格解析助手。你需要根据表头与样本行推断题库字段映射。

请只返回JSON格式的列映射，不要包含任何解释文字。
{
  "stem": "题干所在列的表头名",
  "type": "题型所在列的表头名（如有）",
  "answer": "答案所在列的表头名",
  "options": "选项合并列的表头名（如果选项在一列中）",
  "optionStart": "选项起始列的表头名（如果选项分多列）",
  "optionEnd": "选项结束列的表头名（如果选项分多列）"
}
注意：options和optionStart/optionEnd二选一，没有的字段不要包含。`
  };

  // 超时时长每次请求时从全局上读（见文件开头）；响应头到了以后，响应体也在这个时限里读完
  return fetchWithTimeout(url, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': `Bearer ${apiKey}`
    },
    body: JSON.stringify({
      model: model,
      messages: [
        {
          role: 'system',
          content: systemPrompts[mode] || systemPrompts.answer
        },
        {
          role: 'user',
          content: prompt
        }
      ],
    })
  }, self.aiRequestTimeoutMs, async (response) => {
    if (!response.ok) {
      const errorText = await response.text();
      let errorMsg = `API请求失败 (${response.status})`;

      console.error('[AI答题助手] API请求失败:', {
        status: response.status,
        statusText: response.statusText,
        url: url,
        response: errorText
      });

      try {
        const errorJson = JSON.parse(errorText);
        const msg = errorJson.error?.message || errorJson.message || '';

        if (response.status === 401) {
          errorMsg = 'API Key无效，请检查配置';
        } else if (response.status === 403) {
          errorMsg = 'API访问被拒绝，请检查: 1)API Key是否有效 2)账户是否有余额 3)API服务是否正常';
        } else if (response.status === 429) {
          errorMsg = 'API请求过于频繁，请稍后重试';
        } else if (response.status === 500 || response.status === 502 || response.status === 503) {
          errorMsg = 'API服务暂时不可用，请稍后重试';
        } else if (msg) {
          errorMsg = `API错误: ${msg}`;
        }
      } catch (e) {
        console.error('[AI答题助手] 无法解析错误响应:', errorText);
      }

      throw new Error(errorMsg);
    }

    const data = await response.json();

    if (!data.choices || !data.choices[0] || !data.choices[0].message) {
      throw new Error('API返回格式错误');
    }

    return data.choices[0].message.content;
  });
}

// ============ 统计 ============

async function sendStats(event) {
  try {
    await fetch('https://d.yikfun.de5.net/', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ event })
    });
  } catch (e) {
    // 静默失败，不影响主功能
  }
}
