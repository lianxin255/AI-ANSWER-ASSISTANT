// A2 模型配置；A3 配置导入导出。
import { readFile } from "node:fs/promises";
import { note, test } from "../lib/harness.mjs";
import { equal, ok } from "../lib/assert.mjs";
import { addCustomModel, launchExtension, openPanel } from "../lib/browser.mjs";

// 内置的默认模型（手工抄下来的期望；名称和「内置」徽章之间有空白，读的时候折叠成一个空格）
const BUILTIN_LIST_ITEM = { name: "默认 内置", meta: "Doubao-1.5-pro", active: false };

const CUSTOM = {
  name: "测试模型",
  baseUrl: "http://127.0.0.1:1/v1",
  apiKey: "test-lgh-yqwk",
  model: "test-model-7",
};

// 导入用的配置：写死的两个字面量
const IMPORTED_CONFIG = {
  version: 1,
  exportedAt: "2026-01-02T03:04:05.000Z",
  aiModels: [
    {
      id: "imported-a",
      name: "导入的模型甲",
      baseUrl: "http://127.0.0.1:2/v1",
      apiKey: "imported-key-a",
      model: "imported-a",
      builtin: false,
    },
    {
      id: "imported-b",
      name: "导入的模型乙",
      baseUrl: "http://127.0.0.1:3/v1",
      apiKey: "imported-key-b",
      model: "imported-b",
      builtin: false,
    },
  ],
  activeModelId: "imported-b",
  answerStrategy: "ai_only",
};

/** 面板「API 设置」里的模型列表 */
async function readModelList(panel) {
  return panel.evaluate(() =>
    Array.from(document.querySelectorAll("#modelList .model-item")).map((item) => ({
      name: item.querySelector(".model-name").textContent.replace(/\s+/g, " ").trim(),
      meta: item.querySelector(".model-meta").textContent.trim(),
      active: item.classList.contains("active"),
    })),
  );
}

async function readSyncStorage(panel, keys) {
  return panel.evaluate((query) => chrome.storage.sync.get(query), keys);
}

test("A2 模型配置：添加自定义模型并保存后，列表里出现它并且它是当前模型", async () => {
  const ext = await launchExtension();
  try {
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, CUSTOM);

    // 保存后重新打开设置界面，看列表
    await panel.click("#openSettingsBtn");
    equal(
      await readModelList(panel),
      [BUILTIN_LIST_ITEM, { name: "测试模型", meta: "test-model-7", active: true }],
      "设置界面里的模型列表（第二项应该是刚加的，并且是当前模型）",
    );

    const stored = await readSyncStorage(panel, ["aiModels", "activeModelId"]);
    ok(
      typeof stored.activeModelId === "string" && stored.activeModelId.startsWith("custom-"),
      `当前模型 id 应该是保存时生成的 custom- 开头的 id（实际：${JSON.stringify(stored.activeModelId)}）`,
    );
    equal(
      stored.aiModels,
      [{ id: stored.activeModelId, ...CUSTOM, builtin: false }],
      "存下来的自定义模型（字段应该和填进去的一致，外加 id 和 builtin）",
    );
  } finally {
    await ext.close();
  }
});

test("A3 配置导入导出：导出的 JSON 字段不变，导入一份写死的配置后模型、当前模型、答题策略都生效", async () => {
  const ext = await launchExtension();
  try {
    const panel = await openPanel(ext.context, ext.extensionId);
    await addCustomModel(panel, { name: "导出前的模型", baseUrl: CUSTOM.baseUrl, apiKey: "export-key-5", model: "export-model" });
    const savedId = (await readSyncStorage(panel, ["activeModelId"])).activeModelId;

    // 导出
    await panel.click("#openSettingsBtn");
    const downloading = panel.waitForEvent("download");
    await panel.click("#exportModelBtn");
    const download = await downloading;
    equal(download.suggestedFilename(), "ai-answer-bot-config.json", "导出文件的文件名");

    const exported = JSON.parse(await readFile(await download.path(), "utf8"));
    equal(
      Object.keys(exported).sort(),
      ["activeModelId", "aiModels", "answerStrategy", "exportedAt", "version"],
      "导出 JSON 的字段（应该恰好是这五个）",
    );
    equal(exported.version, 1, "导出 JSON 的 version");
    ok(typeof exported.exportedAt === "string" && !Number.isNaN(Date.parse(exported.exportedAt)), `exportedAt 应该是能解析的时间（实际：${exported.exportedAt}）`);
    equal(
      exported.aiModels,
      [{ id: savedId, name: "导出前的模型", baseUrl: CUSTOM.baseUrl, apiKey: "export-key-5", model: "export-model", builtin: false }],
      "导出的模型列表",
    );
    equal(exported.activeModelId, savedId, "导出的当前模型应该是刚保存的那个");
    equal(exported.answerStrategy, "local_first", "没改过策略时导出的 answerStrategy");

    // 导入：走面板的「导入配置」按钮弹出的文件选择框
    const choosing = panel.waitForEvent("filechooser");
    await panel.click("#importModelBtn");
    const chooser = await choosing;
    await chooser.setFiles({
      name: "config.json",
      mimeType: "application/json",
      buffer: Buffer.from(JSON.stringify(IMPORTED_CONFIG)),
    });
    await panel.waitForFunction(
      () => document.querySelectorAll("#modelList .model-item").length === 3,
      null,
      { timeout: 30000 },
    );

    equal(
      await readModelList(panel),
      [
        BUILTIN_LIST_ITEM,
        { name: "导入的模型甲", meta: "imported-a", active: false },
        { name: "导入的模型乙", meta: "imported-b", active: true },
      ],
      "导入后的模型列表和当前模型",
    );
    const stored = await readSyncStorage(panel, ["aiModels", "activeModelId", "answerStrategy"]);
    equal(stored, { aiModels: IMPORTED_CONFIG.aiModels, activeModelId: "imported-b", answerStrategy: "ai_only" }, "导入后存下来的配置");
    // 只观察不断言：导入之后，已经打开着的面板上策略下拉自己变了没有
    note(
      `导入后（没重开面板）策略下拉显示的是 | ${await panel.evaluate(() => document.getElementById("answerStrategy").value)}`,
    );

    // 策略下拉：面板下次打开时从存储里读
    await panel.close();
    const reopened = await openPanel(ext.context, ext.extensionId);
    equal(await reopened.evaluate(() => document.getElementById("answerStrategy").value), "ai_only", "重新打开面板后答题策略下拉的值");
  } finally {
    await ext.close();
  }
});
