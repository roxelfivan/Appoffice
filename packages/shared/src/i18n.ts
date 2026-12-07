import type { Locale } from "./providers.js";

type Dict = Record<string, string>;

const en: Dict = {
  "app.brand": "Apeoffice",
  "app.subtitle": "Local PowerPoint generator",
  "nav.skipToContent": "Skip to content",
  "nav.settings": "Settings",
  "nav.generate": "Generate",
  "nav.assets": "Assets",
  "nav.pptTemplate": "PPT template",
  "pptTemplate.title": "PPT template",
  "pptTemplate.hint":
    "Browse the ppt-master gallery for inspiration. Generate picks the best shell from all downloaded templates automatically — only Brand (color) on Generate affects output.",
  "pptTemplate.search": "Search templates",
  "pptTemplate.empty": "No templates found. Run npm run sync:ppt-templates.",
  "pptTemplate.selected": "Previewing",
  "pptTemplate.clear": "Clear preview",
  "pptTemplate.preview": "Template preview",
  "pptTemplate.slides": "{count} slides",
  "pptTemplate.missing": "Template file not downloaded yet.",
  "pptTemplate.loading": "Loading template…",
  "pptTemplate.use": "Preview this template",
  "pptTemplate.none": "Browse-only — generation uses all templates + your Brand color.",

  "home.title": "Create a presentation",
  "home.hint":
    "Describe the deck you want. Files stay on this device; only your AI provider receives the prompt.",
  "home.slideCount": "Number of slides",
  "home.slideCountHint": "3–80. The planner builds exactly this many pages.",
  "home.promptLabel": "Prompt",
  "home.promptPlaceholder":
    "e.g. 8-slide investor pitch for a local-first office suite… (use 繁體中文 for Traditional Chinese decks)",
  "home.generate": "Generate deck",
  "home.needKey": "Add an API key in Settings to generate.",
  "home.openSettings": "Open Settings",
  "home.templates": "Templates",
  "home.templatesHint":
    "Color / visual presets (Brand). Slide layouts are auto-picked from the full ppt_template gallery.",
  "home.templateCategories": "Template categories",
  "home.templateFree": "Free",
  "home.progress": "Progress",
  "home.output": "Output",
  "home.idle": "No generation yet.",
  "settings.eyebrow": "Preferences",
  "settings.title": "Settings",
  "settings.close": "Close settings",
  "settings.language": "Language",
  "settings.languageHint": "Also used for AI deck language.",
  "settings.provider": "AI provider",
  "settings.providerHint":
    "Each provider keeps its own key, endpoint, and model.",
  "settings.apiKey": "{provider} API key",
  "settings.apiKeyNote":
    "Your key never leaves this device except as a credential sent to {provider} ({link}).",
  "settings.hideKey": "Hide API key",
  "settings.showKey": "Show API key",
  "settings.ephemeralKey": "Forget key when the app quits",
  "settings.ephemeralKeyHint":
    "Stores the key in session memory only for this run.",
  "settings.advanced": "Advanced API options",
  "settings.apiEndpoint": "API endpoint",
  "settings.model": "Model",
  "settings.cancel": "Cancel",
  "settings.save": "Save",
  "slides.open": "Open",
  "slides.save": "Save",
  "slides.title": "Slides",
  "slides.empty": "No deck open. Generate one or open a .pptx file.",
  "slides.stage": "Slide preview",
  "slides.filmstrip": "Slide filmstrip",
  "slides.of": "Slide {current} of {total}",
  "assets.title": "Deck assets",
  "assets.hint":
    "Upload photos or find images on Google Images. Files stay on this device and are embedded in the generated .pptx.",
  "assets.upload": "Upload photos",
  "assets.drop": "Drop images here, or choose files.",
  "assets.searchLabel": "Find on the web",
  "assets.searchPlaceholder": "e.g. solar farm aerial, city skyline at dusk",
  "assets.searchCount": "Number of images",
  "assets.search": "Find images",
  "assets.searching": "Searching…",
  "assets.empty": "No assets yet. Upload files or search Google Images.",
  "assets.remove": "Remove",
  "assets.web": "Web",
  "assets.uploadBadge": "Upload",
  "assets.privacy":
    "Find images opens Google Images in this app (same as a normal Google search), then downloads the photos locally into the deck.",
  "assets.error": "Could not add images from Google Images.",
  "assets.googleDesktop":
    "Google Images runs in the desktop app. A Google Images tab was opened — save photos there, then upload them here.",
  "assets.found": "Added {count} image(s).",
  "assets.countHint": "1–12",
};

const zhHant: Dict = {
  ...en,
  "app.brand": "Apeoffice",
  "app.subtitle": "本機 PowerPoint 產生器",
  "nav.skipToContent": "跳至內容",
  "nav.settings": "設定",
  "nav.generate": "產生",
  "nav.assets": "素材",
  "nav.pptTemplate": "PPT 範本",
  "pptTemplate.title": "PPT 範本",
  "pptTemplate.hint":
    "瀏覽 ppt-master 圖庫作靈感。產生時會從所有已下載範本自動挑選版面——只有 Generate 的 Brand（色彩）會影響輸出。",
  "pptTemplate.search": "搜尋範本",
  "pptTemplate.empty": "找不到範本。請執行 npm run sync:ppt-templates。",
  "pptTemplate.selected": "預覽中",
  "pptTemplate.clear": "清除預覽",
  "pptTemplate.preview": "範本預覽",
  "pptTemplate.slides": "{count} 頁",
  "pptTemplate.missing": "尚未下載此範本檔案。",
  "pptTemplate.loading": "載入範本中…",
  "pptTemplate.use": "預覽此範本",
  "pptTemplate.none": "僅供瀏覽——產生會使用全部範本＋你選的 Brand 色彩。",

  "home.title": "建立簡報",
  "home.hint":
    "描述你想要的簡報。檔案留在本機；只有你選擇的 AI 服務會收到提示詞。",
  "home.slideCount": "投影片頁數",
  "home.slideCountHint": "3–80 頁。規劃器會產生這個數量的投影片。",
  "home.promptLabel": "提示詞",
  "home.promptPlaceholder":
    "例如：用繁體中文做 8 頁本機優先辦公軟體投資人簡報…",
  "home.generate": "產生簡報",
  "home.needKey": "請先在設定中貼上 API 金鑰。",
  "home.openSettings": "開啟設定",
  "home.templates": "範本",
  "home.templatesHint":
    "色彩／視覺預設（Brand）。投影片版面會從整個 ppt_template 圖庫自動挑選。",
  "home.templateCategories": "範本分類",
  "home.templateFree": "免費",
  "home.progress": "進度",
  "home.output": "輸出",
  "home.idle": "尚未產生簡報。",
  "settings.eyebrow": "偏好設定",
  "settings.title": "設定",
  "settings.close": "關閉設定",
  "settings.language": "語言",
  "settings.languageHint": "也會用於 AI 簡報語言。",
  "settings.provider": "AI 服務",
  "settings.providerHint": "每個服務各自保存金鑰、端點與模型。",
  "settings.apiKey": "{provider} API 金鑰",
  "settings.apiKeyNote":
    "金鑰不會離開本機，只會作為憑證傳送到 {provider}（{link}）。",
  "settings.hideKey": "隱藏 API 金鑰",
  "settings.showKey": "顯示 API 金鑰",
  "settings.ephemeralKey": "結束應用程式後忘記金鑰",
  "settings.ephemeralKeyHint": "金鑰只保存在本次執行的工作階段。",
  "settings.advanced": "進階 API 選項",
  "settings.apiEndpoint": "API 端點",
  "settings.model": "模型",
  "settings.cancel": "取消",
  "settings.save": "儲存",
  "slides.open": "開啟",
  "slides.save": "儲存",
  "slides.title": "投影片",
  "slides.empty": "尚未開啟簡報。請產生一份，或開啟 .pptx 檔案。",
  "slides.stage": "投影片預覽",
  "slides.filmstrip": "投影片膠卷",
  "slides.of": "第 {current} / {total} 頁",
  "assets.title": "簡報素材",
  "assets.hint":
    "上傳照片，或用 Google 圖片搜尋。檔案留在本機，產生簡報時會嵌入 .pptx。",
  "assets.upload": "上傳照片",
  "assets.drop": "將圖片拖放到這裡，或選擇檔案。",
  "assets.searchLabel": "從網路上尋找",
  "assets.searchPlaceholder": "例如：太陽能電場空拍、黃昏城市天際線",
  "assets.searchCount": "圖片數量",
  "assets.search": "尋找圖片",
  "assets.searching": "搜尋中…",
  "assets.empty": "尚無素材。請上傳檔案或搜尋 Google 圖片。",
  "assets.remove": "移除",
  "assets.web": "網路",
  "assets.uploadBadge": "上傳",
  "assets.privacy":
    "「尋找圖片」會在本應用程式中開啟 Google 圖片（與一般 Google 搜尋相同），再把照片下載到本機並嵌入簡報。",
  "assets.error": "無法從 Google 圖片加入圖片。",
  "assets.googleDesktop":
    "Google 圖片搜尋需在桌面版應用程式中執行。已開啟 Google 圖片分頁，請在該處儲存照片後再上傳到這裡。",
  "assets.found": "已加入 {count} 張圖片。",
  "assets.countHint": "1–12",
};

const dictionaries: Record<Locale, Dict> = {
  en,
  "zh-Hant": zhHant,
};

export function t(
  locale: Locale,
  key: string,
  vars?: Record<string, string>,
): string {
  const table = dictionaries[locale] ?? dictionaries.en;
  let value = table[key] ?? dictionaries.en[key] ?? key;
  if (vars) {
    for (const [name, replacement] of Object.entries(vars)) {
      value = value.replaceAll(`{${name}}`, replacement);
    }
  }
  return value;
}
