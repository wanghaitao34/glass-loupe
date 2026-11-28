// Glass Loupe · UI strings (简体中文 / English). Chinese for zh-*, English for everything else.

const zh = {
  title: "玻璃放大镜",
  reload: "重新读取当前幻灯片",
  connecting: "正在连接 PowerPoint…",
  canvasLabel: "放大镜位置预览",
  hint: "拖动放置放大镜 · Ctrl / ⌘ + 滚轮调大小 · Alt / ⌥ + 滚轮调倍数 · 方向键微调",
  hintMac: "拖动放置放大镜 · ⌘ + 滚轮（或双指捏合）调大小 · ⌥ + 滚轮调倍数 · 方向键微调",
  hintWin: "拖动放置放大镜 · Ctrl + 滚轮调大小 · Alt + 滚轮调倍数 · 方向键微调",
  source: "放大对象",
  shape: "形状",
  circle: "圆形",
  roundRect: "圆角矩形",
  size: "直径",
  width: "宽度",
  height: "高度",
  radius: "圆角",
  zoom: "放大倍数",
  background: "背景",
  brightness: "亮度",
  dimScope: "作用范围",
  scopePicture: "仅图片",
  scopeSlide: "整页",
  glass: "玻璃质感",
  presetClear: "清透",
  presetFrost: "磨砂",
  edge: "边缘光",
  shine: "高光",
  prism: "色散",
  rim: "轮廓",
  shadow: "阴影",
  morph: "平滑切换",
  duration: "时长",
  morphOnApply: "「应用」时本页也设为平滑切换",
  autoAdvanceA: "自动播放：停留",
  autoAdvanceB: "秒后进入下一页",
  apply: "应用到当前页",
  keyframe: "＋ 插入下一关键帧（平滑移动）",
  intro: "出现动画",
  introTip: "在本页前插入一个放大镜缩小的页面，平滑放大出现",
  outro: "消失动画",
  outroTip: "在本页后插入一个放大镜缩小的页面，平滑缩小消失",
  remove: "移除",
  busy: "正在写入幻灯片…",
  unknownError: "未知错误",
  brightNone: "原样",
  brightDark: "暗 {n}",
  brightLight: "亮 {n}",
  seconds: "{n} 秒",
  pictureN: "图片 {n}",
  noPicture: "第 {n} 页没有图片。先插入一张截图 / 图片，再打开本面板。",
  morphOn: "平滑切换 {s}s",
  morphOff: "无平滑切换",
  stHidden: "第 {n} 页 · 出现 / 消失过渡页（放大镜在此页隐藏，虚线为完整大小）· {tr}",
  stExisting: "第 {n} 页 · 已有放大镜 {z}× · {tr}",
  stNew: "第 {n} 页 · 在预览里拖动放大镜，然后点「应用到当前页」",
  selectSlide: "请在左侧缩略图中选中一张幻灯片。",
  reading: "正在读取幻灯片…",
  readFailed: "读取幻灯片失败：",
  locateFailed: "插入幻灯片后未能定位新页面",
  opApply: "正在应用到当前页…",
  opKeyframe: "正在插入关键帧…",
  opIntro: "正在添加出现动画…",
  opOutro: "正在添加消失动画…",
  opRemove: "正在移除放大镜…",
  doneApply: "已应用到当前页。",
  doneKeyframe: "已插入下一关键帧（平滑切换）。拖动放大镜到下一个位置，继续插入。",
  doneIntro: "已添加出现动画：前一页放大镜从小到大平滑出现。",
  doneOutro: "已添加消失动画：下一页放大镜平滑缩小消失。",
  doneRemove: "已移除本页放大镜。",
  failed: "操作失败：",
  demo: "浏览器预览模式：可调参数与拖动预览；写入幻灯片需在 PowerPoint 中使用。",
  openInPpt: "请在 PowerPoint 中打开本加载项。",
  tooOld: "当前 PowerPoint 版本过旧：需要支持 PowerPointApi 1.5 以上（请更新 Office）。",
};

const en = {
  title: "Glass Loupe",
  reload: "Reload the current slide",
  connecting: "Connecting to PowerPoint…",
  canvasLabel: "Loupe position preview",
  hint: "Drag to place · Ctrl / ⌘ + wheel: size · Alt / ⌥ + wheel: zoom · Arrow keys: nudge",
  hintMac: "Drag to place · ⌘ + scroll (or pinch): size · ⌥ + scroll: zoom · Arrow keys: nudge",
  hintWin: "Drag to place · Ctrl + wheel: size · Alt + wheel: zoom · Arrow keys: nudge",
  source: "Picture",
  shape: "Shape",
  circle: "Circle",
  roundRect: "Rounded rect",
  size: "Size",
  width: "Width",
  height: "Height",
  radius: "Corners",
  zoom: "Zoom",
  background: "Background",
  brightness: "Brightness",
  dimScope: "Apply to",
  scopePicture: "Picture only",
  scopeSlide: "Whole slide",
  glass: "Glass",
  presetClear: "Clear",
  presetFrost: "Frosted",
  edge: "Edge glow",
  shine: "Highlight",
  prism: "Prism",
  rim: "Rim",
  shadow: "Shadow",
  morph: "Morph transition",
  duration: "Duration",
  morphOnApply: "Also set Morph on this slide when applying",
  autoAdvanceA: "Auto-advance after",
  autoAdvanceB: "seconds",
  apply: "Apply to slide",
  keyframe: "＋ Add next keyframe (Morph)",
  intro: "Grow in",
  introTip: "Insert a slide before this one with a tiny loupe, so the loupe grows in smoothly",
  outro: "Shrink out",
  outroTip: "Insert a slide after this one with a tiny loupe, so the loupe shrinks away smoothly",
  remove: "Remove",
  busy: "Writing to slide…",
  unknownError: "Unknown error",
  brightNone: "0",
  brightDark: "−{n}",
  brightLight: "+{n}",
  seconds: "{n} s",
  pictureN: "Picture {n}",
  noPicture: "Slide {n} has no picture. Insert a screenshot or image first, then reopen this pane.",
  morphOn: "Morph {s}s",
  morphOff: "No Morph",
  stHidden: "Slide {n} · Grow-in / shrink-out slide (loupe hidden here; dashed outline shows full size) · {tr}",
  stExisting: "Slide {n} · Loupe {z}× · {tr}",
  stNew: "Slide {n} · Drag the loupe in the preview, then click “Apply to slide”",
  selectSlide: "Select a slide in the thumbnail pane.",
  reading: "Reading slide…",
  readFailed: "Couldn’t read the slide: ",
  locateFailed: "Couldn’t find the inserted slide",
  opApply: "Applying to slide…",
  opKeyframe: "Adding keyframe…",
  opIntro: "Adding grow-in…",
  opOutro: "Adding shrink-out…",
  opRemove: "Removing loupe…",
  doneApply: "Applied to this slide.",
  doneKeyframe: "Added the next keyframe (Morph). Drag the loupe to its next position and add another.",
  doneIntro: "Added grow-in: the loupe grows in smoothly from the previous slide.",
  doneOutro: "Added shrink-out: the loupe shrinks away smoothly on the next slide.",
  doneRemove: "Removed the loupe from this slide.",
  failed: "Something went wrong: ",
  demo: "Browser preview: adjust and drag to try it out. Writing to slides works inside PowerPoint.",
  openInPpt: "Open this add-in inside PowerPoint.",
  tooOld: "This version of PowerPoint is too old: PowerPointApi 1.5 or later is required. Please update Office.",
  // engine errors (thrown in Chinese by glass-engine.js)
  engine: {
    "XML 解析失败": "Couldn’t parse the slide XML",
    "找不到幻灯片": "Slide not found",
    "幻灯片结构异常（缺少 spTree）": "Unexpected slide structure (no spTree)",
    "本页没有可放大的图片：请先插入截图或图片。": "This slide has no picture to magnify. Insert a screenshot or image first.",
  },
};

const DICTS = { zh, en };
// ?lang=en / ?lang=zh forces a language (handy for previews); else the browser's language.
const forced = typeof location !== "undefined" ? new URLSearchParams(location.search).get("lang") : null;
let lang = pick(forced || (typeof navigator !== "undefined" ? navigator.language : ""));

function pick(code) {
  return String(code || "").toLowerCase().startsWith("zh") ? "zh" : "en";
}

export function getLanguage() {
  return lang;
}

/** Switch language (e.g. from Office.context.displayLanguage) and re-translate the page. */
export function setLanguage(code) {
  if (forced) return;
  lang = pick(code);
  applyDom();
}

export function t(key, vars = {}) {
  const s = DICTS[lang][key] ?? zh[key] ?? key;
  return s.replace(/\{(\w+)\}/g, (_, k) => (k in vars ? vars[k] : `{${k}}`));
}

/** Translate an error message the engine threw (it throws in Chinese). */
export function engineMsg(msg) {
  return (lang === "en" && en.engine[msg]) || msg;
}

/** Fill [data-i18n] text, [data-i18n-title] tooltips and [data-i18n-aria] labels. */
export function applyDom(root = document) {
  if (typeof document === "undefined") return;
  document.documentElement.lang = lang === "zh" ? "zh-CN" : "en";
  document.title = t("title");
  for (const el of root.querySelectorAll("[data-i18n]")) el.textContent = t(el.dataset.i18n);
  for (const el of root.querySelectorAll("[data-i18n-title]")) el.title = t(el.dataset.i18nTitle);
  for (const el of root.querySelectorAll("[data-i18n-aria]")) el.setAttribute("aria-label", t(el.dataset.i18nAria));
}
