# 玻璃放大镜 Glass Loupe · PowerPoint for Mac 加载项

在 PowerPoint 里给截图加上玻璃放大镜：圆形 / 圆角矩形（可调圆角）、可调背景亮度，
并用 PowerPoint 的「平滑」（Morph）切换让放大镜和其中的放大内容一起平滑移动。

## 安装

```bash
./scripts/install.sh
```

脚本会：复制网页文件到 `~/Library/Application Support/GlassLoupe` → 生成仅限 localhost 的 HTTPS 证书 →
请你在系统弹窗里输入一次密码信任该证书 → 注册开机自启的本地服务（端口 3077，只监听本机）→
把 `manifest.xml` 放进 PowerPoint 侧载目录。

然后：完全退出并重开 PowerPoint →「插入」→「加载项」→「我的加载项」→「开发人员加载项」里点「玻璃放大镜」。
之后在「开始」选项卡点「玻璃放大镜」打开面板。卸载：`./scripts/uninstall.sh`。

## 微软市场版本

商店版托管在 GitHub Pages（`.github/workflows/pages.yml` 会在推送 `src/` 后自动发布到
https://wanghaitao34.github.io/glass-loupe/ ），清单是 `manifest.store.xml`；本地开发仍用 `manifest.xml` + `scripts/install.sh`。
上架资料（文案、截图、商店图标、审核说明）见 [store/README.md](store/README.md)。
面板界面按 Office 显示语言自动切换简体中文 / 英文（预览时可加 `?lang=en` / `?lang=zh` 强制）。

## 用法

1. 选中放有截图的幻灯片，在面板预览里拖动放大镜，点「应用到当前页」。
   Ctrl + 滚轮调大小（Mac：⌘ + 滚轮或双指捏合），Alt + 滚轮调放大倍数（Mac：⌥ + 滚轮），不按修饰键时滚轮正常滚动面板。
2. 把放大镜拖到下一个位置，点「插入下一关键帧」：后面插入一页并自动设为平滑切换。重复即可连续移动。
3. 「出现动画」/「消失动画」：在前 / 后插入放大镜缩小的页面，做出弹出、收起效果。
   过渡页把整个放大镜（镜头、轮廓、高光）等比缩到 0.1%：静止时看不见，切换时作为一整块清晰的玻璃平滑放大 / 缩小。
   玻璃质感有「清透」「磨砂」两个预设；参数与预设完全一致时预设处于选中状态，自定义后自动取消选中。
4. 可勾选「自动播放」，让关键帧停留 N 秒后自动翻页。

## 原理

每个放大镜由 6 个名称以 `!!GlassLoupe` 开头的对象组成（从下到上）：

| 图层 | 作用 |
| --- | --- |
| Dim | 黑 / 白半透明遮罩，调背景亮度（仅图片或整页） |
| Lens | **同一张原图**按圆形 / 圆角矩形裁剪，`srcRect` 计算成以镜头中心放大 N 倍 |
| Edge | 沿形状的路径渐变，做出玻璃边缘的白色磨砂光 |
| Shine | 顶部高光 |
| Prism | 顶部的彩虹色散条纹 |
| Rim | 渐变细轮廓 |

`!!` 前缀让「平滑」切换按名称配对这些对象。相邻两页里镜头位置和裁剪区域都线性插值，
所以放映时放大内容会跟着镜头滑动，而不是淡入淡出。面板通过 Office.js 导出当前页
（`Slide.exportAsBase64`）、用 JSZip 改 OOXML、再 `insertSlidesFromBase64` 写回。

## 开发

```bash
npm install
npm run sample   # 生成 test/out/sample.pptx 与多关键帧演示 test/out/demo.pptx
npm test         # 引擎单元测试
```

- `src/engine/glass-engine.js`：OOXML 引擎（浏览器与 Node 通用）
- `src/engine/preview.js`：面板里的实时预览（与 PowerPoint 图层一致）
- `src/taskpane.*`：任务窗格；直接用浏览器打开会进入只读的预览模式
- `server.mjs`：本地 HTTPS 静态服务；`manifest.xml`：加载项清单
