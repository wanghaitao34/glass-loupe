# 上架微软市场（Microsoft Marketplace / AppSource）资料包

这里是向 Partner Center 提交「玻璃放大镜 Glass Loupe」时要填 / 要传的全部内容。

## 网址（GitHub Pages）

| 用途 | 网址 |
| --- | --- |
| 加载项面板 | https://wanghaitao34.github.io/glass-loupe/taskpane.html |
| 帮助 / 支持（Support URL、Help link） | https://wanghaitao34.github.io/glass-loupe/help.html |
| 隐私政策（Privacy policy URL） | https://wanghaitao34.github.io/glass-loupe/privacy.html |
| 问题反馈 | https://github.com/wanghaitao34/glass-loupe/issues |

## 要上传的文件

| 文件 | 用途 |
| --- | --- |
| `../manifest.store.xml` | 加载项清单（Packages 页上传） |
| `logo-300.png` | 商店图标，300 × 300 PNG |
| `en-1-overview.png` | 英文商店截图，1366 × 768 |
| `zh-1-overview.png` | 中文商店截图，1366 × 768 |
| `zh-2-powerpoint.png` | 中文商店截图（PowerPoint for Windows 实拍），1366 × 768 |

截图由 `shots/compose.html` + `shots/capture.mjs` 生成（先用 http.server 在 3079 端口服务仓库根目录，再 `node store/shots/capture.mjs`）。

## 商店文案

### English (en-US)

**Name:** Glass Loupe

**Summary (≤100 characters):**
Add a glass magnifier to screenshots and glide it across slides with Morph.

**Description:**

Glass Loupe adds a polished glass magnifier to any screenshot or picture on your PowerPoint slides — perfect for product demos, tutorials and walkthroughs.

- Circle or rounded-rectangle loupe with adjustable size, corner radius and zoom (1.1× – 4×)
- Dim or brighten the rest of the picture (or the whole slide) to draw attention to the loupe
- Clear and Frosted glass styles, with fine control over edge glow, highlight, prism, rim and shadow
- One click adds the next keyframe: a new slide with the loupe in its new position and the Morph transition set, so the loupe and its magnified content glide smoothly in Slide Show
- Grow-in and shrink-out animations, optional auto-advance
- Everything is regular PowerPoint pictures and shapes — no add-in needed to present or share the deck

How to use: put a screenshot on a slide, click Home → Glass Loupe, drag the loupe in the pane's preview, then click "Apply to slide". Drag it to the next spot and click "Add next keyframe".

Your slides never leave your computer: the add-in collects no personal data and uploads nothing.

Requires PowerPoint with PowerPointApi 1.5 or later (Microsoft 365 on Windows, Mac or the web).

**Search keywords:** magnifier, zoom, screenshot, morph, loupe

### 简体中文 (zh-CN)

**名称：** 玻璃放大镜

**摘要（≤100 字符）：**
给幻灯片里的截图加上玻璃放大镜，并用平滑切换让它在页面之间顺滑移动。

**说明：**

玻璃放大镜为 PowerPoint 幻灯片里的截图或图片加上精致的玻璃放大镜，适合产品演示、教程和操作讲解。

- 圆形或圆角矩形放大镜，可调大小、圆角和放大倍数（1.1× – 4×）
- 压暗或提亮图片其余部分（或整页），把视线引到放大镜上
- 「清透」「磨砂」两种玻璃质感，边缘光、高光、色散、轮廓、阴影均可细调
- 一键插入下一关键帧：自动在后面新建一页、放大镜放到新位置并设好「平滑」切换，放映时放大镜与其中的放大内容一起平滑滑动
- 出现 / 消失动画，可选自动播放
- 生成的都是普通 PowerPoint 图片和形状，放映、分享演示文稿都不需要安装本加载项

使用方法：在幻灯片里放一张截图，点「开始」→「玻璃放大镜」，在面板预览里拖动放大镜，点「应用到当前页」；再拖到下一个位置，点「插入下一关键帧」。

你的幻灯片不会离开你的电脑：本加载项不收集任何个人信息，也不上传任何内容。

需要支持 PowerPointApi 1.5 以上的 PowerPoint（Windows、Mac 或网页版 Microsoft 365）。

**搜索关键词：** 放大镜, 截图, 平滑切换, 动画, 演示

## 给微软审核员的测试说明（Notes for certification，粘贴到提交页）

```
Glass Loupe is free and needs no account or sign-in.

How to test:
1. Open PowerPoint (Windows, Mac or the web) and insert any picture/screenshot on a slide.
2. Select that slide and click Home > Glass Loupe to open the task pane.
3. Drag the loupe in the pane's preview onto part of the picture, then click "Apply to slide".
   The loupe (pictures and shapes named "!!GlassLoupe …") is added to the slide.
4. Drag the loupe to another position in the preview and click "Add next keyframe (Morph)".
   A new slide is inserted after the current one with the Morph transition. Start Slide Show
   and advance: the loupe glides smoothly to the new position.
5. "Grow in" / "Shrink out" insert slides before / after with a collapsed loupe; "Remove"
   deletes the loupe from the current slide.

If the selected slide has no picture, the pane shows a message asking you to insert one.
The UI follows the Office display language (English or Simplified Chinese).
Requires PowerPointApi 1.5 (declared in the manifest); PowerPointApi 1.8 is used when available.
```

## Partner Center 填写要点

- Offer type：**Office add-in**
- Pricing / Licensing：**Free**
- Category：Productivity（可加 Design / Content management 之类次类别）
- Products supported：PowerPoint
- Privacy policy URL / Support URL：见上表
- End user license agreement：可选 **Use the Standard Contract**，不必自己写 EULA
- 语言：先在 Listings 里加 **English (United States)** 和 **Chinese (Simplified)** 两份，分别贴上文案和截图
