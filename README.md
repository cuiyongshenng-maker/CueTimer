# CueTimer

> 极简、轻量、专为演讲与 PPT 放映打造的桌面倒计时工具（支持 **macOS** 与 **Windows 免安装单文件 `.exe`**）。

![CueTimer 预览：纯黑大屏模式与透明叠放 PPT 模式](docs/hero-preview.jpg)

---

## 下载与使用（区分 macOS / Windows）

前往本仓库右侧 **[Releases](https://github.com/cuiyongshenng-maker/CueTimer/releases)** 页面，按系统直接下载使用，**无需配置任何开发环境**：

| 平台 | 下载文件 | 使用方式 |
| --- | --- | --- |
| **macOS (Apple Silicon)** | `CueTimer-macOS-AppleSilicon.zip` | 解压得到 `CueTimer.app`，直接拖进「应用程序」双击打开即可 |
| **Windows (10 / 11 免安装)** | `CueTimer-Windows-Portable.exe` | **免安装绿色单文件**，下载后直接双击打开即可使用（静态链接运行库，无需安装额外依赖） |

> **macOS 首次打开提示**：若首次双击提示「无法验证开发者」，在 `CueTimer.app` 上右键 →「打开」确认一次即可；首次使用「PPT 绑页」时，在系统弹出的自动化权限框中点「允许」即可。

---

## 核心功能亮点

### 1. 经典数码管 `00:00:00` · 自由改色 · 两种背景
- 内置离线七段数码管字体（DSEG7 Classic），默认经典 **数码绿**，支持 **纯黑底**（独立大屏舞台倒计时）与 **透明底**（直接叠放在 PPT 幻灯片上方）。
- 点击底部 **颜色圆点**，可一键切换 **数码绿 / 纯净白 / 警示红 / 琥珀黄 / 冰川蓝 / 深邃黑** 6 种预设色，或点 **`自选`** 呼出系统调色盘与吸管任意取色，自动记忆配色并自适应浅色/深色 PPT 描边对比度。

### 2. PowerPoint 绑页自动显隐 & 放映精确对齐
![CueTimer PowerPoint 绑页工作流](docs/ppt-workflow.jpg)

- 点击底部 **`绑页`**，输入目标页码或点击 **`读当前页`** 自动读取当前 PowerPoint 所在页，再点 **`启用绑定`**：
  - **编辑模式 & 放映模式双同步**：仅在 PowerPoint 停留在绑定页时自动显现；切到其他页面编辑、翻过该页或切去微信/浏览器等其他软件时，倒计时自动隐身并穿透，绝不遮挡画面。
  - **放映定位（告别肉眼对位）**：提供 **`正中`**（默认）、**`上中` / `下中` / `左上` / `右上` / `左下` / `右下`** 与 **`自由`** 8 种对齐模式。进入 PowerPoint 放映后自动读取放映窗口实际坐标（支持外接投影仪副屏）精确居中或贴角对齐；退出放映自动恢复编辑时的窗口位置。
  - **可选 `自动开始`**：翻到绑定页时自动启动倒计时，翻走自动隐藏并暂停，且不抢占 PowerPoint 方向键 / 翻页笔焦点。

### 3. 安全可控的鼠标穿透（强制透明底 + 实体解除条）
- **穿透必须透明底**：在「黑底」模式下「穿透」按键锁定不可误点；切为「透明」后才可开启穿透，确保你始终能看见鼠标在底层 PPT 上翻页和点击。
- **专属悬浮控制条**：开启穿透后，屏幕下方自动浮现一条半透明、可拖动位置的实体控制条，随时鼠标一键点击 **`解除穿透`**、**`开始 / 暂停`**、**`重置`** 或 **`退出全屏`**，完全不用死记快捷键。

### 4. 全功能实体按键 · 触碰即显、移开即隐 · 小窗自适应
- **零门槛实体按键**：除直接点击输入与鼠标滚轮外，暂停时时/分/秒上下提供 **`▲` / `▼`** 微调键（支持长按连发）及 `1/3/5/10/15分` 预设；右上角提供 **最小化（`−`）** 与 **退出（`×`）** 按键。
- **触碰显示、移开隐身**：鼠标移入/触碰窗口立刻浮现菜单，移出窗口约 0.1 秒迅速隐身，只留纯净数字。
- **小窗流体缩放**：任意拖动窗口四边/四角缩放至极小尺寸（最小 `300×96`），菜单栏保持单行自适应缩小，绝不遮挡数字。
- **悬停快捷键气泡**：鼠标停留在核心功能键上自动弹出带键帽样式的快捷键提示（Windows 下自动显示 `Ctrl` 替代 `⌘`）。

---

## 核心快捷键对照（macOS / Windows 自动适配）

| 功能 | 窗口聚焦时 | 全局快捷键（macOS） | 全局快捷键（Windows） |
| --- | --- | --- | --- |
| **开始 / 暂停** | `Space` | `⌘ + Shift + P` | `Ctrl + Shift + P` |
| **重置倒计时** | `R` | — | — |
| **切换黑底 / 透明底** | `B` | `⌘ + Shift + B` | `Ctrl + Shift + B` |
| **全屏 / 退出全屏** | `F` / `Esc` | `⌘ + Shift + F` | `Ctrl + Shift + F` |
| **开启 / 解除鼠标穿透** | — | `⌘ + Shift + L` | `Ctrl + Shift + L` |

> 所有功能均可通过屏幕实体按键与系统托盘菜单（macOS 顶部菜单栏 / Windows 右下角托盘）鼠标操作。

---

## 自行从源码编译

### macOS
```bash
npm install
npm run build:mac
```
产物位于 `src-tauri/target/release/bundle/macos/CueTimer.app`。

### Windows（免安装单文件 `.exe`）
```powershell
npm install
npm run build:win
```
产物位于 `src-tauri/target/release/CueTimer.exe`（已配置 `+crt-static` 静态链接，可直接拷贝给任意 Windows 10/11 电脑免安装双击运行）。

### GitHub Actions 云端自动编译 Windows `.exe`
仓库中已附带工作流模板 [docs/build-windows.yml](docs/build-windows.yml)，放入 `.github/workflows/build-windows.yml` 后即可在 GitHub Actions 中一键触发云端 Windows 服务器自动编译并输出 `CueTimer-Windows-Portable.exe`。

---

## 版权声明 / License

Copyright © 2026 cuiyongshenng-maker. All Rights Reserved.

- 本软件成品（macOS / Windows 版本）仅供个人免费下载使用，源码仅供学习参考。
- 未经作者书面许可，禁止对本软件或源码进行二次分发、去署名再发布或用于任何商业用途。
