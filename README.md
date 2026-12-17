# 步骤记录器 · Windows 自动截图 / 录屏 + 一键导出 Word 图文教程

> 替代 Win11 自带的「步骤记录器」：你正常操作软件，它自动截下每一步、把**点击位置圈出来**，停下来就得到一份可以直接发的 Word 图文教程。

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Python 3.12](https://img.shields.io/badge/python-3.12-blue.svg)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/platform-Windows%2010%20%2F%2011-0078D6.svg)](#环境要求)
[![Dependencies](https://img.shields.io/badge/deps-python--docx%20%7C%20opencv%20%7C%20PyAudioWPatch-informational.svg)](requirements.txt)
[![Release](https://img.shields.io/github/v/release/okfacai520/windows-step-recorder?label=release)](https://github.com/okfacai520/windows-step-recorder/releases/latest)
[![Downloads](https://img.shields.io/github/downloads/okfacai520/windows-step-recorder/total.svg)](https://github.com/okfacai520/windows-step-recorder/releases)

**关键词**：步骤记录器 · Windows 步骤记录器替代 · 自动截图 · 录屏 · 操作教程生成 · Word 图文教程 · 点击位置标注 · 截图配文字说明 · 步骤备注 · 区域录屏 · 系统声音录制 · 屏幕录制 · 软件教程制作 · Steps Recorder · psr.exe alternative · screenshot with notes · screen recorder · tutorial generator

---

## 目录

- [这个工具解决什么问题](#这个工具解决什么问题)
- [界面](#界面)
- [和 Win11 自带步骤记录器的区别](#和-win11-自带步骤记录器的区别)
- [功能](#功能)
- [点击位置标注](#点击位置标注)
- [截图后写说明（可写可不写）](#截图后写说明可写可不写)
- [快速开始](#快速开始)
- [四种录制模式](#四种录制模式)
- [框选遮罩：固定尺寸、比例、拖动](#框选遮罩固定尺寸比例拖动)
- [录音来源](#录音来源)
- [快捷键](#快捷键)
- [输出结构](#输出结构)
- [技术实现](#技术实现)
- [常见问题 FAQ](#常见问题-faq)
- [测试](#测试)
- [更新日志](#更新日志)
- [相关项目](#相关项目)
- [License](#license)

---

## 这个工具解决什么问题

写软件教程、写操作说明、给客户发「怎么设置」的步骤，最费时间的不是写字，是**一张一张截图**：截一张、粘进文档、画个圈说明点这里、再截下一张。二十步的操作，截图能截掉一个小时。

Windows 自带的「步骤记录器」（`psr.exe`）能自动记录，但它有几个硬伤：导出的是 `.mht` 单文件、图片是压缩过的、没有点击位置标记、不能录屏、不能选区域、导出的文档还得再排版一遍。

这个工具重做了这件事：

1. **你只管正常操作**，每次左键点击自动抓一张图（活动窗口 / 全屏 / 你框的区域）。
2. **点击位置自动圈出来**，琥珀色圆环落在你点的那个像素上，深浅背景都看得清。
3. **自动写解说**，读控件名（UI Automation）识别不到就用本地 OCR 认按钮上的字，比如「识别到：新建任务」。
4. **停下来一键导出 Word**，图片按宽度自适应排版，一步一图，直接能发。
5. 需要演示动画的步骤可以**录一段区域视频**，连**麦克风讲解**或**电脑里正在播放的声音**一起录。

## 界面

![主界面](assets/界面实拍.png)

四种模式、四种录音来源、一个大按钮，没有第二层菜单。

## 和 Win11 自带步骤记录器的区别

| | Win11 自带步骤记录器 | 本项目 |
|---|---|---|
| 导出格式 | `.mht` 单文件，Word 打开会乱 | 原生 `.docx`，直接发 |
| 点击位置标记 | 无 | 自动圈出，像素级对齐 |
| 截图清晰度 | 压缩，放大就糊 | 原分辨率 PNG |
| 录屏 | 不支持 | 支持，可选录系统声音 / 麦克风 |
| 只录某一块区域 | 不支持 | 支持，可固定尺寸 |
| 自动文字说明 | 只有「用户单击了…」 | 控件名 + OCR 识别按钮文字 |
| 输出管理 | 全部堆在桌面 | 每场录制一个独立文件夹 |
| 快捷键停止 | 无 | F9 停录像、F10 结束并导出 |
| 是否开源 | 否 | MIT，随便改 |

## 功能

- **四种模式**：全自动抓活动窗口、全自动全屏、区域截图、区域截图或录屏
- **点击标注**：琥珀色圆环 + 白边 + 四向短线，白底、深色底、红色按钮上都看得见
- **智能识别点击对象**：UI Automation 读控件名，失败回落本地 OCR（Windows 自带识别引擎，不联网）
- **区域录屏**：指定区域录制 mp4，H.264 + AAC，可同时录麦克风和电脑声音
- **录音四选一**：不录音 / 仅麦克风 / 仅电脑声音（WASAPI 环回）/ 两者混音
- **固定选区尺寸**：记住上次的框大小，下次直接摆出来，保证一套教程的图**像素尺寸完全一致**
- **常用比例**：16:9、4:3、1:1、9:16、3:4、21:9，也可填精确宽高
- **每场独立目录**：`输出\录制_20261206_213000\`，图、视频、Word 都在里面，不会混
- **不污染文档**：正文只写步骤号、点击对象、所在窗口、解说、图片，**不写时间戳和鼠标坐标**
- **常驻控制条**：整场录制时右下角有个置顶小条，显示步数，点它也能停
- **开始即最小化**：点开始后主窗口自动收起，不挡操作

## 点击位置标注

![点击标注](assets/标注_窗口截图.png)

圈就是点击点，不是「大概在哪」：

- 抓窗口模式按**客户区**坐标换算（不含标题栏和边框），实测偏差 0 像素
- 区域截图按选区左上角换算
- 全屏模式直接用屏幕坐标

用琥珀色而不是红色，是因为红色按钮上红圈会糊掉、完全看不见：

![浅色背景上的标注](assets/标注_区域截图.png)

## 截图后写说明（可写可不写）

自动解说够用的时候，一句话都不用写；要写的时候，也别让它打断你手上的操作。所以说明做成了三层，随时补、不写也行：

**① 录制中按 F8**（或点右下角控制条上的「写说明 F8」）：鼠标旁边弹出一张便利贴，写完回车保存，按 Esc 或点别处等于跳过。

![说明小窗](assets/说明小窗.png)

小窗是非模态的，弹着也能继续点界面；它自己不会被截进下一张图里。还没截到第一步就先按 F8 也认，这句话会贴到接下来的第一步。

**② 区域模式截完自动递到鼠标旁**（模式 2 / 模式 3）。不想每次都被问，就在主界面取消勾选「区域模式截完自动弹说明框」，之后只在按 F8 时才弹。

**③ 停止后在「导出前清单」里逐条补**：左边点一步、右边写说明，还能 ▲▼ 调顺序、删掉误触的废步骤、看大图核对。

![导出前清单](assets/导出前清单.png)

- 有自定义说明就用你的话，没有就用自动解说，Word 里统一写成一行「操作解说：」
- 想撤掉自己写的，点「恢复自动解说」
- 导出后还能点主界面的「编辑说明并重新导出」再改再导，**不用重录**
- 每场录制目录里另存一份 `steps.json`（步骤清单 + 说明），以后换措辞也能照着重出

![主界面新增开关](assets/主界面_说明开关.png)

## 快速开始

### 方式一：直接下载（不用装 Python）

打开 [Releases](https://github.com/okfacai520/windows-step-recorder/releases/latest)，下载 `windows-step-recorder-v1.1.0.zip`，解压后双击 `启动.bat` 即可。绿色免安装，不写注册表。

### 方式二：从源码运行

#### 环境要求

- Windows 10 / 11
- Python 3.12（安装时务必勾选 **tcl/tk**，否则界面起不来）
- 依赖见 `requirements.txt`

#### 三步启动

```bash
git clone https://github.com/okfacai520/windows-step-recorder.git
cd windows-step-recorder
pip install -r requirements.txt
```

然后双击 `启动.bat`。它会自己找 Python、检查依赖，缺什么装什么，用 `pythonw` 无黑框启动。

打不开就双击 `调试启动.bat`，报错会留在窗口里。

命令行启动：

```bash
python 步骤记录器.py
```

## 四种录制模式

**模式1 全自动 · 活动窗口**（做软件教程推荐）
正常操作就行，每次左键点击自动抓当前窗口 + 自动配解说，全程无弹窗。点任务栏、点本程序自己的按钮不会被记成步骤。不想记录的点击：按住 `Ctrl` 再点。

**模式1 全自动 · 全屏**
同上，截整个屏幕。

**模式2 区域截图 + 自定义解说**
点击先生效，再弹半透明遮罩让你框选，松开后可以改解说文案。

**模式3 区域截图 / 可选录像**
框选后三选一：截一张图、录一段视频、取消。

## 框选遮罩：固定尺寸、比例、拖动

![框选工具条](assets/框选工具条.png)

工具条从左到右：比例按钮 → 固定尺寸 → 宽 / 高 → 应用 → 确定 / 取消。

- **拖空白处** = 框一个新选区
- **框内按住拖动** = 整体移动位置，大小不变
- **拖边或角**（8 个白色小方块）= 自由改大小，拖动时按住比例约束
- **点比例按钮** = 按当前宽度换算高度并锁定
- **勾「固定尺寸」** = 记住这个尺寸（存 `选区尺寸.json`），下次直接摆出来，只拖位置

![选框](assets/选框实红边框.png)

想要「一套教程里所有图都是 800×450」：填宽 800、高 450，点应用，之后每次框选都是这个尺寸，截出来的图**一个像素都不差**。

## 录音来源

主界面「录音来源」四选一：

- **不录音**
- **仅麦克风**：录讲解声
- **仅电脑声音**：WASAPI 环回，录默认扬声器的输出（录的是「正在播放的声音」，整段都没声音播放就没有音轨，收尾会提示）
- **麦克风 + 电脑声音**：两路独立线程采集，再混成一条音轨

想换「电脑声音」实际录哪个设备，先在系统「声音设置」里把默认播放设备切成它。

## 快捷键

| 键 | 作用 |
|---|---|
| `F8` | 给当前这一步写说明（还没截到第一步就先写，会贴到下一步） |
| `F9` | 结束当前正在录的视频片段（没在录时 = 取消卡住的框选） |
| `F10` | 结束整场录制并导出 Word |
| `Esc` | 取消当前弹出的框选遮罩 / 截图或录像选择框 |
| `Ctrl` + 左键 | 这一次点击不记录 |

## 输出结构

```
输出\
└── 录制_20261206_213000\
    ├── step_1_2026-12-06 21-30-05.png
    ├── step_2_2026-12-06 21-30-12.png
    ├── clip_20261206_213020_481203.mp4
    ├── clip_20261206_213020_key.png
    ├── steps.json            步骤清单 + 你写的说明（留档用）
    └── 操作步骤教程_20261206_213045.docx
```

Word 里一步一个小标题、一张图、一段解说，图片按页面宽度自适应。

## 技术实现

单文件 Python，约 2200 行，没有自建包：

| 模块 | 干什么 |
|---|---|
| `ShortcutWatcher` | 全局键鼠监听（pynput），只往队列投事件 |
| `RegionSelector` | 全屏框选遮罩：比例约束、拖动、8 手柄缩放、固定尺寸 |
| `ClipRecorder` | 区域录屏 + 录音（OpenCV + PyAudioWPatch 环回） |
| `DualModeRecorder` | 状态机、事件泵、抓图、导出 Word |
| `describe_click()` | UI Automation 读控件名 → OCR 兜底 |
| `mark_click()` | 在截图里画点击圈 |

几个关键点，改代码前值得知道：

- **线程模型**：pynput 回调在监听线程，那里绝对不能碰 tkinter（连 `root.after` 都抛 `RuntimeError`）。所有回调只 `put` 到队列，主线程每 60ms 取出来执行。
- **触发时机**：鼠标**松开**才截图。按下就弹遮罩会抢走松开事件，目标软件的按钮就不生效了。
- **录音坑**：停止时要先 `stop_stream()` 解阻塞、再 `join` 线程、最后 `close()`。顺序反了，录音线程卡在 `read()` 里被关流，整个进程会 access violation 崩掉。
- **WASAPI 静音**：电脑完全静音时环回 `read()` 会永久阻塞，所以每路设备要独立线程，不能共用一个。
- **Word 报错**：OCR 和窗口标题里可能混进 `\x00` 等控制符，`python-docx` 会直接拒写，所以要 `xml_safe()` 洗一遍。
- **抓窗口**：优先直接抓客户区（像素和屏幕严格对齐），窗口被挡住才退回 `PrintWindow`（它是把客户区贴在位图左上角、四周留黑边，必须裁剪）。

更细的在 [`docs/源码说明.txt`](docs/源码说明.txt)。

## 常见问题 FAQ

**Q：按 F9 没反应，录屏停不下来？**
先确认程序窗口没被关掉。F9 是全局热键，不需要切回程序。如果连点都没反应，看 `recorder_error.log` 有没有报错，多半是录屏线程已经异常退出。

**Q：录的视频没有声音？**
「仅电脑声音」录的是**正在播放**的声音。录的时候没放任何声音，就没有音轨，收尾时会弹提示。想验证：随便放首歌再录。

**Q：导出的 Word 报「All strings must be XML compatible」？**
旧版本的问题（OCR 文字里混进控制符），最新版已修，用 `xml_safe()` 清洗所有写进文档的字符串。

**Q：截图里点击圈的位置偏了？**
抓窗口模式已改为按客户区坐标换算，偏差 0 像素。如果你改了 `capture_active_window()`，记得 `last_rect` 存的是**客户区左上角**，不是窗口矩形。

**Q：为什么截图不带标题栏？**
默认只截客户区，画面更干净、坐标也能和点击点一一对上。

**Q：支持多显示器吗？**
单显示器完全没问题。多显示器且**缩放比例不同**时，框选坐标可能有轻微偏移，属于已知限制。

**Q：能录多长时间？**
单段视频默认 180 秒上限，可以在 `ClipControl` 的 `max_seconds` 改。

**Q：杀毒软件报毒？**
程序会全局监听鼠标键盘（做点击记录必需），打包成 exe 后容易被启发式误判。直接用 Python 跑源码不会有这个问题。

## 测试

仓库带了完整的自动化测试，都是真窗口、真鼠标、真按键，不是 mock：

```bash
python tests\_notetest.py     # 说明功能 64 项（F8 小窗 / 清单窗 / Word 备注优先 / 跳过语义）
python tests\_seltest.py      # 选区逻辑 32 项
python tests\_dragtest.py     # 真鼠标框选 / 移动 8 项
python tests\_edgetest.py     # 真鼠标拖角拖边 5 项
python tests\_marktest.py     # 点击标注 20 项（单元 + 三种模式坐标对齐）
python tests\_e2etest.py      # 端到端全流程 33 项
python tests\_hotkeytest.py   # 录音四选一 + 真实 F10 + F8/F9 链路 37 项
```

合计 199 项，全绿才发版。

跑之前建议清空 `输出\` 和 `选区尺寸.json`，避免上次的预设框干扰。

## 更新日志

**v1.1.0（2026-12-17）**

- 新增：截图后可以写文字说明，和图片一起进 Word；**说明可写可不写，跳过不影响导出**
- 新增：录制中 F8 / 控制条「写说明 F8」随处可写的非模态小窗（Enter 保存、Shift+Enter 换行、Esc 跳过，点别处自动存）
- 新增：停止后的「导出前清单」——逐条补说明、▲▼ 调顺序、删误触废步骤、看大图核对，确认完再出 Word
- 新增：主界面「编辑说明并重新导出」，不重录就能改措辞重出文档
- 新增：`steps.json` 步骤清单留档
- 修复：清单窗底栏（导出按钮）被内容挤出可视区
- 修复：清单列表选中行与右侧正文错位
- 修复：多一行开关后主界面底部按钮被切掉

**v1.0.0（2026-12-06）**：首个开源版本，点击标注、四种录制模式、区域录屏与录音来源。
## 目录结构

```
windows-step-recorder/
├── 步骤记录器.py        主程序
├── 启动.bat             日常启动
├── 调试启动.bat         带控制台启动，看报错
├── 一键菜单.bat         装依赖 / 运行 / 打包 / 打开输出目录
├── requirements.txt
├── assets/              截图素材
├── docs/                使用说明、源码说明
└── tests/               自动化测试
```

## 相关项目

- [zhique-humanize](https://github.com/okfacai520/zhique-humanize) — 公众号稿过腾讯朱雀 AI 检测的开源改稿 Skill

---

## English

**Windows Steps Recorder alternative** — an open-source screen capture + tutorial generator for Windows. It records each click automatically, draws an amber ring on the exact click position, and exports a ready-to-send Word document with screenshots and auto-generated descriptions. Supports optional per-step notes typed while recording (F8 sticky-note popup) or later in a pre-export checklist, region recording with microphone or system audio (WASAPI loopback), fixed-size capture regions for consistent screenshots, and UIA + OCR based click target recognition.

Keywords: windows steps recorder alternative, psr.exe replacement, automatic screenshot tool, screen recorder, tutorial generator, word docx export, per-step notes, click highlight, ui automation, ocr, tkinter, python.

## License

[MIT](LICENSE) © okfacai520




