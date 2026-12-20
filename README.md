# playback —— PowerPoint 放映批注 + 课后回放（C++20 / Direct2D，非插件）

> [!IMPORTANT]
> 本项目部分代码使用了 AI 工具进行编写

一个独立进程的透明置顶浮层：PowerPoint 进入放映时自动出现，可多指书写、撤销重做；下课后从**系统托盘**打开**独立回放窗口**，还原“PPT 当时讲到哪一页、动画放到第几步”，并叠加按时间生长的矢量笔迹。不录音、不注册 COM 加载项、不碰 PPT 文件、不依赖 VSTO / Qt / Python，因此不会被 PowerPoint 判定为插件。

## 一、运行、数据目录与命令行

```
build.bat                       # 调 MSVC 直接编译 -> build\playback.exe
build\playback.exe              # 常驻后台（只有托盘图标），进放映自动接管
```

日常使用时，把 `playback.exe` 复制到一个**固定的安装文件夹**里运行即可：所有笔记与会话数据都写在 **exe 所在目录的 `notes\` 子目录**，拷贝整个文件夹（`playback.exe`、`icons\`、`notes\`）就能带走（便携）。`icons\` 是控制条 PNG 图标，需要和 exe 放在一起；开发布局下 `build.bat` 会自动把 `icons\` 复制到 `build\icons\`，exe 找不到自身旁的图标时还会回退到上级项目根的 `icons\`。仓库根目录的 `playback.exe` + `icons\` + `notes\` 就是这种布局；开发时若直接运行 `build\playback.exe`，数据会对应写到 `build\notes\`（数据目录永远跟随“正在运行的那个 exe”）。

程序启动后没有主窗口，只在任务栏通知区域放一个托盘图标；开 PowerPoint → F5 放映 → 屏幕底部居中出现图标控制条（左下角、右下角**各有一组** `‹ ›` 翻页箭头，页码收在控制条上，点页码可打开每一页的缩略图预览）→ 直接写，按 Esc 或点控制条「退出」结束放映后笔迹按页存盘（「退出」只退出 PPT 放映，playback 仍常驻托盘）。

exe 清单（`src/app.manifest`）要求管理员权限，所以**每次启动都会弹 UAC**。这是刻意的：浮层与以管理员运行的 PowerPoint 处在同一完整性级别，`GetActiveObject` 才挂得上 ROT，否则表现就是“页码不跟着翻”。想开机自启又不想每次点确认，用「任务计划程序」勾选“以最高权限运行”，别放启动项。

命令行参数（一般用不到，主要用于直达回放/调试）：

| 参数 | 作用 |
|---|---|
| 无 | 常驻后台 + 托盘，进放映自动出浮层 |
| `--picker` | 启动后直接打开“回放笔记”会话选择器 |
| `--play <会话目录>` | 直接打开某个会话目录（内含 `session.pb` 与 `frames\`）的回放窗 |

## 二、功能总览

| 功能 | 说明 |
|---|---|
| 多指/多笔书写 | 每个 `WM_POINTER` 指针独立一条笔迹，互不干扰；触摸、笔、鼠标统一管线 |
| 自动跟随放映 | 探测 `screenClass` 窗口判定进出放映；浮层对齐放映窗口矩形，约 250ms 轮询一次 |
| 自动翻页 | 以 `Slide.SlideIndex` 归一化真实页码（结束黑屏的 `CurrentShowPosition=总页数+1` 会被夹回末页），按稳定的 `Slide.SlideID` 分页存墨，来回翻页笔迹跟着走；探测到页码/SlideID 变化会立即置脏并重绘，键盘方向键或翻页笔翻页后无需再点一下屏幕 |
| PPT 动画步骤探测 | 后期绑定读 `SlideShowView.GetClickIndex()/GetClickCount()`，记录“这一页动画放到第几步”，供课后回放还原讲解进度 |
| 软笔（默认）/ 硬笔 | 粗细算法同鸿合白板：软笔 = 扁头笔尖（竖画 = 滑块值，横画约为竖画的 0.7，斜画介于两者之间）+ 快速挑笔收锋；硬笔 = 圆头严格等宽。与书写速度（宽度）、硬件压力都无关 |
| 图标控制条 + 弹出面板 | 屏幕底部居中的深色图标栏，共 8 项：菜单 / 选择 / 软笔 / 橡皮 / 撤销 / 恢复 / 页码（`当前/总数`）/ 退出（按需求**不做“漫游 / 手掌”**，原“更多”改为一键退出放映）。点「软笔」弹出软笔面板（软笔 / 硬笔卡片、六色、粗细滑杆），点「橡皮」弹出橡皮面板，点「页码」打开幻灯片缩略图预览；图标优先用 `icons\` 里的 PNG（普通灰态 + `_DOWN` 绿色选中态），资源包缺失的菜单 / 橡皮 / 退出 / 箭头 / 网格等用 Direct2D 矢量绘制 |
| 粗细可调 | 软笔面板里的滑杆连续调节 4–56 px（笔画主体宽度，白色圆拇指内显示当前数值），F10 在 10/14/20/28/40 间循环 |
| 换颜色 | 软笔面板内红 / 蓝 / 绿 / 黄 / 黑 / 白 六色 |
| 橡皮擦（局部擦除） | 橡皮面板提供**细 / 中 / 粗**三档（默认中档，直径约 14 / 30 / 52 px）；沿轨迹做**局部墨迹擦除**（圆头宽走廊几何对笔迹轮廓做布尔差 EXCLUDE，透明浮层上不会擦穿到 PPT），不是整笔对象删除；橡皮本身以 `mode=3` 笔迹入栈，可撤销 / 重做 / 存盘，课后回放按时间还原“擦到哪没到哪”。橡皮工具下画布上跟随一个圆形尺寸环，光标始终保持普通箭头指针 |
| 清除笔迹 | 橡皮面板内「清除笔迹」只清当前页，整批进入全局撤销栈可恢复；撤销 / 重做 / 清除都会立即存盘 |
| 全局跨页撤销 / 重做 | 撤销 / 重做是**跨页的全局时间序栈**（不再每页各存一份），可撤销 / 恢复任意页上的笔画与清页。若下一个动作不在当前页，弹 `MessageBox` 询问是否跨页：选「是」先跳到该动作所在页再执行，选「否」取消本次操作（严格按全局先后，不会偷偷改成撤本页动作）。按钮与 `Ctrl+Z`、`Ctrl+Y`、`Ctrl+Shift+Z` 走同一套逻辑；无可撤销动作时按钮置灰 |
| 残留 / 载入笔迹也能撤销 | 载入 `book.ink` 后会把现存笔画重建成一份干净的“已保存基线”动作（不复活旧的清页动作），所以**重启后或再次放映时，上次留下的批注同样可以撤销**，又不会因为历史清页动作而一键误清整页。同一进程内退出再进放映保留撤销历史；跨重启不持久化动作栈 |
| 翻页 / 缩略图跳页 / 退出放映 | 左下角与右下角**各放一组**纯箭头胶囊，每组都含 `‹`（上一页）和 `›`（下一页），胶囊上**不显示页码**，走 `SlideShowView.Previous / Next`（失败回退方向键）；页码收进底部主控制条（图标 + `当前/总数`），点击后用 `Slide.Export` 把每一页导出为 PNG，打开可滚动的**缩略图网格窗**，双击或选中后经 `SlideShowView.GotoSlide` 跳页（缩略图是可再生成缓存，存于 `cache\thumbs\<文稿哈希>\`，按“完整路径 + 页数 + 文件修改时间”判断是否重新导出）。控制条「退出」调用 `SlideShowView.Exit`（失败回退 Esc）**退出 PPT 全屏放映**，playback 进程与托盘图标保留；结束整个程序用托盘「退出 playback」或 F12 |
| 书写中锁定翻页 | 一笔尚未抬笔期间，低级键盘 / 鼠标钩子吞掉方向键、PageUp / Down、空格、Back / Home / End / 回车与滚轮、鼠标侧键等翻页输入，避免快速书写被翻页打断导致线条被拉直或记错页；抬笔后立即恢复，其余按键一律放行 |
| 选择 / 穿透 | 「选择」按钮或 F8 进入选择模式：浮层在 `WM_NCHITTEST` 里**按区域判定**——只有主控制条、弹出面板和左右角翻页胶囊返回 `HTCLIENT` 可点，其余画布返回 `HTTRANSPARENT`，把鼠标 / 触摸让给 PowerPoint（点超链接、操作 PPT 自带控件）。不再整窗加 `WS_EX_TRANSPARENT`（那会把工具条也一起穿透、且运行中改 ExStyle 未必即时刷新）；再点「软笔 / 橡皮」或按 F8 回到批注 |
| 课后独立回放 | 托盘「回放」打开会话选择器，再进独立回放窗：关键帧画面 + 页码/动画步骤指示 + 按时间生长的笔迹，支持播放/暂停、重播、1/2/4/8 倍速、拖拽进度；控制条是悬浮在画面上的半透明胶囊（不单独占布局高度，最大化/全屏均浮于批注回放之上），支持真全屏（按钮 / 双击画面 / `F11`，`Esc` 退出） |
| 系统托盘常驻 | 自绘图标；右键「打开笔记目录 / 回放 / 退出 playback」，左键双击 = 回放 |
| 便携存储 + 迁移 | 数据全部在 exe 旁 `notes\`；首次启动自动把旧版 `%LOCALAPPDATA%\PptInk`、`%LOCALAPPDATA%\playback` 下的 `.ink` 无损迁入 |
| 落盘格式 | 持久笔迹本 `book.ink`（INK1）；课堂会话 `session.pb`（PBS1）+ 原始分辨率高清 PNG 关键帧（旧会话为 JPG，回放兼容），均为自有二进制格式 |

明确**不做**：整笔对象删除式橡皮（本项目的橡皮是普通局部擦除）、**录音（刻意不录任何声音）**、手势、WPS 兼容、PPT 插件。

## 三、课后回放、会话与笔记存储

目录布局（`<exe目录>` 即 `playback.exe` 所在文件夹）：

```
<exe目录>/notes/
    <文稿名>/
        book.ink                      该文稿跨多节课累积的持久笔迹本（INK1）
        sessions/
            <YYYYMMDD_HHMMSS>/        一次放映 = 一个会话目录
                session.pb            时间轴 + 当次笔迹（PBS1）
                frames/
                    f000001.png        高清关键帧（翻页 / 动画步骤稳定后的 PPT 画面）
                    f000002.png ...    （2026-12-20 之前的旧会话为 .jpg）
```

- **录制内容（无音频）**：进入放映并拿到文稿名后创建会话；持续记录三类信息——① 状态事件：时间戳、页码、`SlideID`、动画 `clickIndex/clickCount`；② 关键帧事件：对应某张 `frames\fXXXXXX.png`（旧会话 `.jpg`）；③ 当次新写的笔迹（带相对会话起点的毫秒时间戳）。退出放映或退出程序时写 `session.pb`。
- **关键帧怎么抓**：优先用 `PrintWindow(PW_RENDERFULLCONTENT)` 只拍 PowerPoint 放映窗口本身（不含批注浮层）；失败时短暂隐藏批注浮层，用屏幕 DC 兜底截屏，再用 WIC 按窗口/屏幕原始分辨率编码为无损 PNG（早期版本为宽 1280、质量 0.78 的 JPEG，播放器仍可读取）。翻页/动画步骤变化并稳定约半秒后截帧（连续点击会不断推后，避免拍到动画中间态），另有约 20s 的定时兜底帧。
- **会话选择器**：报表 ListView 列出 `notes\` 下全部会话，列为「上课时间 / 演示文稿 / 时长 / 笔迹 / 关键帧」；双击一行或点「播放回放」打开回放窗，「打开所在目录」在资源管理器中定位该会话文件夹。
- **回放窗**：独立的 `ID2D1HwndRenderTarget` 自绘窗口，与主浮层的 DirectComposition 路径互不干扰。关键帧按时间切换，笔迹复用 `freehand.cpp` 的同一套轮廓算法、按起笔时间逐笔生长；左上角胶囊实时显示「第 N 页 · 动画步骤 K」（取 `t ≤ 当前播放位置` 的最新状态事件）；悬浮在画面底部的半透明胶囊控制条支持播放/暂停、重播、倍速循环、可拖拽进度条、全屏与 `mm:ss / mm:ss` 时间；控件始终浮在画面/笔迹之上而不单独占用一条布局高度，窗口缩放、最大化或真全屏（无边框弹出窗覆盖整个显示器，进入前保存窗口样式与位置、退出还原）时都自适应。画面按 16:9 等比适配客户区，笔迹坐标随同一变换矩阵对齐关键帧。会话含橡皮擦时，播放器对“截至当前播放位置已出现”的橡皮前缀做反向累积掩码，再对每支普通笔求几何差集，还原橡皮的时序擦除；没有橡皮的旧会话严格走原来的逐笔生长路径。
- **旧数据迁移**：启动时 `store::MigrateOldNotes()` 扫描两个旧 `%LOCALAPPDATA%` 目录，把 `.ink` 按文稿词干迁入新布局；同名且同大小视为重复直接清理旧文件，同名但大小不同则另存为 `book-from-<旧目录>.ink`，绝不覆盖。
- `notes/`、`cache/`、`build/`、`*.exe`、`*.log` 均已在 `.gitignore`，个人笔记、课堂数据与可再生成的缩略图缓存不会进仓库。

## 四、笔迹渲染（鸿合白板算法）

笔迹 = 先把落点拟合成穿过每个落点的样条中心线，再沿中心线生成左右轮廓和圆端帽，拼成一圈闭合多边形后用 `ID2D1PathGeometry` + `D2D1_FILL_MODE_WINDING` 一次填充。骨架来自 [perfect-freehand](https://github.com/steveruizok/perfect-freehand)（MIT），宽度模型已整体替换，代码在 `src/freehand.cpp`。

宽度模型按鸿合白板真机截图逐方向实测（对鸿合写的「我」做脊线方向-宽度统计）：

- **软笔**：扁头笔尖效果。同一支笔里竖画最粗（= 滑块值），横画约为竖画的 0.7，斜画按椭圆在两者间过渡（实测 横 6 / 竖 8 / 斜 7）。宽度只取决于该点的运笔方向，与书写快慢无关。
- **收锋**：正常放慢收笔（抬笔前落点间距 ≤ 3px）不收锋，末端圆钝；快速挑笔（落点间距 ≥ 18px）时末尾线性收到一半，最长 160px，中间线性过渡。速度按约 40ms 的时间常数做因果平滑：拐弯减速时尾巴连续变粗，不会在拐角处闪烁、错位；书写中与抬笔后结果一致。
- **硬笔**：圆头等宽，没有方向变化，也没有收锋。

书写中与抬笔后的关系：书写中、回放半截、抬笔完成三态用完全相同的 `MakeInkOptions(base, hard)`；样条每一段只由它两端和各自的相邻点决定（最后一段用单侧切线，下一点到来后这一段才定型，变化限于笔尖后 1~2 个采样点），方向宽度和收锋都只看当前点自己的切线与落点间距，所以抬笔前后一个像素都不变。

其它机制：中心线用 3 点微平滑压掉整数像素台阶，再做拐点检测（前后各 3 点方向夹角 > 60°）——拐点处的切线取本段方向，所以曲线穿过落点且尖角保持尖锐，不会被平滑拖成弧线（滤波类做法在拐角处手减速时平滑最重，必然拖圆）；相邻落点之间用三次 Hermite 曲线连接并按 1.5px 重采样，小幅度书写时不会露出折线棱角。拐角用标准圆角连接（内侧斜接、外侧补圆弧），急弯内侧只保留向前推进的点，避免自交出针尖大的白点；扁头宽度沿弧长用半个笔宽的长度渐变，避免尖角外侧因宽度突变露出台阶；轮廓点按不超过 2px 的间距抽稀；起笔不足一个笔宽的抖动点丢弃；抬笔完成几何缓存进 `Stroke::geo`。

输入侧两个曾经导致疙瘩/双笔的坑（已修）：

- **历史帧顺序是倒的**：`GetPointerPenInfoHistory / GetPointerTouchInfoHistory / GetPointerInfoHistory` 返回数组第 0 行是**最新帧**（微软文档明确 “reverse chronological order”），必须从 `n-1` 往 `0` 遍历。之前正序追加，同一批合并点倒着连，快速书写时不断触发折返和转角帽。
- **兼容鼠标消息**：未开 `EnableMouseInPointer` 时，触摸/笔在部分机器上还会产生带 `0xFF515700` 签名的合成 `WM_LBUTTON*`，鼠标通道直接按 `GetMessageExtraInfo()` 签名丢弃，避免同一根手指建两条笔。
- `WM_POINTERUP` 先追加最后一批历史帧再收尾，避免抬笔瞬间末点跳变。

## 五、工具条、快捷键与系统托盘

放映时的界面分三块（参考鸿合白板布局；按需求去掉“漫游 / 手掌”，也不把整套索引条塞进中间）：

- **底部居中主控制条**（图标 + 文字竖排，共 8 项）：`菜单`（复用托盘菜单：打开笔记目录 / 回放 / 退出 playback）、`选择`（指针穿透给 PPT，选中态为绿色箭头）、`软笔`（弹出软笔面板）、`橡皮`（弹出橡皮面板）、`撤销`、`恢复`（重做）、`页码`（网格图标 + `当前/总数`，点开幻灯片缩略图预览）、`退出`（退出 PPT 全屏放映，不是退出程序）。
- **左下角 / 右下角各一组翻页胶囊**：每组都有 `‹`、`›` 两个纯箭头按钮（两侧是两套完全相同的上一页 / 下一页），胶囊上不显示任何页码，走 `SlideShowView.Previous / Next`（COM 不可用时回退方向键）。
- **幻灯片预览窗**：点主条`页码`后，先用 `Slide.Export` 把每一页导出成 PNG（缓存到 `cache\thumbs\`），再打开置顶的缩略图网格窗；单击选中、双击或点「跳转到此页」经 `SlideShowView.GotoSlide` 跳页，`Esc` / 「关闭」收起；退出放映时该窗一并关闭。

点「软笔」在其上方弹出面板：软笔 / 硬笔两张卡片、六个色块、粗细滑杆；点「橡皮」弹出：橡皮擦 / 清除笔迹两张卡与细 / 中 / 粗三档。再点一次对应主按钮，或点面板外的空白画布，即可收起面板。

| 键 / 操作 | 作用 |
|---|---|
| 控制条「退出」 | 退出 PowerPoint 全屏放映（playback 进程常驻托盘） |
| F8 | 批注 / 选择穿透切换 |
| F9 | 软笔 / 硬笔 |
| F10 | 粗细循环 |
| F11 | 颜色循环 |
| F12 | 放映期间退出程序（走结束会话 + 存盘的干净路径） |
| Ctrl+Z | 全局撤销一步；目标动作在别的页时弹框询问是否跨页（**仅放映期间注册**，退出放映自动注销） |
| Ctrl+Y / Ctrl+Shift+Z | 全局重做一步，跨页同样先询问（仅放映期间生效） |

> 撤销 / 重做严格按全局时间序：目标动作不在当前页时弹 `MessageBox` 的 Yes / No，选「否」就取消本次操作，不会改为撤销本页动作。F8–F12 与 Ctrl+Z/Y 一样**只在放映期间注册为全局热键**，退出放映立即释放，避免常驻托盘进程在课后抢走其他窗口的按键。课后独立回放窗因此能正常使用 `Space` 播放/暂停、`F11` 切换全屏、`Esc` 退出全屏（也可点悬浮控制条「全屏」按钮或双击画面）；放映之外要结束常驻程序，请用托盘右键「退出 playback」。

系统托盘图标常驻（运行时用 32bpp DIB 手绘的蓝底白色播放三角，不依赖 `.ico` 资源）：

- **右键**：`打开笔记目录`（资源管理器打开 `notes\`）、`回放`（打开会话选择器）、`退出 playback`（等价 F12，先结束会话/存盘再退出）。
- **左键双击**：直接打开回放选择器。
- Windows 11 可能把新图标默认收进“隐藏的图标”溢出区，可把它拖到任务栏上常驻；资源管理器重启后会自动重建图标（监听 `TaskbarCreated`）。

## 六、实现要点（改代码前先看）

- **代码地图**（头文件与 cpp 同名）：
  - `main.cpp`：主浮层窗口、工具条、指针输入、撤销/重做接线、会话录制接线、生命周期与消息循环。
  - `probe.cpp`：放映窗口探测、ROT/NativeOM 挂载、页码/SlideID/`GetClickIndex` 读取，以及 `ExportAllSlidePngs`（经 `ActivePresentation.Slides.Item(i).Export(path,"PNG",w,h)` 批量导出缩略图，高度按 `PageSetup` 宽高比换算）。
  - `ink.cpp`：笔迹数据结构、INK1 二进制读写、跨页全局撤销 / 重做栈（`GAction` 配 `Undo / Redo / PeekUndoKey / PeekRedoKey / SeedBaseline`，`PageInk` 只保留笔画）。
  - `freehand.cpp`：中心线拟合与轮廓几何（软笔/硬笔、收锋）、橡皮擦圆头走廊 `BuildEraserGeometry` 与几何并/差集 `CombineGeom`。
  - `store.cpp`：exe 旁 `notes\` 路径布局、旧数据迁移、资源管理器打开目录。
  - `session.cpp`：PBS1 会话的录制器、序列化/反序列化、`ListSessions` 扫描。
  - `capture.cpp`：`PrintWindow` 抓 PPT 窗 + 屏幕 DC 兜底，WIC 编码高清 PNG（按扩展名兼容 JPEG）。
  - `player.cpp`：会话选择器（ListView 报表）与课后独立回放窗（D2D 自绘 + WIC 解码）。
  - `slidepick.cpp`：页码按钮打开的幻灯片缩略图网格窗（独立置顶顶层窗，`LVS_ICON` ListView + 32 位 ImageList，WIC 等比解码 / letterbox，双击或按钮回调 `GotoSlide`）。
  - `tray.cpp`：托盘图标、右键菜单与 `TaskbarCreated` 重建；另导出 `ShowContextMenuAtCursor` 供主条「菜单」复用同一套托盘菜单。
- **窗口**：主浮层 `WS_POPUP + WS_EX_TOPMOST|TOOLWINDOW|NOACTIVATE|NOREDIRECTIONBITMAP`，DirectComposition + D2D，预乘 alpha，不抢焦点，放映中键盘仍归 PowerPoint；课后回放窗与托盘宿主窗是另外的普通顶层窗，回放窗关闭不退出进程（主消息循环常驻）。
- **输入**：未开 `EnableMouseInPointer`，鼠标走 `WM_MOUSE*`，触屏/笔走 `WM_POINTER*`（`lParam` 与 `ptPixelLocation` 都是屏幕坐标，要减浮层窗口原点 `g_winX/g_winY`；`WM_MOUSEMOVE` 的 `lParam` 则已经是客户区坐标）。多指用 pointer id 各自维护一条 `Stroke`。一笔未抬笔（`g_live` 非空）时，`WH_KEYBOARD_LL / WH_MOUSE_LL` 低级钩子临时吞掉翻页类按键与滚轮 / 侧键；笔画在 `BeginStroke` 时把起笔页存进运行期字段 `Stroke.pageKey`（不序列化），抬笔按该页提交，避免中途翻页把笔画记错页。
- **探测**：`EnumWindows` 找类名 `screenClass` 判放映；数据优先走 ROT：`CLSIDFromProgID("PowerPoint.Application")` → `GetActiveObject` → `IDispatch` 动态 Invoke 读 `ActivePresentation.Slides.Count`、`ActivePresentation.SlideShowWindow.View` 的 `CurrentShowPosition`、`Slide.SlideIndex/SlideID`、`GetClickIndex()/GetClickCount()`、`ActivePresentation.FullName`；页码以 `SlideIndex` 为准并识别结束黑屏的 `Count+1`。放映中 `AccessibleObjectFromWindow(OBJID_NATIVEOM)` 恒回 `E_FAIL 0x80004005`，只保留为兜底。
- **数据格式（均锁版本 1，扩展字段需升版本并保留旧文件可读）**：
  - INK1：`"INK1" | i32 ver | i32 pageCount`，每页 `i64 key | i32 strokeCount`，每笔记录模式（`0` 硬笔 / `1` 软笔 / `3` 橡皮擦，刻意跳过历史值 `2`）/颜色/宽度/时间与逐点 `x,y,p,w,t`。撤销 / 重做的全局动作栈只在内存，不写入 INK1；`Load` 后由 `SeedBaseline` 用现存笔画重建一份干净的逐笔基线（按页 key 升序、优先页放到栈顶）。
  - PBS1：`"PBS1" | i32 ver`，头部为长度前缀 UTF-8 字符串（会话 id、文稿名、完整路径）+ 起始 Unix 秒、屏幕宽高、时长；随后是状态/帧事件数组与“和 INK1 完全相同的单笔字节”。
- **D2D 坑**：`CreateBitmapFromDxgiSurface` 只给 `TARGET` 会返回 `E_INVALIDARG`，必须 `TARGET | CANNOT_DRAW`；交换链用 `B8G8R8A8_UNORM / ALPHA_MODE_PREMULTIPLIED / FLIP_SEQUENTIAL`。包含 `windows.h` 前定义 `NOMINMAX`，否则 `std::min/max/clamp` 会被宏搞坏；含反斜杠的注释行尾不要留 `\`（会触发 C4010 行连接吞掉下行声明）。
- **单实例**：`CreateMutexW("Local\\PlaybackOverlay_singleton")`，否则两个浮层叠画，症状是“一笔画出好几笔”。
- **文稿名**：未保存文稿的 `Presentation.Name` 返回首张幻灯片标题（会变成“第 1 页”），必须优先用 `FullName` 取文件名，再用 `store::StemOf` 取词干。
- **构建**：`build.bat` 保持 CRLF + ASCII，当前源文件清单为 `main probe ink freehand store session capture player tray slidepick` 十个 cpp，与 `CMakeLists.txt` 保持一致；`CMakeLists.txt` 额外链接 `windowscodecs`、`comctl32`（`build.bat` 主要靠各 cpp 内的 `#pragma comment(lib,...)`）。`src/app.manifest` 通过 `/MANIFEST:EMBED /MANIFESTUAC:NO /MANIFESTINPUT` 并进 exe，改动后记得重编。`icons/` 下的 PNG 是控制条图标源文件：`build.bat` 编译成功后 `xcopy /E /I /Y icons build\icons\`，CMake 用 `add_custom_command(... copy_directory ...)` 做 POST_BUILD 复制；新增图标要把文件放进 `icons/`，并在 `main.cpp` 的 `kIcoFile` / `IcoId` 登记，资源包没有的图标直接用 D2D 矢量绘制。

## 七、已知限制

- 触摸一体机 / 压感笔真机尚未上机验证（本机只能注入鼠标）；算法已不依赖硬件压力值。
- 鼠标调试通道：别的窗口抢焦点时 `SetCapture` 会断，一笔可能被拆成几段（真触摸走 pointer 通道，不受影响）。
- 只做了单显示器、100% DPI 的坐标换算；多屏 / 高 DPI 需按 `GetDpiForWindow` 与显示器原点补齐。
- 底部居中主控制条可能与 PowerPoint 自带的底部悬浮导航条在垂直位置上接近；翻页已放到左右下角的两组纯箭头胶囊以避开中间区域，若真机仍重叠，可再把主条做成可拖动或无操作自动半隐。
- 幻灯片缩略图由 PowerPoint `Slide.Export` 在 UI 线程同步导出（几十页约数秒，期间显示等待光标、浮层定时器暂时不响应），并按文稿缓存到 `cache\thumbs\`；若放映中 PowerPoint 弹了模态对话框导致导出失败，会弹框提示，关掉对话框后重点页码即可。
- 课后回放还原的是“关键帧位图 + 动画步骤序号 + 矢量笔迹”，**不是 PPT 原件**：不能在回放窗里继续操作 PPT，也不是逐帧录像；关键帧只在翻页/动画步骤稳定后和定时兜底时产生。按需求不录制声音。
- 撤销 / 重做动作栈不跨**重启**持久化：INK1 只保存笔迹。`InkBook::Load` 读入后调用 `SeedBaseline`，把现存笔画按页 key 重建成干净的逐笔 Add 基线（key 升序、优先把当前页放到栈顶），因此重启后旧批注仍可逐笔撤销，同时不会复活上一场遗留的清页 / 删除动作而误清整页。同一进程内退出放映不再清空历史（退出放映只存盘），同一份文稿退出后再进仍可跨页撤销；彻底退出 playback 后内存动作栈消失。`InkBook::Load` 会先整体清空再读入（不向已有页追加），载入失败且旧文件存在时先改名为 `*.corrupt-<会话id>.ink` 隔离，避免空内存首次存盘覆盖历史笔记。
- 进程以管理员运行（`requireAdministrator`），每次启动都要过 UAC；提权进程不收非提权进程的合成输入（`SendInput` 之类的模拟笔迹），真实触摸 / 笔 / 鼠标不受影响。

## 八、日志

每次启动覆盖写 exe 同目录的 `playback.log`（同时输出到 `OutputDebugString`）。关键行前缀：`[win]` 窗口与生命周期、`[gfx]` 图形初始化、`[probe]` 放映探测与页码/动画步骤、`[input]` 笔/穿透、`[ui]` 控件动作、`[icon]` PNG 图标加载、`[edit]` 撤销重做、`[ink]` 落笔与落盘、`[session]` 会话录制/抓帧、`[player]` 课后回放、`[tray]` 托盘注册。

## 九、许可证

本项目基于 [GNU Affero General Public License v3.0（AGPL-3.0）](LICENSE) 发布，完整协议文本见 [LICENSE](LICENSE)。
