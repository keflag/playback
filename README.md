# playback —— PowerPoint 放映批注浮层（C++ / Direct2D，非插件）

> [!IMPORTANT]
> 本项目部分代码使用了 AI 工具进行编写

一个独立进程的透明置顶浮层：PowerPoint 进入放映时自动出现，退出放映自动收墨并保存。
不注册 COM 加载项、不碰 PPT 文件、不依赖 VSTO / Qt / Python，因此不会被 PowerPoint 判定为插件。

## 一、运行

```
build.bat                       # 调 MSVC 直接编译 -> build\playback.exe
build\playback.exe              # 常驻后台，进放映自动接管
```

只需要它一直开着。开 PowerPoint → F5 放映 → 屏幕底部出现工具条 → 直接写；Esc 退出放映，笔迹按页存盘。
程序只有这一个 exe（CRT 静态链接），没有配置文件、没有命令行参数。

exe 的清单（`src/app.manifest`）要求管理员权限，所以**每次启动都会弹 UAC**。这是刻意的：浮层与以管理员运行的 PowerPoint 处在同一完整性级别，`GetActiveObject` 才挂得上 ROT，否则表现就是"页码不跟着翻"。想开机自启又不想每次点确认，用「任务计划程序」勾选"以最高权限运行"，别放启动项。

## 二、功能（就是全部功能）

| 功能 | 说明 |
|---|---|
| 多指/多笔书写 | 每个 `WM_POINTER` 指针独立一条笔迹，互不干扰；触摸、笔、鼠标统一管线 |
| 自动跟随放映 | 探测 `screenClass` 窗口判定进出放映；浮层对齐放映窗口矩形 |
| 自动翻页 | 每 400ms 读 `CurrentShowPosition` + `Slide.SlideID`，按 SlideID 分页存墨，来回翻页笔迹跟着走 |
| 软笔（默认）/ 硬笔 | 粗细算法同鸿合白板：软笔 = 扁头笔尖（竖画 = 滑块值，横画约为竖画的 0.7，斜画介于两者之间）+ 快速挑笔时末尾收锋、慢速收笔圆钝；硬笔 = 圆头严格等宽。与书写速度（宽度）、硬件压力都无关 |
| 粗细可调 | 底部滑块连续调节 4–56 px（即笔画主体宽度），F10 在 10/14/20/28/40 间循环 |
| 换颜色 | 红 / 蓝 / 绿 / 黄 / 黑 / 白 六色 |
| 清页 | 只清当前页，立即落盘 |
| 笔/穿透 | F8 或工具条「笔」键：关闭后所有输入透传给 PowerPoint（点超链接等） |
| 笔迹回放 | 独立小窗（F7）：播放 / 暂停 / 重播 / 进度条，不占工具条；产品形态仍在调整 |
| 落盘 | `%LOCALAPPDATA%\playback\<演示文稿名>.ink`，自有二进制格式，进出放映自动读写 |

明确不做：橡皮擦、撤销、录音、手势、WPS 兼容、PPT 插件。

## 三、笔迹渲染（鸿合白板算法）

笔迹 = 先把落点拟合成穿过每个落点的样条中心线，再沿中心线生成左右轮廓和圆端帽，拼成一圈闭合多边形后用 `ID2D1PathGeometry` + `D2D1_FILL_MODE_WINDING` 一次填充。骨架来自 [perfect-freehand](https://github.com/steveruizok/perfect-freehand)（MIT），宽度模型已整体替换，代码在 `src/freehand.cpp`。

宽度模型按鸿合白板真机截图逐方向实测（对鸿合写的「我」做脊线方向-宽度统计）：

- **软笔**：扁头笔尖效果。同一支笔里竖画最粗（= 滑块值），横画约为竖画的 0.7，斜画按椭圆在两者间过渡（实测 横 6 / 竖 8 / 斜 7）。宽度只取决于该点的运笔方向，与书写快慢无关。
- **收锋**：正常放慢收笔（抬笔前落点间距 ≤ 3px）不收锋，末端圆钝；快速挑笔（落点间距 ≥ 18px）时末尾线性收到一半，最长 160px，中间线性过渡。速度按约 40ms 的时间常数做因果平滑：拐弯减速时尾巴连续变粗，不会在拐角处闪烁、错位；书写中与抬笔后结果一致。
- **硬笔**：圆头等宽，没有方向变化，也没有收锋。

书写中与抬笔后的关系：书写中、回放半截、抬笔完成三态用完全相同的 `MakeInkOptions(base, hard)`；样条每一段只由它两端和各自的相邻点决定（最后一段用单侧切线，下一点到来后这一段才定型，变化限于笔尖后 1~2 个采样点），方向宽度和收锋都只看当前点自己的切线与落点间距，所以抬笔前后一个像素都不变。

其它机制：中心线用 3 点微平滑压掉整数像素台阶，再做拐点检测（前后各 3 点方向夹角 > 60°）——拐点处的切线取本段方向，所以曲线穿过落点且尖角保持尖锐，不会被平滑拖成弧线（滤波类做法在拐角处手减速时平滑最重，必然拖圆）；相邻落点之间用三次 Hermite 曲线连接并按 1.5px 重采样，小幅度书写时不会露出折线棱角。拐角用标准圆角连接（内侧斜接、外侧补圆弧），急弯内侧只保留向前推进的点，避免自交出针尖大的白点；扁头宽度沿弧长用半个笔宽的长度渐变，避免尖角外侧因宽度突变露出台阶；轮廓点按不超过 2px 的间距抽稀；起笔不足一个笔宽的抖动点丢弃；抬笔完成几何缓存进 `Stroke::geo`。

输入侧两个曾经导致疙瘩/双笔的坑（已修）：

- **历史帧顺序是倒的**：`GetPointerPenInfoHistory / GetPointerTouchInfoHistory / GetPointerInfoHistory` 返回数组第 0 行是**最新帧**（微软文档明确 "reverse chronological order"），必须从 `n-1` 往 `0` 遍历。之前正序追加，同一批合并点倒着连，快速书写时不断触发折返和转角帽。
- **兼容鼠标消息**：未开 `EnableMouseInPointer` 时，触摸/笔在部分机器上还会产生带 `0xFF515700` 签名的合成 `WM_LBUTTON*`，鼠标通道直接按 `GetMessageExtraInfo()` 签名丢弃，避免同一根手指建两条笔。
- `WM_POINTERUP` 先追加最后一批历史帧再收尾，避免抬笔瞬间末点跳变。

## 四、快捷键与工具条

工具条在**屏幕底部居中**（考虑教师操作高度），平时半透明、命中区域才响应。

`P页 | 笔 | ● ● ● ● ● ● | 粗细滑块 | 软笔/硬笔 | 清页 | ×`（× 只退出程序，不影响放映）

| 键 | 作用 |
|---|---|
| F7 | 显示/隐藏独立回放窗 |
| F8 | 笔 / 穿透 |
| F9 | 软笔 / 硬笔 |
| F10 | 粗细循环 |
| F11 | 颜色循环 |
| F12 | 退出程序 |

## 五、实现要点（改代码前先看）

- **代码地图**：`main.cpp` 窗口、工具条、输入、回放窗、落盘与主循环；`probe.cpp` 放映状态探测；`ink.cpp` 笔迹数据与二进制读写；`freehand.cpp` 轮廓算法。头文件与 cpp 同名。
- **窗口**：`WS_POPUP + WS_EX_TOPMOST|TOOLWINDOW|NOACTIVATE|NOREDIRECTIONBITMAP`，DirectComposition + D2D，预乘 alpha。不抢焦点，放映中键盘仍归 PowerPoint。
- **输入**：未开 `EnableMouseInPointer`，鼠标走 `WM_MOUSE*`，触屏/笔走 `WM_POINTER*`（`lParam` 与 `ptPixelLocation` 都是屏幕坐标，要减浮层窗口原点 `g_winX/g_winY`）。多指用 pointer id 各自维护一条 `Stroke`。
- **探测**：`EnumWindows` 找类名 `screenClass` 判放映；数据走 ROT：`CLSIDFromProgID("PowerPoint.Application")` → `GetActiveObject` → `IDispatch` 动态 Invoke 读 `ActivePresentation.SlideShowWindow.View.CurrentShowPosition`、`View.Slide.SlideID`、`ActivePresentation.FullName`。放映中 `AccessibleObjectFromWindow(OBJID_NATIVEOM)` 恒回 `E_FAIL 0x80004005`，只保留为兜底。
- **D2D 坑**：`CreateBitmapFromDxgiSurface` 只给 `TARGET` 会返回 `E_INVALIDARG`，必须 `TARGET | CANNOT_DRAW`；交换链用 `B8G8R8A8_UNORM / ALPHA_MODE_PREMULTIPLIED / FLIP_SEQUENTIAL`。
- **单实例**：`CreateMutexW("Local\\PlaybackOverlay_singleton")`，否则两个浮层叠画，症状是"一笔画出好几笔"。
- **文稿名**：未保存文稿的 `Presentation.Name` 返回首张幻灯片标题（会变成"第 1 页"），必须优先用 `FullName` 取文件名。
- **构建**：`build.bat` 保持 CRLF + ASCII；源文件列表是 `main/probe/ink/freehand` 四个 cpp，与 `CMakeLists.txt` 一致；`src/app.manifest` 通过 `/MANIFEST:EMBED /MANIFESTUAC:NO /MANIFESTINPUT` 并进 exe，改动后记得重编。

## 六、已知限制

- 触摸一体机 / 压感笔真机尚未上机验证（本机只能注入鼠标）；算法已不依赖硬件压力值。
- 鼠标调试通道：别的窗口抢焦点时 `SetCapture` 会断，一笔可能被拆成几段（真触摸走 pointer 通道，不受影响）。
- 只做了单显示器、100% DPI 的坐标换算；多屏 / 高 DPI 需按 `GetDpiForWindow` 与显示器原点补齐。
- 工具条可能与 PowerPoint 自带的底部悬浮导航条位置重叠。
- 回放目前是"按笔的时间戳重放绘制过程"的独立小窗初版；用户所说的回放形态尚未最终定义，先不扩展。
- 进程以管理员运行（`requireAdministrator`），每次启动都要过 UAC；提权进程不收非提权进程的合成输入（`SendInput` 之类的模拟笔迹），真实触摸 / 笔 / 鼠标不受影响。

## 七、日志

每次启动覆盖写 exe 同目录的 `playback.log`（同时输出到 `OutputDebugString`）。关键行前缀：`[win]` 窗口与生命周期、`[gfx]` 图形初始化、`[probe]` 放映探测与页码、`[input]` 笔/穿透、`[ink]` 落笔与落盘、`[replay]` 回放、`[ui]` 工具条动作。

## 八、许可证

本项目基于 [GNU Affero General Public License v3.0（AGPL-3.0）](LICENSE) 发布，完整协议文本见 [LICENSE](LICENSE)。
