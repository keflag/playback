// player.h —— 课后独立回放：会话选择器 + 回放窗口
//
// 与放映时的浮层、F7 小回放窗完全独立：下课后从托盘「回放」打开选择器，
// 选择一次课（notes/<文稿>/sessions/<时间戳>/）后在单独窗口里看
// “PPT 关键帧（含动画分步状态）+ 按时间叠加的矢量笔迹”。
#pragma once

#include <windows.h>
#include <string>

namespace player {

// 打开（或前置已有的）会话选择器窗口。所有窗口都在主线程消息循环里。
void OpenPicker(HINSTANCE hInst);

// 直接打开某个会话目录（目录内应有 session.pb 与 frames/）。
// 也供命令行 --play <dir> 与调试使用。
void OpenSession(HINSTANCE hInst, const std::wstring& sessionDir);

} // namespace player
