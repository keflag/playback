// tray.h —— 系统托盘常驻图标
//
// 右键菜单：打开笔记目录 / 回放 / 退出 playback；左键双击直接打开回放选择器。
// 托盘宿主是一个永不显示的顶层窗（比 HWND_MESSAGE 更适合承载右键菜单）。
#pragma once

#include <windows.h>

#include <string>
#include <vector>

namespace tray {

// 注册托盘图标并创建宿主窗。hMain 为主浮层窗，“退出”时向它发 DestroyWindow，
// 以复用主窗 WM_DESTROY 里“结束会话 + 存盘”的干净退出路径。
bool Init(HINSTANCE hInst, HWND hMain);

// 删除图标、销毁宿主窗与图标资源；可在消息循环结束后安全调用一次。
void Shutdown();

// 在当前光标位置弹出与托盘右键完全相同的菜单（打开笔记目录 / 回放 / 退出）。
// 供主浮层控制条的“菜单”按钮复用，避免再维护一套菜单。
void ShowContextMenuAtCursor();

// 弹出一个单选字符串菜单（用于“索引/跳页”）。
// 返回用户选中项的 1 基序号；取消或无项时返回 0。
int PickFromMenu(const std::vector<std::wstring>& items);

} // namespace tray
