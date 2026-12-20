// slidepick.h —— 幻灯片缩略图预览 / 跳页选择窗
//
// 点主控制条里的页码按钮后打开：用 PowerPoint 的 Slide.Export 预先把每一页
// 导成 PNG，在这里以可滚动的图标网格展示；双击（或选中后点“跳转到此页”）
// 经回调通知 main 用 SlideShowView.GotoSlide 跳页。
//
// 与批注浮层分离成独立置顶窗口：滚动、焦点、缩略图解码都走标准 Win32 控件，
// 不往 NOACTIVATE 的 DirectComposition 浮层里塞子窗口。
#pragma once

#include <windows.h>

#include <functional>
#include <string>
#include <vector>

namespace slidepick {

struct Item {
    int           index = 0;      // 真实幻灯片序号（1 基 SlideIndex），跳页用
    std::wstring  pngPath;        // 该页缩略图绝对路径
    std::wstring  title;          // 列表标签，例如 “第 3 页”
};

// 打开（或前置已有的）缩略图选择窗。全部在主线程消息循环里使用。
//   items        每一页的缩略图与序号
//   currentIndex 当前页序号，用于初始选中并滚动到可见
//   onPick       用户选定某页后回调（参数为 SlideIndex），随后窗口自动关闭
//   onClose      窗口销毁后的收尾回调（可空），用于复位主条高亮等
void Open(HINSTANCE hInst, HWND owner,
          std::vector<Item> items, int currentIndex,
          std::function<void(int)> onPick,
          std::function<void()> onClose = nullptr);

// 若选择窗开着则关闭（退出放映时调用，避免留下指向已结束放映的窗口）
void CloseIfOpen();

} // namespace slidepick
