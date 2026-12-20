// capture.h —— 把 PPT 放映画面抓成关键帧（默认原始分辨率 PNG）
//
// 首选 PrintWindow(PW_RENDERFULLCONTENT) 让放映窗口自绘：拍的是 PPT 自己的窗口，
// 不会把本程序的透明批注浮层烤进图片；个别机器/驱动上会返回全黑，此时由调用方
// 短暂隐藏浮层后改用屏幕 DC 抓取兜底。
//
// 输出格式由 path 扩展名决定：.png 无损高清（课堂小字不发虚），其余按高质量 JPEG。
#pragma once

#include <windows.h>
#include <string>

namespace cap {

// 窗口自绘抓取。rc 为窗口在屏幕上的矩形（同时决定源宽高）。
// targetWidth>0 时等比缩放到该宽度；传 0 表示按窗口/屏幕原始分辨率保存。
// 全黑或失败返回 false。
bool CaptureWindow(HWND hwnd, const RECT& rc,
                   const std::wstring& path, int targetWidth);

// 从屏幕 DC 直接抓 rc 区域。调用前应先隐藏批注浮层与回放小窗，否则笔迹会入镜。
bool CaptureScreen(const RECT& rc,
                   const std::wstring& path, int targetWidth);

} // namespace cap
