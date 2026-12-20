// probe.h —— PowerPoint 放映状态探测
//
// 回答：是否在放映、放映窗口矩形、第几页、SlideID、当前动画点击步骤。
// 全部走公开接口：EnumWindows 找 screenClass 窗口判断放映，
// 再顺着 ActivePresentation -> SlideShowWindow -> View 读页码与 ClickIndex。
// 不注入、不 hook、不读 Office 进程内存。
#pragma once

#include <windows.h>
#include <string>

// 由 main.cpp 实现：写日志文件 + OutputDebugString
void LogLine(const std::wstring& s);

struct ProbeState
{
    bool         inShow = false;      // screenClass 窗口存在 = 正在放映
    HWND         screenHwnd = nullptr;
    RECT         screenRect{};        // 放映窗口矩形，浮层按它对齐
    int          page = 0;            // 1 基真实页序（优先 Slide.SlideIndex）；0 表示还没读到
    int          showPos = 0;         // CurrentShowPosition 原值；结束黑屏时可能 = 总页数+1
    int          slideCount = 0;      // 文稿总页数（Slides.Count）
    bool         atEnd = false;       // 正停在“放映结束，单击退出”黑屏（ShowPosition=Count+1）
    int          slideId = 0;         // Slide.SlideID，跨重排稳定
    int          click = 0;           // 当前页动画/分步的点击序号（SlideShowView.GetClickIndex）
    int          clickCount = 0;      // 当前页动画点击总数（GetClickCount）
    std::wstring presName;            // 演示文稿 FullName/Name，决定笔迹落到哪个文件
    std::wstring status = L"等待 PowerPoint 进入放映…";
};

class PptProbe
{
public:
    ~PptProbe();

    // 由外部定时器每 ~400ms 调一次
    void Poll();

    const ProbeState& State() const { return m_s; }

private:
    bool AttachRot();
    void Attach(HWND hint);
    void Detach();
    void ReadPage();

    ProbeState m_s;
    IDispatch* m_app = nullptr;   // PowerPoint.Application
    HWND       m_frame = nullptr; // 挂上 NativeOM 的那个窗口
    int        m_missingTicks = 0; // screenClass 连续缺失计数，用于退出防抖
};
