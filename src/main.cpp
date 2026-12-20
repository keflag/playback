// main.cpp —— PowerPoint 放映批注浮层
//
// 职责：
//   书写（触摸 / 笔 / 鼠标）· 换颜色 · 调粗细 · 软笔 / 硬笔 · 清页 · 撤销 / 重做 · 当前页笔迹回放
// 不做：橡皮、图形识别、荧光笔、激光笔、白板、导出、录音、WPS 兼容。
//
// 结构：探测 PowerPoint 放映窗口（screenClass）+ 自绘的透明置顶浮层（DirectComposition）。
// 不写加载项、不注入、不 hook，放映状态只经公开 COM 接口读取。
//
// 热键：F7 回放窗  F8 笔 / 穿透  F9 软笔 / 硬笔  F10 粗细  F11 颜色  F12 退出
//       放映中 Ctrl+Z 撤销，Ctrl+Y / Ctrl+Shift+Z 重做（退出放映即释放）
// 日志：exe 同目录 playback.log

#define WINVER 0x0A00
#define _WIN32_WINNT 0x0A00
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX

#include <windows.h>
#include <windowsx.h>
#include <shellapi.h>

#include <d2d1_3.h>
#include <d3d11.h>
#include <dcomp.h>
#include <dwrite.h>
#include <dxgi1_3.h>

#include <wrl/client.h>

#include <algorithm>
#include <cmath>
#include <cstdarg>
#include <cstdio>
#include <memory>
#include <string>
#include <unordered_map>
#include <vector>

#include "ink.h"
#include "freehand.h"
#include "probe.h"
#include "store.h"
#include "session.h"
#include "capture.h"
#include "player.h"
#include "tray.h"

#pragma comment(lib, "d3d11.lib")
#pragma comment(lib, "dxgi.lib")
#pragma comment(lib, "dcomp.lib")
#pragma comment(lib, "d2d1.lib")
#pragma comment(lib, "dwrite.lib")
#pragma comment(lib, "oleacc.lib")
#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "oleaut32.lib")
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "gdi32.lib")
#pragma comment(lib, "shell32.lib")

using Microsoft::WRL::ComPtr;

// ---------------------------------------------------------------- 日志

static std::wstring g_logPath;

// 同时输出到调试器和 playback.log：现场没有调试器时也能事后回看
void LogLine(const std::wstring& s)
{
    OutputDebugStringW(s.c_str());
    OutputDebugStringW(L"\n");
    FILE* f = nullptr;
    if (!g_logPath.empty() && _wfopen_s(&f, g_logPath.c_str(), L"a, ccs=UTF-8") == 0 && f) {
        fwprintf(f, L"%s\n", s.c_str());
        fclose(f);
    }
}

// 带格式化的日志，单条上限 1024 字符
static void LogF(const wchar_t* fmt, ...)
{
    wchar_t buf[1024];
    va_list ap;
    va_start(ap, fmt);
    vswprintf_s(buf, fmt, ap);
    va_end(ap);
    LogLine(buf);
}

// ---------------------------------------------------------------- 全局状态

static HINSTANCE g_hInst = nullptr;
static HWND g_hwnd = nullptr;
static UINT g_w = 0, g_h = 0;
static int  g_winX = 0, g_winY = 0;   // 浮层原点：指针消息给的是屏幕坐标，减掉才是笔迹坐标

// 渲染链：D3D11 设备 → 合成交换链 → DirectComposition 的 target / visual
static ComPtr<ID3D11Device>         g_d3d;
static ComPtr<IDXGIDevice>          g_dxgiDev;
static ComPtr<IDXGIFactory2>        g_dxgiFactory;
static ComPtr<IDXGISwapChain1>      g_swap;
static ComPtr<IDCompositionDevice>  g_dcomp;
static ComPtr<IDCompositionTarget>  g_target;
static ComPtr<IDCompositionVisual>  g_visual;

// 绘制链：D2D 工厂 / 设备 / 设备上下文 + 画笔 + 文字
static ComPtr<ID2D1Factory1>        g_d2d;
static ComPtr<ID2D1Device>          g_d2dDevice;
static ComPtr<ID2D1DeviceContext>   g_dc;
static ComPtr<ID2D1SolidColorBrush> g_brush;
static ComPtr<IDWriteFactory>       g_dw;
static ComPtr<IDWriteTextFormat>    g_txt;     // 工具条文字（居中）
static ComPtr<IDWriteTextFormat>    g_txtSm;   // 页码、线宽等小字

static InkBook                                  g_ink;    // 已抬笔的笔迹，按页存
static std::unordered_map<UINT32, Stroke>       g_live;   // 正在写的笔，一个指针一条，抬笔后并入页面
static PptProbe                                 g_probe;
static double                                   g_tick0 = 0;   // 会话零点，笔迹时间戳都以它为准

static bool   g_visible = false;
static bool   g_penEnabled = true;     // 笔模式：吃指针输入；关掉 = 全部透传给 PowerPoint
static int    g_colorIdx = 0;
static float  g_widthPx = 20.f;        // 笔画主体宽度（滑块值），鸿合对照约 24~28
static const float kWidthMin = 4.f, kWidthMax = 56.f;
static int    g_penModeIdx = 0;        // 0 软笔（默认）/ 1 硬笔
static std::wstring g_loadedPres;      // 已经载入笔迹的演示文稿，避免重复读盘
static std::wstring g_inkPath;         // 当前演示文稿的落盘路径（退出放映后 probe 会清 presName）
static bool   g_dirty = false;

// 课后回放会话录制：进放映建会话，状态变化记时间轴并抓关键帧，退出放映写 session.pb
static sess::Recorder g_rec;
static std::wstring   g_sessionDir;
static double         g_showSinceMs = 0.0;
static bool           g_sessPrevInShow = false;
static bool           g_settlePending = false;
static double         g_settleAtMs = 0.0;
static double         g_lastFrameMs = -1.0e9;

static const D2D1_COLOR_F kColors[] = {
    { 0.996f, 0.114f, 0.067f, 1.f },   // 红：鸿合 #FE1D11（真机截图与导出 XML 实测）
    { 0.12f, 0.45f, 0.95f, 1.f },   // 蓝
    { 0.10f, 0.70f, 0.30f, 1.f },   // 绿
    { 0.98f, 0.72f, 0.08f, 1.f },   // 黄
    { 0.08f, 0.08f, 0.08f, 1.f },   // 黑
    { 1.00f, 1.00f, 1.00f, 1.f },   // 白
};
static const float kWidths[] = { 10.f, 14.f, 20.f, 28.f, 40.f };  // F10 循环档位（要连续微调就拖滑块）

static double NowMs() { return static_cast<double>(GetTickCount64() - static_cast<ULONGLONG>(g_tick0)); }

// ---------------------------------------------------------------- 图形

// 浮层跟着放映窗口改尺寸时调用，交换链缓冲必须一起重建，否则画面会按旧尺寸拉伸
static void Resize(UINT w, UINT h)
{
    if (!g_swap || w == 0 || h == 0) return;
    g_w = w;
    g_h = h;
    HRESULT hr = g_swap->ResizeBuffers(0, w, h, DXGI_FORMAT_UNKNOWN, 0);
    if (FAILED(hr)) LogF(L"[gfx] ResizeBuffers 失败 0x%08X", (unsigned)hr);
}

static HRESULT InitGraphics()
{
    D3D_FEATURE_LEVEL want[] = { D3D_FEATURE_LEVEL_11_1, D3D_FEATURE_LEVEL_11_0,
                                 D3D_FEATURE_LEVEL_10_1, D3D_FEATURE_LEVEL_10_0 };
    D3D_FEATURE_LEVEL got{};
    ComPtr<ID3D11DeviceContext> ctx;

    // BGRA 支持是 D2D 与 DirectComposition 互通的硬要求
    HRESULT hr = D3D11CreateDevice(nullptr, D3D_DRIVER_TYPE_HARDWARE, nullptr,
                                   D3D11_CREATE_DEVICE_BGRA_SUPPORT,
                                   want, _countof(want), D3D11_SDK_VERSION,
                                   &g_d3d, &got, &ctx);
    if (FAILED(hr)) { LogF(L"[gfx] D3D11CreateDevice 0x%08X", (unsigned)hr); return hr; }
    LogF(L"[gfx] D3D11 就绪 featureLevel=0x%X", (unsigned)got);

    if (FAILED(g_d3d.As(&g_dxgiDev))) return E_FAIL;

    ComPtr<IDXGIAdapter> adapter;
    if (FAILED(g_dxgiDev->GetAdapter(&adapter))) return E_FAIL;
    if (FAILED(adapter->GetParent(IID_PPV_ARGS(&g_dxgiFactory)))) return E_FAIL;

    hr = DCompositionCreateDevice(g_dxgiDev.Get(), IID_PPV_ARGS(&g_dcomp));
    if (FAILED(hr)) { LogF(L"[gfx] DCompositionCreateDevice 0x%08X", (unsigned)hr); return hr; }

    hr = g_dcomp->CreateTargetForHwnd(g_hwnd, TRUE, &g_target);
    if (FAILED(hr)) { LogF(L"[gfx] CreateTargetForHwnd 0x%08X", (unsigned)hr); return hr; }
    hr = g_dcomp->CreateVisual(&g_visual);
    if (FAILED(hr)) return hr;

    // 合成交换链：预乘 alpha + FLIP_SEQUENTIAL，才能和桌面合成器叠加出半透明浮层
    DXGI_SWAP_CHAIN_DESC1 sc{};
    sc.Width = g_w;
    sc.Height = g_h;
    sc.Format = DXGI_FORMAT_B8G8R8A8_UNORM;
    sc.SampleDesc = { 1, 0 };
    sc.BufferUsage = DXGI_USAGE_RENDER_TARGET_OUTPUT;
    sc.BufferCount = 2;
    sc.SwapEffect = DXGI_SWAP_EFFECT_FLIP_SEQUENTIAL;
    sc.AlphaMode = DXGI_ALPHA_MODE_PREMULTIPLIED;
    sc.Flags = 0;

    hr = g_dxgiFactory->CreateSwapChainForComposition(g_d3d.Get(), &sc, nullptr, &g_swap);
    if (FAILED(hr)) { LogF(L"[gfx] CreateSwapChainForComposition 0x%08X", (unsigned)hr); return hr; }

    // 书写要跟手，帧延迟压到 1
    ComPtr<IDXGISwapChain2> swap2;
    if (SUCCEEDED(g_swap.As(&swap2))) swap2->SetMaximumFrameLatency(1);

    g_visual->SetContent(g_swap.Get());
    g_target->SetRoot(g_visual.Get());
    g_dcomp->Commit();

    D2D1_FACTORY_OPTIONS fo{};
    hr = D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, __uuidof(ID2D1Factory1),
                           &fo, reinterpret_cast<void**>(g_d2d.GetAddressOf()));
    if (FAILED(hr)) { LogF(L"[gfx] D2D1CreateFactory 0x%08X", (unsigned)hr); return hr; }

    hr = g_d2d->CreateDevice(g_dxgiDev.Get(), &g_d2dDevice);
    if (FAILED(hr)) return hr;
    hr = g_d2dDevice->CreateDeviceContext(D2D1_DEVICE_CONTEXT_OPTIONS_NONE, &g_dc);
    if (FAILED(hr)) return hr;
    hr = g_dc->CreateSolidColorBrush(kColors[0], &g_brush);
    if (FAILED(hr)) return hr;

    // 文字失败不致命：工具条退化成纯色块，书写不受影响
    hr = DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory),
                             reinterpret_cast<IUnknown**>(g_dw.GetAddressOf()));
    if (SUCCEEDED(hr)) {
        g_dw->CreateTextFormat(L"Microsoft YaHei UI", nullptr,
                               DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STYLE_NORMAL,
                               DWRITE_FONT_STRETCH_NORMAL, 16.f, L"zh-cn", &g_txt);
        if (g_txt) {
            g_txt->SetTextAlignment(DWRITE_TEXT_ALIGNMENT_CENTER);
            g_txt->SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_CENTER);
        }
        g_dw->CreateTextFormat(L"Microsoft YaHei UI", nullptr,
                               DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STYLE_NORMAL,
                               DWRITE_FONT_STRETCH_NORMAL, 13.f, L"zh-cn", &g_txtSm);
        if (g_txtSm) {
            g_txtSm->SetTextAlignment(DWRITE_TEXT_ALIGNMENT_CENTER);
            g_txtSm->SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_CENTER);
        }
    }

    LogLine(L"[gfx] DirectComposition + D2D 初始化完成");
    return S_OK;
}

// ---------------------------------------------------------------- 回放状态

struct ReplayState
{
    bool   active = false;
    bool   paused = false;
    double start = 0;       // 播放起点（暂停时会被推后）
    double pausedAt = 0;
    double dur = 0;         // 压缩后的总时长
    std::vector<double> off;   // 每笔在时间轴上的起点，笔间空隙已压缩
};

static ReplayState g_replay;

// ---------------------------------------------------------------- 工具条

struct TBtn { int id; D2D1_RECT_F r; };
static std::vector<TBtn> g_btns;
static D2D1_RECT_F      g_tbBg{};
static float            g_tbBarX0 = 0, g_tbBarW = 0;
static D2D1_RECT_F      g_sliderTrack{};   // 滑块轨道，左右端用于数值映射
static D2D1_RECT_F      g_modeRect{};      // 「软笔|硬笔」分段控件整块

static const int ID_PEN = 1;
static const int ID_COLOR0 = 10;   // 10..15 六个色点
static const int ID_WIDTH_SLIDE = 21;   // 粗细滑块，整块都是命中区
static const int ID_MODE = 30;
static const int ID_CLEAR = 40;
static const int ID_REPLAY = 41;
static const int ID_UNDO = 42;
static const int ID_REDO = 43;
static const int ID_EXIT = 50;
static const int ID_PAGE = 70;

static void LayoutToolbar()
{
    g_btns.clear();
    if (!g_probe.State().inShow) return;

    struct Item { int id; float w; };
    std::vector<Item> items;
    items.push_back({ ID_PAGE, 58 });
    items.push_back({ 60, 6 });              // 60 = 分隔留白，不参与命中
    items.push_back({ ID_PEN, 44 });
    items.push_back({ 60, 6 });
    for (int i = 0; i < 6; ++i)   items.push_back({ ID_COLOR0 + i, 36 });
    items.push_back({ 60, 6 });
    items.push_back({ ID_WIDTH_SLIDE, 150 });   // 轨道 + 数值
    items.push_back({ 60, 6 });
    items.push_back({ ID_MODE, 108 });   // 「软笔 | 硬笔」
    items.push_back({ 60, 6 });
    items.push_back({ ID_UNDO, 52 });
    items.push_back({ 60, 6 });
    items.push_back({ ID_REDO, 52 });
    items.push_back({ 60, 6 });
    items.push_back({ ID_CLEAR, 56 });
    items.push_back({ 60, 6 });
    items.push_back({ ID_EXIT, 38 });

    // 贴屏幕底边：教师站在屏幕前操作，工具条放到上面够不着
    const float h = 48.f;
    const float y = static_cast<float>(g_h) - h - 8.f;
    float total = 16.f;
    for (auto& it : items) total += it.w;

    float x = std::max(8.f, (static_cast<float>(g_w) - total) * 0.5f);
    g_tbBg = D2D1::RectF(x, y, x + total, y + h);
    g_tbBarX0 = x;
    g_tbBarW = total;

    x += 8.f;
    for (auto& it : items) {
        if (it.id != 60) g_btns.push_back({ it.id, D2D1::RectF(x, y, x + it.w, y + h) });
        x += it.w;
    }

    g_sliderTrack = D2D1::RectF(0, 0, 0, 0);
    g_modeRect = D2D1::RectF(0, 0, 0, 0);
    for (const auto& b : g_btns) {
        if (b.id == ID_WIDTH_SLIDE) {
            const float cy = (b.r.top + b.r.bottom) * 0.5f;
            // 内边距要和 DrawToolbar 里画的轨道一致：左 10，右边留 42 给数值
            g_sliderTrack = D2D1::RectF(b.r.left + 10.f, cy - 2.f, b.r.right - 42.f, cy + 2.f);
        } else if (b.id == ID_MODE) {
            g_modeRect = b.r;
        }
    }
}

// 分段控件：落在左半 = 软笔，右半 = 硬笔（触摸和鼠标同一套判断）
static void SetModeFromX(float x)
{
    if (g_modeRect.right <= g_modeRect.left) return;
    const float mid = (g_modeRect.left + g_modeRect.right) * 0.5f;
    g_penModeIdx = (x < mid) ? 0 : 1;
}

// ---------------------------------------------------------------- 粗细滑块拖拽

static bool   g_sliderDrag = false;
static UINT32 g_sliderPid = 0;   // 鼠标通道统一用 0xFFFFFFFF

static float SliderWidthFromX(float x)
{
    const float span = std::max(1.f, g_sliderTrack.right - g_sliderTrack.left);
    const float t = std::clamp((x - g_sliderTrack.left) / span, 0.f, 1.f);
    return kWidthMin + t * (kWidthMax - kWidthMin);
}

static float SliderXFromWidth(float w)
{
    const float t = std::clamp((w - kWidthMin) / (kWidthMax - kWidthMin), 0.f, 1.f);
    return g_sliderTrack.left + t * (g_sliderTrack.right - g_sliderTrack.left);
}

static bool SliderActive(UINT32 pid) { return g_sliderDrag && g_sliderPid == pid; }

static void SliderBegin(UINT32 pid, int x)
{
    g_sliderDrag = true;
    g_sliderPid = pid;
    g_widthPx = SliderWidthFromX(static_cast<float>(x));
}

static void SliderMove(UINT32 pid, int x)
{
    if (!SliderActive(pid)) return;
    g_widthPx = SliderWidthFromX(static_cast<float>(x));
}

static void SliderEnd(UINT32 pid)
{
    if (g_sliderDrag && g_sliderPid == pid) {
        g_sliderDrag = false;
        g_sliderPid = 0;
    }
}

static int HitToolbar(int cx, int cy)
{
    const float fx = static_cast<float>(cx), fy = static_cast<float>(cy);
    // 底边多给 6px 容差，触摸点偏下一点也能按到
    if (fy < g_tbBg.top || fy > g_tbBg.bottom + 6 || fx < g_tbBg.left || fx > g_tbBg.right) return 0;
    for (const auto& b : g_btns)
        if (fx >= b.r.left && fx <= b.r.right && fy >= b.r.top && fy <= b.r.bottom) return b.id;
    return 0;
}

static void FillRound(const D2D1_RECT_F& r, const D2D1_COLOR_F& c, float rad)
{
    g_brush->SetColor(c);
    g_dc->FillRoundedRectangle(D2D1::RoundedRect(r, rad, rad), g_brush.Get());
}

// 中文的行框重心比字形低，整体上抬几像素才能和旁边的色点对齐
static void TextIn(const wchar_t* s, const D2D1_RECT_F& r, const D2D1_COLOR_F& c,
                   const ComPtr<IDWriteTextFormat>& f, float dy = -4.f)
{
    if (!f || !s) return;
    D2D1_RECT_F rr = D2D1::RectF(r.left, r.top + dy, r.right, r.bottom + dy);
    g_brush->SetColor(c);
    g_dc->DrawTextW(s, static_cast<UINT32>(wcslen(s)), f.Get(), rr, g_brush.Get());
}

static const D2D1_COLOR_F kInkWhite{ 1, 1, 1, 0.95f };
static const D2D1_COLOR_F kDim{ 1, 1, 1, 0.55f };
static const D2D1_COLOR_F kHl{ 1, 1, 1, 0.16f };

static long long PageKey();   // 定义在后面“书写”一节，工具条按钮的可用态要用到

static void DrawToolbar()
{
    if (g_btns.empty()) return;

    FillRound(g_tbBg, D2D1::ColorF(0.08f, 0.08f, 0.10f, 0.86f), 10.f);

    const auto& st = g_probe.State();
    wchar_t pageBuf[32];
    swprintf_s(pageBuf, L"P%d", st.page);

    for (const auto& b : g_btns) {
        const auto r = b.r;

        if (b.id == ID_PAGE) {
            TextIn(pageBuf, r, kDim, g_txtSm);
        }
        else if (b.id == ID_PEN) {
            // 笔模式高亮；关掉时写"手"，表示输入会穿给 PowerPoint
            if (g_penEnabled) FillRound(r, kHl, 8.f);
            TextIn(g_penEnabled ? L"笔" : L"手", r, g_penEnabled ? kInkWhite : kDim, g_txt);
        }
        else if (b.id >= ID_COLOR0 && b.id < ID_COLOR0 + 6) {
            const int i = b.id - ID_COLOR0;
            const float cx = (r.left + r.right) * 0.5f, cy = (r.top + r.bottom) * 0.5f;
            g_brush->SetColor(kColors[i]);
            g_dc->FillEllipse(D2D1::Ellipse(D2D1::Point2F(cx, cy), 11.f, 11.f), g_brush.Get());
            if (i == g_colorIdx) {
                g_brush->SetColor(kInkWhite);
                g_dc->DrawEllipse(D2D1::Ellipse(D2D1::Point2F(cx, cy), 14.f, 14.f), g_brush.Get(), 1.6f);
            }
        }
        else if (b.id == ID_WIDTH_SLIDE) {
            const float cy = (r.top + r.bottom) * 0.5f;
            const float x0 = r.left + 10.f, x1 = r.right - 42.f;
            const float tx = SliderXFromWidth(g_widthPx);

            // 轨道底槽
            FillRound(D2D1::RectF(x0, cy - 2.5f, x1, cy + 2.5f),
                      D2D1::ColorF(1, 1, 1, 0.22f), 2.5f);
            // 已选段用当前墨色，所见即所得
            if (tx > x0 + 1.f) {
                g_brush->SetColor(kColors[g_colorIdx]);
                g_dc->FillRoundedRectangle(
                    D2D1::RoundedRect(D2D1::RectF(x0, cy - 2.5f, tx, cy + 2.5f), 2.5f, 2.5f),
                    g_brush.Get());
            }
            // 拖块：墨色实心 + 白边，半径 9 保证手指也抓得住
            g_brush->SetColor(kColors[g_colorIdx]);
            g_dc->FillEllipse(D2D1::Ellipse(D2D1::Point2F(tx, cy), 9.f, 9.f), g_brush.Get());
            g_brush->SetColor(kInkWhite);
            g_dc->DrawEllipse(D2D1::Ellipse(D2D1::Point2F(tx, cy), 9.f, 9.f), g_brush.Get(), 1.6f);

            // 当前值（取整 px）
            wchar_t wb[16];
            swprintf_s(wb, L"%d", static_cast<int>(g_widthPx + 0.5f));
            TextIn(wb, D2D1::RectF(r.right - 40.f, r.top, r.right - 2.f, r.bottom),
                   kInkWhite, g_txtSm);
        }
        else if (b.id == ID_MODE) {
            // 分段控件：左「软笔」右「硬笔」，白胶囊标出当前档
            FillRound(r, D2D1::ColorF(1, 1, 1, 0.08f), 9.f);
            const float mid = (r.left + r.right) * 0.5f;
            const D2D1_RECT_F seg[2] = {
                D2D1::RectF(r.left + 3.f, r.top + 5.f, mid - 1.5f, r.bottom - 5.f),
                D2D1::RectF(mid + 1.5f, r.top + 5.f, r.right - 3.f, r.bottom - 5.f)
            };
            const wchar_t* names[2] = { L"软笔", L"硬笔" };
            for (int i = 0; i < 2; ++i) {
                const bool sel = (g_penModeIdx == i);
                if (sel) FillRound(seg[i], D2D1::ColorF(0.96f, 0.96f, 0.98f, 1.f), 7.f);
                TextIn(names[i], seg[i],
                       sel ? D2D1::ColorF(0.10f, 0.10f, 0.12f, 1.f)
                           : D2D1::ColorF(1, 1, 1, 0.62f),
                       g_txt);
            }
        }
        else if (b.id == ID_UNDO || b.id == ID_REDO) {
            // 没有可撤销/重做的动作时变灰，但仍占据布局，避免按钮左右跳动
            const bool en = (b.id == ID_UNDO) ? g_ink.CanUndo(PageKey())
                                              : g_ink.CanRedo(PageKey());
            TextIn(b.id == ID_UNDO ? L"撤销" : L"重做", r,
                   en ? kInkWhite : kDim, g_txtSm);
        }
        else if (b.id == ID_CLEAR) {
            TextIn(L"清页", r, kInkWhite, g_txt);
        }
        else if (b.id == ID_EXIT) {
            TextIn(L"×", r, kDim, g_txt);
        }
    }
}

// ---------------------------------------------------------------- 书写

// 页面 key：优先 SlideID（拖动排序后依然对得上），没有就退化成页码 ×1000000 防撞号
static long long PageKey()
{
    const auto& st = g_probe.State();
    if (st.slideId) return static_cast<long long>(st.slideId);
    if (st.page)    return static_cast<long long>(st.page) * 1000000LL;
    return 0;
}

static void PushSample(Stroke& s, float cx, float cy, float pressure)
{
    // 完全重合的点没有信息量，还会让切线退化
    if (!s.pts.empty()) {
        const Sample& q = s.pts.back();
        if (fabsf(q.x - cx) < 0.01f && fabsf(q.y - cy) < 0.01f) return;
    }

    Sample p;
    p.x = cx;
    p.y = cy;
    p.p = pressure;
    p.t = static_cast<float>(NowMs() - s.t0);
    p.w = s.base;      // 落点标称宽度，存档用；实际线宽由 BuildFreehand 按方向模型算

    s.pts.push_back(p);
    s.geoDirty = true;
}

static Stroke* BeginStroke(UINT32 pid, PenMode mode, float x, float y, float pressure)
{
    Stroke s;
    s.mode = mode;
    s.color = kColors[g_colorIdx];
    s.base = g_widthPx;
    s.t0 = static_cast<float>(NowMs());
    s.tEnd = s.t0;

    Stroke& ref = g_live[pid];
    ref = std::move(s);
    PushSample(ref, x, y, pressure);
    return &ref;
}

static void EndStroke(UINT32 pid)
{
    auto it = g_live.find(pid);
    if (it == g_live.end()) return;

    Stroke& s = it->second;
    s.tEnd = static_cast<float>(NowMs());
    if (!s.pts.empty()) {
        // 顺手记一下包围盒，出问题时能对上"这一笔到底画在哪"
        float x0 = 1e9f, y0 = 1e9f, x1 = -1e9f, y1 = -1e9f;
        for (const auto& p : s.pts) {
            x0 = std::min(x0, p.x); y0 = std::min(y0, p.y);
            x1 = std::max(x1, p.x); y1 = std::max(y1, p.y);
        }
        LogF(L"[ink] 落笔 pid=%u 点数=%d 用时=%.0fms 范围=%.0f,%.0f-%.0f,%.0f",
             pid, static_cast<int>(s.pts.size()), s.tEnd - s.t0, x0, y0, x1, y1);

        s.geoDirty = true;
        // 会话录制要在 move 进 InkBook 之前复制一份（Recorder 内部会换算会话时间）
        if (g_rec.active()) g_rec.AddStroke(s);
        g_ink.AddStroke(PageKey(), std::move(s));
        g_dirty = true;
    }
    g_live.erase(it);
}

// 合并帧历史：不做这一步，快速划线会被还原成折线，转角处轮廓也会出尖刺。
// 坑：GetPointer*History 返回的数组是倒序的（最新帧在第 0 行），
// 必须从 n-1 往 0 遍历，否则同一批合并点会倒着连，写快了全是折返疙瘩。
static void AppendHistory(UINT32 pid, POINTER_INPUT_TYPE t, Stroke* s)
{
    UINT32 n = 0;

    if (t == PT_PEN) {
        if (!GetPointerPenInfoHistory(pid, &n, nullptr) || n == 0) return;
        std::vector<POINTER_PEN_INFO> h(n);
        if (!GetPointerPenInfoHistory(pid, &n, h.data())) return;
        for (UINT32 k = n; k-- > 0;) {
            const auto& e = h[k];
            PushSample(*s, static_cast<float>(e.pointerInfo.ptPixelLocation.x - g_winX),
                           static_cast<float>(e.pointerInfo.ptPixelLocation.y - g_winY),
                           e.pressure / 1024.f);
        }
    } else if (t == PT_TOUCH) {
        if (!GetPointerTouchInfoHistory(pid, &n, nullptr) || n == 0) return;
        std::vector<POINTER_TOUCH_INFO> h(n);
        if (!GetPointerTouchInfoHistory(pid, &n, h.data())) return;
        for (UINT32 k = n; k-- > 0;) {
            const auto& e = h[k];
            float pr = 1.f;
            // 有的触摸屏根本不报压力，缺省按满压处理
            if (e.touchMask & TOUCH_MASK_PRESSURE) pr = e.pressure / 1024.f;
            PushSample(*s, static_cast<float>(e.pointerInfo.ptPixelLocation.x - g_winX),
                           static_cast<float>(e.pointerInfo.ptPixelLocation.y - g_winY), pr);
        }
    } else {
        if (!GetPointerInfoHistory(pid, &n, nullptr) || n == 0) return;
        std::vector<POINTER_INFO> h(n);
        if (!GetPointerInfoHistory(pid, &n, h.data())) return;
        for (UINT32 k = n; k-- > 0;) {
            const auto& e = h[k];
            PushSample(*s, static_cast<float>(e.ptPixelLocation.x - g_winX),
                           static_cast<float>(e.ptPixelLocation.y - g_winY), 1.f);
        }
    }
}

// 线宽与输入设备、书写速度都无关：只看用户选的软笔/硬笔。
// 一体机上那支笔的压力曲线各家不同，接进来只会退化成等宽线。
static PenMode ModeFor(POINTER_INPUT_TYPE, UINT32)
{
    return g_penModeIdx == 1 ? PenMode::Hard : PenMode::Pseudo;
}

// ---------------------------------------------------------------- 回放实现

static void StartReplay()
{
    auto& strokes = g_ink.Page(PageKey()).strokes;
    if (strokes.empty()) return;

    // 笔间空隙压到最多 600ms：真实课堂上一笔到下一笔可能隔几分钟，
    // 原样回放会让人以为程序卡死
    const double kMaxGap = 600.0;

    g_replay.off.clear();
    g_replay.off.reserve(strokes.size());

    double cursor = 0;
    double prevEnd = -1e30;
    for (size_t i = 0; i < strokes.size(); ++i) {
        const Stroke& s = strokes[i];
        if (i > 0) {
            const double gap = std::clamp(static_cast<double>(s.t0) - prevEnd, 0.0, kMaxGap);
            cursor += gap;
        }
        g_replay.off.push_back(cursor);
        // 每笔至少占 16ms，否则单点笔会被压成 0 长度
        cursor += std::max(16.0, static_cast<double>(s.tEnd) - static_cast<double>(s.t0));
        prevEnd = std::max(prevEnd, static_cast<double>(s.tEnd));
    }

    g_replay.active = true;
    g_replay.start = NowMs();
    g_replay.dur = cursor;
    LogF(L"[replay] 开始 用时=%.0fms 笔数=%d", g_replay.dur, static_cast<int>(strokes.size()));
}

static void StopReplay()
{
    if (g_replay.active) LogLine(L"[replay] 停止");
    g_replay.active = false;
    g_replay.paused = false;
}

static double ReplayClock()
{
    if (!g_replay.active) return 0;
    const double now = g_replay.paused ? g_replay.pausedAt : NowMs();
    return std::clamp(now - g_replay.start, 0.0, g_replay.dur);
}

static void ReplaySetPaused(bool pause)
{
    if (!g_replay.active || g_replay.paused == pause) return;
    if (pause) {
        g_replay.paused = true;
        g_replay.pausedAt = NowMs();
    } else {
        // 把暂停过去的这段时间从起点推后，恢复播放时进度不跳
        g_replay.start += NowMs() - g_replay.pausedAt;
        g_replay.paused = false;
    }
}

static void ReplaySeek(double t)
{
    if (!g_replay.active) return;
    t = std::clamp(t, 0.0, g_replay.dur);
    g_replay.start = NowMs() - t;
    if (g_replay.paused) g_replay.pausedAt = NowMs();
}

// ---------------------------------------------------------------- 渲染

static void DrawDot(const D2D1_COLOR_F& c, float x, float y, float w)
{
    g_brush->SetColor(c);
    const float r = std::max(0.8f, w * 0.5f);
    g_dc->FillEllipse(D2D1::Ellipse(D2D1::Point2F(x, y), r, r), g_brush.Get());
}

// localT < 0：整条都画；>= 0：只画这个时刻之前的部分（回放）。
// live = true 表示正在写的笔。
// 关键点：书写中、回放半截、抬笔完成三态用的是同一套 FhOptions，
// 同一点集必得同一几何，所以笔尖在抬笔瞬间一个像素都不会变。
static void DrawStroke(Stroke& s, double localT, bool live = false)
{
    if (s.pts.empty()) return;

    size_t n = s.pts.size();
    bool partial = false;

    if (localT >= 0) {
        n = 0;
        while (n < s.pts.size() && s.pts[n].t <= localT) ++n;
        if (n == 0) return;
        partial = (n < s.pts.size());
    }

    if (n == 1) { DrawDot(s.color, s.pts[0].x, s.pts[0].y, s.base * 0.5f); return; }

    const FhOptions opt = MakeInkOptions(s.base, s.mode == PenMode::Hard);

    // 书写中 / 回放半截：每帧按当前前缀建临时几何，不进缓存
    if (live || partial) {
        ComPtr<ID2D1PathGeometry> tmp = BuildFreehand(g_d2d.Get(), s.pts.data(), n, opt);
        if (tmp) { g_brush->SetColor(s.color); g_dc->FillGeometry(tmp.Get(), g_brush.Get()); }
        return;
    }

    // 抬笔完成：缓存几何。参数与书写中完全一致，最后一帧就是抬笔后的样子
    if (s.geoDirty || !s.geo) {
        s.geo = BuildFreehand(g_d2d.Get(), s.pts.data(), s.pts.size(), opt);
        s.geoDirty = false;
    }
    if (s.geo) { g_brush->SetColor(s.color); g_dc->FillGeometry(s.geo.Get(), g_brush.Get()); }
}

// 渲染节流：Present 会阻塞等合成器取帧，若每个输入消息都同步整帧重绘，
// 输入消息就会排在 Present 后面处理，写起来一顿一顿。两次呈现之间至少隔 10ms，
// 期间来的更新只记一个"待绘制"，交给 16ms 定时器补一帧；输入消息始终能及时处理。
static ULONGLONG g_lastPresentTick = 0;
static bool      g_pendingRender = false;

static void Render()
{
    if (!g_dc || !g_swap || !g_visible) return;

    const ULONGLONG now = GetTickCount64();
    if (now - g_lastPresentTick < 10) { g_pendingRender = true; return; }
    g_pendingRender = false;

    ComPtr<IDXGISurface> surf;
    if (FAILED(g_swap->GetBuffer(0, IID_PPV_ARGS(&surf)))) return;

    // TARGET 必须和 CANNOT_DRAW 一起给，只给 TARGET 时 D2D 会返回 E_INVALIDARG
    D2D1_BITMAP_PROPERTIES1 bp = D2D1::BitmapProperties1(
        D2D1_BITMAP_OPTIONS_TARGET | D2D1_BITMAP_OPTIONS_CANNOT_DRAW,
        D2D1::PixelFormat(DXGI_FORMAT_B8G8R8A8_UNORM, D2D1_ALPHA_MODE_PREMULTIPLIED),
        96.f, 96.f);

    ComPtr<ID2D1Bitmap1> target;
    if (FAILED(g_dc->CreateBitmapFromDxgiSurface(surf.Get(), &bp, &target))) return;

    g_dc->SetTarget(target.Get());
    g_dc->SetDpi(96.f, 96.f);
    g_dc->BeginDraw();
    g_dc->Clear(D2D1::ColorF(0.f, 0.f, 0.f, 0.f));

    if (g_probe.State().inShow) {
        const long long key = PageKey();
        auto& strokes = g_ink.Page(key).strokes;

        if (g_replay.active) {
            const double c = ReplayClock();
            const size_t n = std::min(strokes.size(), g_replay.off.size());
            for (size_t i = 0; i < n; ++i)
                DrawStroke(strokes[i], c - g_replay.off[i]);
            // 播到头停在完整画面并自动暂停（按钮随之变回"播放"）
            if (!g_replay.paused && c >= g_replay.dur) ReplaySetPaused(true);
        } else {
            for (auto& s : strokes) DrawStroke(s, -1);
            for (auto& kv : g_live) DrawStroke(kv.second, -1, true);
        }

        LayoutToolbar();
        DrawToolbar();
    }

    const HRESULT hr = g_dc->EndDraw();
    g_dc->SetTarget(nullptr);
    if (SUCCEEDED(hr)) {
        g_swap->Present(0, 0);
        g_lastPresentTick = GetTickCount64();
    } else {
        g_pendingRender = true;   // 这一帧没画成，下一拍重试
    }
}

// ---------------------------------------------------------------- 回放窗口
//
// 回放是独立小窗（播放 / 暂停 / 重播 / 进度条 / 关闭），不挤进批注工具条。
// 用 ID2D1HwndRenderTarget 自绘，和浮层的 DirectComposition 是两套互不干扰的渲染路径。

static HWND g_rwnd = nullptr;
static ComPtr<ID2D1HwndRenderTarget> g_rt;
static ComPtr<ID2D1SolidColorBrush>  g_rtBrush;
static const int RW_W = 384, RW_H = 64;

static D2D1_RECT_F RwBtnPlay()  { return D2D1::RectF(10.f, 12.f, 74.f, 52.f); }
static D2D1_RECT_F RwBtnAgain() { return D2D1::RectF(78.f, 12.f, 136.f, 52.f); }
static D2D1_RECT_F RwBar()      { return D2D1::RectF(146.f, 26.f, 340.f, 38.f); }
static D2D1_RECT_F RwBtnClose() { return D2D1::RectF(346.f, 18.f, 374.f, 46.f); }

static bool RwHit(const D2D1_RECT_F& r, int x, int y)
{
    return x >= r.left && x <= r.right && y >= r.top && y <= r.bottom;
}

static void RwFill(const D2D1_RECT_F& r, const D2D1_COLOR_F& c, float rad)
{
    if (!g_rtBrush) return;
    g_rtBrush->SetColor(c);
    g_rt->FillRoundedRectangle(D2D1::RoundedRect(r, rad, rad), g_rtBrush.Get());
}

static void RwText(const wchar_t* s, const D2D1_RECT_F& r, const D2D1_COLOR_F& c,
                   const ComPtr<IDWriteTextFormat>& f, float dy = -4.f)
{
    if (!g_rtBrush || !f || !s) return;
    g_rtBrush->SetColor(c);
    g_rt->DrawTextW(s, static_cast<UINT32>(wcslen(s)), f.Get(),
                    D2D1::RectF(r.left, r.top + dy, r.right, r.bottom + dy), g_rtBrush.Get());
}

static void DrawReplayWindow()
{
    if (!g_rt || !g_rtBrush) return;

    g_rt->BeginDraw();
    g_rt->Clear(D2D1::ColorF(0.07f, 0.07f, 0.09f, 1.f));

    const bool playing = g_replay.active && !g_replay.paused;

    RwFill(RwBtnPlay(), D2D1::ColorF(1, 1, 1, playing ? 0.22f : 0.12f), 8.f);
    RwText(playing ? L"暂停" : L"播放", RwBtnPlay(), D2D1::ColorF(1, 1, 1, 0.95f), g_txt);

    RwFill(RwBtnAgain(), D2D1::ColorF(1, 1, 1, 0.12f), 8.f);
    RwText(L"重播", RwBtnAgain(), D2D1::ColorF(1, 1, 1, 0.95f), g_txt);

    const auto bar = RwBar();
    RwFill(bar, D2D1::ColorF(1, 1, 1, 0.16f), 3.f);

    if (g_replay.dur > 0) {
        const float p = std::clamp(static_cast<float>(ReplayClock() / g_replay.dur), 0.f, 1.f);
        D2D1_RECT_F fill = bar;
        fill.right = bar.left + (bar.right - bar.left) * p;
        if (fill.right > fill.left + 1.f) RwFill(fill, D2D1::ColorF(1.f, 0.55f, 0.35f, 0.95f), 3.f);
    }

    RwText(L"×", RwBtnClose(), D2D1::ColorF(1, 1, 1, 0.6f), g_txt);

    g_rt->EndDraw();
}

static void PositionReplayWindow()
{
    if (!g_rwnd) return;
    const int x = g_winX + static_cast<int>(g_w) - RW_W - 16;
    const int y = g_winY + static_cast<int>(g_h) - RW_H - 72;   // 让开底部工具条
    SetWindowPos(g_rwnd, HWND_TOPMOST, x, y, RW_W, RW_H, SWP_NOACTIVATE);
}

static void HideReplayWindow()
{
    if (!g_rwnd) return;
    KillTimer(g_rwnd, 1);
    ShowWindow(g_rwnd, SW_HIDE);
    StopReplay();
    Render();
}

static void ShowReplayWindow()
{
    if (!g_probe.State().inShow || !g_rwnd) return;
    if (g_ink.Page(PageKey()).strokes.empty()) {
        LogLine(L"[replay] 本页没有笔迹");
        return;
    }

    StartReplay();
    PositionReplayWindow();
    ShowWindow(g_rwnd, SW_SHOWNOACTIVATE);
    SetWindowPos(g_rwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    SetTimer(g_rwnd, 1, 30, nullptr);   // 30ms 刷新，进度条才走得顺
    InvalidateRect(g_rwnd, nullptr, FALSE);
    LogLine(L"[replay] 窗口打开");
}

static void ToggleReplayWindow()
{
    if (g_rwnd && IsWindowVisible(g_rwnd)) HideReplayWindow();
    else ShowReplayWindow();
}

static LRESULT CALLBACK ReplayWndProc(HWND h, UINT msg, WPARAM wp, LPARAM lp)
{
    switch (msg) {

    case WM_PAINT: {
        PAINTSTRUCT ps;
        BeginPaint(h, &ps);
        DrawReplayWindow();
        EndPaint(h, &ps);
        return 0;
    }

    case WM_TIMER:
        if (wp == 1) {
            if (g_replay.active && !g_replay.paused) InvalidateRect(h, nullptr, FALSE);
            return 0;
        }
        break;

    case WM_LBUTTONDOWN: {
        const int x = GET_X_LPARAM(lp), y = GET_Y_LPARAM(lp);

        if (RwHit(RwBtnClose(), x, y)) { HideReplayWindow(); return 0; }

        if (RwHit(RwBtnPlay(), x, y)) {
            // 已经播完再点"播放"就从头来
            if (g_replay.paused && ReplayClock() >= g_replay.dur - 1.0) ReplaySeek(0);
            ReplaySetPaused(!g_replay.paused);
            InvalidateRect(h, nullptr, FALSE);
            return 0;
        }

        if (RwHit(RwBtnAgain(), x, y)) {
            ReplaySeek(0);
            ReplaySetPaused(false);
            InvalidateRect(h, nullptr, FALSE);
            return 0;
        }

        // 点进度条跳转
        if (RwHit(RwBar(), x, y) && g_replay.dur > 0) {
            const auto bar = RwBar();
            const float t = std::clamp((x - bar.left) / (bar.right - bar.left), 0.f, 1.f);
            ReplaySeek(t * g_replay.dur);
            InvalidateRect(h, nullptr, FALSE);
            return 0;
        }
        return 0;
    }

    case WM_CLOSE:
        HideReplayWindow();
        return 0;
    }

    return DefWindowProcW(h, msg, wp, lp);
}

static void InitReplayWindow(HINSTANCE hInst)
{
    WNDCLASSEXW rc{};
    rc.cbSize = sizeof(rc);
    rc.style = CS_HREDRAW | CS_VREDRAW;
    rc.lpfnWndProc = ReplayWndProc;
    rc.hInstance = hInst;
    rc.hCursor = LoadCursorW(nullptr, IDC_ARROW);
    rc.lpszClassName = L"PlaybackReplay";
    if (!RegisterClassExW(&rc)) {
        LogLine(L"[replay] RegisterClassEx 失败");
        return;
    }

    g_rwnd = CreateWindowExW(WS_EX_TOPMOST | WS_EX_TOOLWINDOW,
                             rc.lpszClassName, L"笔迹回放", WS_POPUP,
                             0, 0, RW_W, RW_H, nullptr, nullptr, hInst, nullptr);
    if (!g_rwnd) {
        LogLine(L"[replay] CreateWindowEx 失败");
        return;
    }

    if (g_d2d) {
        g_d2d->CreateHwndRenderTarget(
            D2D1::RenderTargetProperties(),
            D2D1::HwndRenderTargetProperties(g_rwnd, D2D1::SizeU(RW_W, RW_H)),
            &g_rt);
        if (g_rt) g_rt->CreateSolidColorBrush(D2D1::ColorF(1, 1, 1, 1), &g_rtBrush);
    }
    LogLine(L"[replay] 回放窗口就绪");
}

// ---------------------------------------------------------------- 落盘

// 笔迹本统一落在 exe 同目录的 notes\<文稿名>\book.ink（便携存储，见 store.h）
static std::wstring InkPathFor(const std::wstring& presName)
{
    return store::BookPath(presName);
}

static void SaveIfDirty()
{
    if (!g_dirty || g_inkPath.empty()) return;
    if (g_ink.Save(g_inkPath)) {
        g_dirty = false;
        LogLine(L"[ink] 已保存 " + g_inkPath);
    } else {
        LogLine(L"[ink] 保存失败 " + g_inkPath);
    }
}

// ---------------------------------------------------------------- 放映同步

// 切换笔 / 穿透：穿透靠 WS_EX_TRANSPARENT，笔模式还要注册指针目标，
// 否则触摸会先被 PowerPoint 的窗口吃掉
static void SetPenEnabled(bool on, bool force = false)
{
    if (!force && g_penEnabled == on) return;
    g_penEnabled = on;

    LONG_PTR ex = GetWindowLongPtrW(g_hwnd, GWL_EXSTYLE);
    if (on) ex &= ~static_cast<LONG_PTR>(WS_EX_TRANSPARENT);
    else    ex |= static_cast<LONG_PTR>(WS_EX_TRANSPARENT);
    SetWindowLongPtrW(g_hwnd, GWL_EXSTYLE, ex);

    if (on) {
        RegisterPointerInputTarget(g_hwnd, PT_TOUCH);
        RegisterPointerInputTarget(g_hwnd, PT_PEN);
    } else {
        UnregisterPointerInputTarget(g_hwnd, PT_TOUCH);
        UnregisterPointerInputTarget(g_hwnd, PT_PEN);
        g_live.clear();   // 穿透时手上的笔作废，免得抬笔后补进一条断线
    }
    LogF(L"[input] 笔模式=%d（0=穿透给 PPT）", static_cast<int>(on));
}

// 撤销/重做热键只在放映期间占用：RegisterHotKey 是全局的，常驻会抢走其他软件的 Ctrl+Z。
// 进放映时注册，退出放映立即注销；注册失败（被别的程序占用）不影响按钮使用。
static void RegisterEditHotkeys()
{
    RegisterHotKey(g_hwnd, 7, MOD_CONTROL | MOD_NOREPEAT, 'Z');
    RegisterHotKey(g_hwnd, 8, MOD_CONTROL | MOD_NOREPEAT, 'Y');
    RegisterHotKey(g_hwnd, 9, MOD_CONTROL | MOD_SHIFT | MOD_NOREPEAT, 'Z');
}

static void UnregisterEditHotkeys()
{
    UnregisterHotKey(g_hwnd, 7);
    UnregisterHotKey(g_hwnd, 8);
    UnregisterHotKey(g_hwnd, 9);
}

// 每 400ms 跟着探测结果走一遍：进放映就显形并对齐放映窗口，退出放映就收墨存盘
static void SyncOverlayToShow()
{
    const auto& st = g_probe.State();
    // 上一次已绘制到屏幕上的页 key（SlideID 优先）。键盘/翻页笔翻页不会产生指针
    // 消息，若不主动检测变化并置脏，按需渲染的浮层会一直停在旧页画面与旧页码。
    static long long s_viewKey = 0;

    if (st.inShow) {
        RECT want = st.screenRect;
        // 拿不到放映窗口矩形时退回整屏，总比不显示强
        if (want.right <= want.left || want.bottom <= want.top) {
            want = { 0, 0, GetSystemMetrics(SM_CXSCREEN), GetSystemMetrics(SM_CYSCREEN) };
        }

        // 首次显形或矩形变化后必须主动出一帧：本窗是 NOREDIRECTIONBITMAP + 按需渲染，
        // 只 ShowWindow 不会自动绘制，旧版要等用户点一下产生输入才看到工具条/笔迹。
        bool frameNeeded = false;

        if (!g_visible) {
            ShowWindow(g_hwnd, SW_SHOWNOACTIVATE);
            g_visible = true;
            frameNeeded = true;
            SetPenEnabled(true, /*force=*/true);
            RegisterEditHotkeys();
        }

        RECT cur{};
        GetWindowRect(g_hwnd, &cur);
        if (!EqualRect(&cur, &want)) {
            const UINT w = static_cast<UINT>(want.right - want.left);
            const UINT h = static_cast<UINT>(want.bottom - want.top);
            SetWindowPos(g_hwnd, HWND_TOPMOST, want.left, want.top, w, h, SWP_NOACTIVATE);
            g_winX = want.left;
            g_winY = want.top;
            Resize(w, h);
            frameNeeded = true;
        } else {
            // 位置没变也要定期提一次 topmost，别被其他置顶窗压下去
            SetWindowPos(g_hwnd, HWND_TOPMOST, 0, 0, 0, 0,
                         SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
        }

        // 回放窗口同为 topmost：必须排在浮层之后抬起，否则被浮层盖住点不到
        if (g_rwnd && IsWindowVisible(g_rwnd)) {
            SetWindowPos(g_rwnd, HWND_TOPMOST, 0, 0, 0, 0,
                         SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
        }

        // 页码/SlideID 变化（键盘方向键、翻页笔、在 PPT 上点翻页）同样必须立即重绘：
        // 本窗是按需渲染，不主动置脏就会一直显示旧页笔迹与旧页码，直到下一次指针输入。
        const long long keyNow = PageKey();
        const bool pageChanged = (keyNow != s_viewKey);
        s_viewKey = keyNow;

        if (frameNeeded || pageChanged) {
            g_pendingRender = true;
            Render();   // 立即出帧；若被 10ms 节流挡下，16ms 渲染定时器会凭 pending 补帧
        }
    } else {
        if (g_visible) {
            // 先把本次放映的改动落盘，再把撤销/重做历史清空：
            // 退出放映即视为提交，再次放映看到的旧批注是“已保存基线”，
            // 不会被上一场遗留的撤销动作（尤其清页动作）一次性带走。
            SaveIfDirty();
            g_ink.ClearHistory();
            StopReplay();
            UnregisterEditHotkeys();
            if (g_rwnd && IsWindowVisible(g_rwnd)) {
                KillTimer(g_rwnd, 1);
                ShowWindow(g_rwnd, SW_HIDE);
            }
            g_live.clear();
            ShowWindow(g_hwnd, SW_HIDE);
            g_visible = false;
            s_viewKey = 0;
            LogLine(L"[win] 退出放映，浮层隐藏");
        }
    }
}

// ---------------------------------------------------------------- 工具条动作

// 撤销/重做当前页：会改动已落盘内容，立即保存；若正在回放先停下，避免画面与数据错位
static void ApplyUndoRedo(bool undo)
{
    const long long key = PageKey();
    // 页码/SlideID 尚未稳定（key=0）时不向未知页写撤销，避免误建/误清第 0 页
    if (key == 0) return;
    const bool changed = undo ? g_ink.Undo(key) : g_ink.Redo(key);
    if (!changed) return;

    if (g_replay.active) StopReplay();
    g_live.clear();
    g_dirty = true;
    SaveIfDirty();
    LogLine(undo ? L"[edit] 撤销一步" : L"[edit] 重做一步");
}

static void OnToolbar(int id)
{
    LogF(L"[ui] 工具条 id=%d", id);

    if (id == ID_PEN) {
        SetPenEnabled(!g_penEnabled);
    } else if (id >= ID_COLOR0 && id < ID_COLOR0 + 6) {
        g_colorIdx = id - ID_COLOR0;
    } else if (id == ID_MODE) {
        g_penModeIdx = (g_penModeIdx + 1) % 2;
    } else if (id == ID_UNDO || id == ID_REDO) {
        ApplyUndoRedo(id == ID_UNDO);
    } else if (id == ID_CLEAR) {
        // 只清当前页，其他页不动；清页整批进撤销栈，可一键恢复
        if (g_rwnd && IsWindowVisible(g_rwnd)) HideReplayWindow();
        g_ink.Clear(PageKey());
        g_live.clear();
        StopReplay();
        g_dirty = true;
        SaveIfDirty();
        LogLine(L"[ink] 清页（可撤销）");
    } else if (id == ID_EXIT) {
        DestroyWindow(g_hwnd);
    }
}

// ---------------------------------------------------------------- 会话录制与关键帧

static void StartSession(const std::wstring& presRaw, double now)
{
    const auto& st = g_probe.State();
    const std::wstring id = sess::NewSessionId();

    int w = st.screenRect.right - st.screenRect.left;
    int h = st.screenRect.bottom - st.screenRect.top;
    if (w <= 0 || h <= 0) {
        w = GetSystemMetrics(SM_CXSCREEN);
        h = GetSystemMetrics(SM_CYSCREEN);
    }

    // probe 的 presName 优先取 FullName（完整路径）；展示名只留词干，完整路径单独留档
    const std::wstring stem = store::StemOf(presRaw);
    std::wstring full;
    if (presRaw.find(L'\\') != std::wstring::npos ||
        presRaw.find(L'/') != std::wstring::npos ||
        presRaw.find(L':') != std::wstring::npos)
        full = presRaw;

    g_sessionDir = store::SessionDir(presRaw, id);
    g_rec.Start(id, stem.empty() ? L"未命名文稿" : stem, full, w, h, now);

    g_settlePending = true;
    g_settleAtMs = now + 500.0;    // 进放映后等首页渲染稳定再拍第一张
    g_lastFrameMs = now;
    LogLine(L"[session] 开始录制会话 " + g_sessionDir);
}

static void FinishSession(double now)
{
    if (!g_rec.active()) { g_sessionDir.clear(); return; }
    const std::wstring dir = g_sessionDir;
    const bool ok = g_rec.Finish(dir, now);
    LogLine(ok ? (L"[session] 已保存 " + dir) : (L"[session] 保存失败 " + dir));
    g_sessionDir.clear();
    g_settlePending = false;
}

// 抓一张当前放映画面并作为关键帧挂到时间轴。
// PrintWindow 拍的是 PPT 自己的窗口（不含浮层）；失败时短暂隐藏浮层走屏幕 DC 兜底。
static void DoCapture(double now)
{
    const auto& st = g_probe.State();
    if (!st.inShow || g_sessionDir.empty()) return;

    RECT rc = st.screenRect;
    if (rc.right <= rc.left || rc.bottom <= rc.top)
        rc = { 0, 0, GetSystemMetrics(SM_CXSCREEN), GetSystemMetrics(SM_CYSCREEN) };

    const int idx = g_rec.AllocFrameIndex();
    wchar_t name[40];
    // 高清关键帧：原始分辨率 PNG，课堂投影上的小字也不发虚
    swprintf_s(name, L"\\frames\\f%06d.png", idx);
    const std::wstring path = g_sessionDir + name;

    bool ok = cap::CaptureWindow(st.screenHwnd, rc, path, 0);
    if (!ok) {
        const bool ovVis = g_visible && g_hwnd && IsWindowVisible(g_hwnd);
        const bool rwVis = g_rwnd && IsWindowVisible(g_rwnd);
        if (ovVis) ShowWindow(g_hwnd, SW_HIDE);
        if (rwVis) ShowWindow(g_rwnd, SW_HIDE);
        Sleep(70);   // 等 DWM 把浮层隐藏后的画面合成出来
        ok = cap::CaptureScreen(rc, path, 0);
        if (ovVis) ShowWindow(g_hwnd, SW_SHOWNOACTIVATE);
        if (rwVis) ShowWindow(g_rwnd, SW_SHOWNOACTIVATE);
        LogLine(L"[session] PrintWindow 抓帧失败，改用屏幕兜底");
    }

    if (ok) {
        g_rec.AddFrame(st.page, static_cast<long long>(st.slideId), st.click, idx, now);
        g_lastFrameMs = now;
    } else {
        DeleteFileW(path.c_str());
        LogLine(L"[session] 关键帧抓取失败");
    }
}

// 每个探测节拍（250ms）末尾调用：管理会话生命周期、状态事件、防抖截图与定时兜底帧
static void SessionTick()
{
    const auto& st = g_probe.State();
    const double now = NowMs();

    if (st.inShow) {
        if (!g_sessPrevInShow) {
            g_sessPrevInShow = true;
            g_showSinceMs = now;
        }

        if (!g_rec.active()) {
            if (!st.presName.empty()) {
                StartSession(st.presName, now);
            } else if (now - g_showSinceMs > 2500.0) {
                // COM 一直挂不上也能录笔迹与屏幕：用占位文稿名建会话
                StartSession(L"未命名文稿", now);
            }
        }

        if (g_rec.active()) {
            const bool changed =
                g_rec.OnState(st.page, static_cast<long long>(st.slideId), st.click, now);
            if (changed) {
                // 动画本身有播放时长，等 650ms 让分步画面稳定；连续点击时不断推后（防抖）
                g_settlePending = true;
                g_settleAtMs = now + 650.0;
            }

            if (g_settlePending && now >= g_settleAtMs) {
                g_settlePending = false;
                DoCapture(now);
            } else if (!g_settlePending && now - g_lastFrameMs > 20000.0) {
                DoCapture(now);   // 自动动画 / 视频等不产生 click 变化时的兜底关键帧
            }
        }
    } else {
        if (g_rec.active()) FinishSession(now);
        g_sessPrevInShow = false;
        g_showSinceMs = 0.0;
        g_settlePending = false;
    }
}

// ---------------------------------------------------------------- 窗口

static LRESULT CALLBACK WndProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam)
{
    switch (msg) {

    case WM_POINTERDOWN: {
        if (!g_probe.State().inShow) return 0;

        POINT pt{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };   // 指针消息给的是屏幕坐标
        const int cx = pt.x - g_winX, cy = pt.y - g_winY;
        const UINT32 pid = GET_POINTERID_WPARAM(wParam);

        // 粗细滑块优先于普通按钮：触摸/笔也要能拖
        const int hit = HitToolbar(cx, cy);
        if (hit == ID_WIDTH_SLIDE) {
            SliderBegin(pid, cx);
            Render();
            return 0;
        }

        // 分段控件按落点左右决定档位
        if (hit == ID_MODE) { SetModeFromX(static_cast<float>(cx)); Render(); return 0; }

        // 工具条始终可用（回放中也要能清页、退出），只是回放中不许画
        if (hit) { OnToolbar(hit); Render(); return 0; }
        if (g_replay.active) return 0;

        POINTER_INPUT_TYPE t = PT_MOUSE;
        if (!GetPointerType(pid, &t)) return 0;

        Stroke* s = BeginStroke(pid, ModeFor(t, pid), static_cast<float>(cx), static_cast<float>(cy), 1.f);
        AppendHistory(pid, t, s);
        Render();
        return 0;
    }

    case WM_POINTERUPDATE: {
        if (!g_probe.State().inShow || g_replay.active) return 0;
        const UINT32 pid = GET_POINTERID_WPARAM(wParam);

        // 正在拖滑块：只更新数值，不产生笔迹
        if (SliderActive(pid)) {
            POINT pt{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
            SliderMove(pid, pt.x - g_winX);
            Render();
            return 0;
        }

        auto it = g_live.find(pid);
        if (it == g_live.end()) return 0;
        POINTER_INPUT_TYPE t = PT_MOUSE;
        GetPointerType(pid, &t);
        AppendHistory(pid, t, &it->second);
        Render();
        return 0;
    }

    case WM_POINTERUP:
    case WM_POINTERCAPTURECHANGED: {
        const UINT32 pid = GET_POINTERID_WPARAM(wParam);

        // 滑块抬手：补最后一次位置再结束拖拽
        if (SliderActive(pid)) {
            if (msg == WM_POINTERUP) {
                POINT pt{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
                SliderMove(pid, pt.x - g_winX);
            }
            SliderEnd(pid);
            Render();
            return 0;
        }

        auto it = g_live.find(pid);
        if (it != g_live.end()) {
            // UP 消息本身也可能合并了最后几帧，先补进去再收尾，
            // 否则抬笔瞬间按完整点集重算，末端会和书写中的笔尖差一截
            if (msg == WM_POINTERUP) {
                POINTER_INPUT_TYPE t = PT_MOUSE;
                GetPointerType(pid, &t);
                AppendHistory(pid, t, &it->second);
            }
            EndStroke(pid);
            Render();
        }
        return 0;
    }

    // 鼠标走 WM_MOUSE（没开 EnableMouseInPointer），顺便当没有触控屏时的调试笔。
    // 触摸/笔会被系统兼容层提升出一套带 0xFF515700 签名的鼠标消息，必须丢掉，
    // 否则同一根手指会在 WM_POINTER 和 WM_LBUTTON 两条通道各建一笔。
    case WM_LBUTTONDOWN: {
        if ((GetMessageExtraInfo() & 0xFFFFFF00ULL) == 0xFF515700ULL) return 0;
        if (!g_probe.State().inShow) return 0;
        POINT pt{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
        const int hit = HitToolbar(pt.x, pt.y);
        if (hit == ID_WIDTH_SLIDE) {
            SliderBegin(0xFFFFFFFFu, pt.x);
            SetCapture(hwnd);
            Render();
            return 0;
        }
        if (hit == ID_MODE) { SetModeFromX(static_cast<float>(pt.x)); Render(); return 0; }
        if (hit) { OnToolbar(hit); Render(); return 0; }
        if (g_replay.active) return 0;

        Stroke* s = BeginStroke(0xFFFFFFFFu,
                                g_penModeIdx == 1 ? PenMode::Hard : PenMode::Pseudo,
                                static_cast<float>(pt.x), static_cast<float>(pt.y), 1.f);
        SetCapture(hwnd);
        Render();
        return 0;
    }

    case WM_MOUSEMOVE:
        if ((GetMessageExtraInfo() & 0xFFFFFF00ULL) == 0xFF515700ULL) break;
        if (SliderActive(0xFFFFFFFFu)) {
            POINT pt{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
            SliderMove(0xFFFFFFFFu, pt.x);
            Render();
            return 0;
        }
        if (!g_live.empty() && (wParam & MK_LBUTTON)) {
            auto it = g_live.find(0xFFFFFFFFu);
            if (it != g_live.end()) {
                POINT pt{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
                PushSample(it->second, static_cast<float>(pt.x), static_cast<float>(pt.y), 1.f);
                Render();
            }
            return 0;
        }
        break;

    case WM_LBUTTONUP:
        if ((GetMessageExtraInfo() & 0xFFFFFF00ULL) == 0xFF515700ULL) return 0;
        if (SliderActive(0xFFFFFFFFu)) {
            POINT pt{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
            SliderMove(0xFFFFFFFFu, pt.x);
            SliderEnd(0xFFFFFFFFu);
            ReleaseCapture();
            Render();
            return 0;
        }
        if (g_live.find(0xFFFFFFFFu) != g_live.end()) {
            // 抬笔坐标补进去，与 pointer 通道的 UP 补帧保持一致
            POINT pt{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
            PushSample(g_live[0xFFFFFFFFu], static_cast<float>(pt.x), static_cast<float>(pt.y), 1.f);
            EndStroke(0xFFFFFFFFu);
            ReleaseCapture();
            Render();
            return 0;
        }
        break;

    case WM_HOTKEY:
        switch (wParam) {
        case 1: DestroyWindow(hwnd); return 0;                                            // F12
        case 2: g_colorIdx = (g_colorIdx + 1) % 6; Render(); return 0;                    // F11
        case 3: {  // F10 在常用档位间循环；要连续微调就拖滑块
            float next = kWidths[0];
            for (float v : kWidths) if (v > g_widthPx + 0.01f) { next = v; break; }
            g_widthPx = next;
            Render();
            return 0;
        }
        case 4: g_penModeIdx = (g_penModeIdx + 1) % 2; Render(); return 0;                // F9
        case 5: SetPenEnabled(!g_penEnabled); Render(); return 0;                         // F8
        case 6: ToggleReplayWindow(); return 0;                                           // F7
        case 7: ApplyUndoRedo(true);  Render(); return 0;                                 // Ctrl+Z
        case 8: ApplyUndoRedo(false); Render(); return 0;                                 // Ctrl+Y
        case 9: ApplyUndoRedo(false); Render(); return 0;                                 // Ctrl+Shift+Z
        }
        break;

    case WM_TIMER:
        if (wParam == 1) {
            if (g_pendingRender) Render();   // 只在真有新内容时才重绘，空闲时不空转
        } else if (wParam == 2) {
            g_probe.Poll();

            // 一拿到演示文稿名就把这份文稿上次的笔迹载进来（每个文稿只载一次）
            const auto& st = g_probe.State();
            if (st.inShow && !st.presName.empty() && st.presName != g_loadedPres) {
                g_loadedPres = st.presName;
                g_inkPath = InkPathFor(st.presName);
                g_ink.ClearAll();
                g_live.clear();
                StopReplay();

                const bool fileExisted =
                    GetFileAttributesW(g_inkPath.c_str()) != INVALID_FILE_ATTRIBUTES;
                if (g_ink.Load(g_inkPath)) {
                    LogLine(L"[ink] 已载入 " + g_inkPath);
                } else if (fileExisted) {
                    // 文件存在却解析失败（旧格式/损坏/被占用）：先隔离备份，
                    // 绝不让随后空内存的第一次 Save 直接覆盖用户的历史笔记。
                    const std::wstring bak =
                        g_inkPath + L".corrupt-" + sess::NewSessionId() + L".ink";
                    if (MoveFileExW(g_inkPath.c_str(), bak.c_str(), MOVEFILE_COPY_ALLOWED))
                        LogLine(L"[ink] 历史笔记无法解析，已备份为 " + bak);
                    else
                        LogLine(L"[ink] 历史笔记无法解析且备份失败 " + g_inkPath);
                } else {
                    LogLine(L"[ink] 暂无历史笔记，将新建 " + g_inkPath);
                }
                g_dirty = false;
            }

            SyncOverlayToShow();
            SessionTick();
        }
        return 0;

    case WM_DISPLAYCHANGE:
        LogLine(L"[win] WM_DISPLAYCHANGE");
        SyncOverlayToShow();
        return 0;

    case WM_DESTROY:
        KillTimer(hwnd, 1);
        KillTimer(hwnd, 2);
        for (int i = 1; i <= 9; ++i) UnregisterHotKey(hwnd, i);
        if (g_rec.active()) FinishSession(NowMs());   // 放映中直接退出也要落会话
        SaveIfDirty();
        LogLine(L"[win] 退出");
        PostQuitMessage(0);
        return 0;
    }

    return DefWindowProcW(hwnd, msg, wParam, lParam);
}

int APIENTRY wWinMain(HINSTANCE hInst, HINSTANCE, LPWSTR, int)
{
    g_hInst = hInst;

    wchar_t exe[MAX_PATH] = {};
    GetModuleFileNameW(nullptr, exe, MAX_PATH);
    std::wstring p = exe;
    const size_t pos = p.find_last_of(L'\\');
    g_logPath = (pos == std::wstring::npos ? p : p.substr(0, pos)) + L"\\playback.log";

    // 每次启动覆盖上一次的日志
    FILE* f = nullptr;
    if (_wfopen_s(&f, g_logPath.c_str(), L"w, ccs=UTF-8") == 0 && f) fclose(f);
    LogLine(L"===== PPT 批注 MVP 启动 =====");

    // 单实例：两个浮层叠在一起会把同一笔重画两遍，还会抢同一份落盘文件
    HANDLE hMutex = CreateMutexW(nullptr, TRUE, L"Local\\PlaybackOverlay_singleton");
    if (hMutex && GetLastError() == ERROR_ALREADY_EXISTS) {
        LogLine(L"[win] 已有实例在运行，本次退出");
        return 0;
    }

    SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
    CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);

    g_tick0 = static_cast<double>(GetTickCount64());

    // 笔记便携化：确保 <exe目录>\notes，并把旧 %LOCALAPPDATA% 里的笔记无损迁入
    store::NotesDir();
    store::MigrateOldNotes();

    WNDCLASSEXW wc{};
    wc.cbSize = sizeof(wc);
    wc.style = CS_HREDRAW | CS_VREDRAW;
    wc.lpfnWndProc = WndProc;
    wc.hInstance = hInst;
    wc.hCursor = LoadCursorW(nullptr, IDC_ARROW);
    wc.lpszClassName = L"PlaybackOverlay";
    if (!RegisterClassExW(&wc)) {
        LogLine(L"[win] RegisterClassEx 失败");
        return 1;
    }

    g_w = static_cast<UINT>(GetSystemMetrics(SM_CXSCREEN));
    g_h = static_cast<UINT>(GetSystemMetrics(SM_CYSCREEN));

    // NOACTIVATE：不抢焦点，放映中键盘仍归 PowerPoint
    // NOREDIRECTIONBITMAP：不要 GDI 重定向表面，画面全部走合成交换链
    g_hwnd = CreateWindowExW(
        WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_NOREDIRECTIONBITMAP,
        wc.lpszClassName, L"playback", WS_POPUP,
        0, 0, static_cast<int>(g_w), static_cast<int>(g_h),
        nullptr, nullptr, hInst, nullptr);
    if (!g_hwnd) {
        LogLine(L"[win] CreateWindowEx 失败");
        return 1;
    }

    if (FAILED(InitGraphics())) {
        LogLine(L"[gfx] 图形初始化失败，退出");
        return 2;
    }

    InitReplayWindow(hInst);

    // 窗口平时隐藏，只在检测到放映时出现；热键注册在窗口上，所以隐藏时也有效
    RegisterHotKey(g_hwnd, 1, 0, VK_F12);
    RegisterHotKey(g_hwnd, 2, 0, VK_F11);
    RegisterHotKey(g_hwnd, 3, 0, VK_F10);
    RegisterHotKey(g_hwnd, 4, 0, VK_F9);
    RegisterHotKey(g_hwnd, 5, 0, VK_F8);
    RegisterHotKey(g_hwnd, 6, 0, VK_F7);

    SetTimer(g_hwnd, 2, 250, nullptr);   // 放映探测
    SetTimer(g_hwnd, 1, 16, nullptr);    // 渲染节拍（约 60fps）

    // 系统托盘常驻：右键“打开笔记目录 / 回放 / 退出”，双击打开回放选择器
    const bool trayOk = tray::Init(hInst, g_hwnd);
    LogLine(trayOk ? L"[tray] 托盘图标已注册" : L"[tray] 托盘图标注册失败");

    LogLine(L"[win] 就绪：等 PowerPoint 开始放映（F8 笔/穿透，F12 退出）");

    // 命令行直达回放：--picker 打开会话列表；--play <会话目录> 直接打开某节课
    {
        int argc = 0;
        LPWSTR* argv = CommandLineToArgvW(GetCommandLineW(), &argc);
        std::wstring playDir;
        bool wantPicker = false;
        if (argv) {
            for (int i = 1; i < argc; ++i) {
                if (_wcsicmp(argv[i], L"--picker") == 0) {
                    wantPicker = true;
                } else if (_wcsicmp(argv[i], L"--play") == 0 && i + 1 < argc) {
                    playDir = argv[++i];
                }
            }
            LocalFree(argv);
        }
        if (!playDir.empty()) player::OpenSession(hInst, playDir);
        else if (wantPicker)   player::OpenPicker(hInst);
    }

    MSG msg;
    while (GetMessageW(&msg, nullptr, 0, 0)) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }

    tray::Shutdown();
    CoUninitialize();
    return 0;
}
