// main.cpp —— PowerPoint 放映批注浮层
//
// 职责：
//   书写（触摸 / 笔 / 鼠标）· 换颜色 · 调粗细 · 软笔 / 硬笔 · 清页 · 撤销 / 重做
// 课后回放统一走独立回放窗口（托盘「回放」/ --play），批注浮层内不再放迷你回放。
// 不做：图形识别、荧光笔、激光笔、白板、导出、录音、WPS 兼容。
//
// 结构：探测 PowerPoint 放映窗口（screenClass）+ 自绘的透明置顶浮层（DirectComposition）。
// 不写加载项、不注入 DLL；放映状态只经公开 COM 接口读取，仅在书写未抬笔时用
// WH_KEYBOARD_LL/WH_MOUSE_LL 低级钩子临时拦截翻页输入。
//
// 热键：F8 笔 / 穿透  F9 软笔 / 硬笔  F10 粗细  F11 颜色  F12 退出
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
#include <wincodec.h>

#include <wrl/client.h>

#include <algorithm>
#include <cstring>
#include <cmath>
#include <cstdarg>
#include <cstdio>
#include <functional>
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
#include "slidepick.h"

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
#pragma comment(lib, "windowscodecs.lib")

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
// 选择（指针）模式下主画布窗整窗穿透给 PowerPoint；工具条/两角箭头/面板改由这个独立的
// 透明“区域输入窗”承接。它与主浮层同线程、同矩形、属主为主浮层，客户区坐标一一对应。
static HWND g_chromeHwnd = nullptr;
static bool g_chromeTracking = false;   // shim 是否已注册 WM_MOUSELEAVE 跟踪
static long long g_shimRgnKey = 0;      // 上次构建窗口区域时的尺寸/面板指纹，避免每帧重建
static HHOOK g_kbHook = nullptr;      // 书写中拦截翻页键（WH_KEYBOARD_LL）
static HHOOK g_mouseHook = nullptr;   // 书写中拦截滚轮/侧键翻页（WH_MOUSE_LL）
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
static ComPtr<IWICImagingFactory>   g_wic;     // 加载 icons\*.png

static InkBook                                  g_ink;    // 已抬笔的笔迹，按页存
static std::unordered_map<UINT32, Stroke>       g_live;   // 正在写的笔，一个指针一条，抬笔后并入页面

// 面板（笔/橡皮设置）打开时在画布按下：先“武装”一笔而不立即落墨。
// 纯点击抬起 = 仅收起面板、不留墨点；一旦移动超过阈值，就在最初按下的位置起笔，
// 避免“第一次按下拖动被当成点空白收面板整段吞掉，必须再点一下才能擦/写”。
static bool   g_arm = false;
static UINT32 g_armPid = 0;
static float  g_armX = 0.f, g_armY = 0.f, g_armPressure = 1.f;
static const float kArmSlopPx = 5.f;
static PptProbe                                 g_probe;
static double                                   g_tick0 = 0;   // 会话零点，笔迹时间戳都以它为准

static bool   g_visible = false;
static bool   g_penEnabled = true;     // 笔模式：吃指针输入；关掉 = 全部透传给 PowerPoint
static int    g_colorIdx = 0;
static float  g_widthPx = 20.f;        // 笔画主体宽度（滑块值），鸿合对照约 24~28
static const float kWidthMin = 4.f, kWidthMax = 56.f;
static int    g_penModeIdx = 0;        // 0 软笔（默认）/ 1 硬笔
static bool   g_eraserTool = false;    // 当前工具=橡皮擦（局部擦除），与笔/穿透互斥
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

    // WIC：运行时解码 icons 目录里的 PNG 工具图标；失败不致命，按钮仍有文字
    const HRESULT hrWic = CoCreateInstance(CLSID_WICImagingFactory, nullptr,
                                           CLSCTX_INPROC_SERVER, IID_PPV_ARGS(&g_wic));
    if (FAILED(hrWic)) LogF(L"[gfx] WIC 工厂创建失败 0x%08X", static_cast<unsigned>(hrWic));

    LogLine(L"[gfx] DirectComposition + D2D 初始化完成");
    return S_OK;
}

// ---------------------------------------------------------------- 工具条

struct TBtn { int id; D2D1_RECT_F r; };

// 统一命中表：中间主控制条 + 左下/右下翻页 + 顶部页码芯片 + 弹出面板，每帧 LayoutChrome 重建
static std::vector<TBtn> g_chrome;

static D2D1_RECT_F g_barBg{};
// 左右两角各一个 ‹ › 翻页胶囊；每个胶囊含上一页/下一页两个命中矩形（共 4 个）
static D2D1_RECT_F g_navBg[2]{};
static D2D1_RECT_F g_navBtn[4]{};   // 0=左‹ 1=左› 2=右‹ 3=右›
static D2D1_RECT_F g_penPanelRc{}, g_erasePanelRc{};
static D2D1_RECT_F g_penTypeRc[2]{};   // 0=软笔 1=硬笔
static D2D1_RECT_F g_colorRc[6]{};
static D2D1_RECT_F g_erModeRc{}, g_erClearRc{}, g_erSizeRc[3]{};
static D2D1_RECT_F g_sliderTrack{};    // 软笔粗细视觉轨道，左右端用于数值映射

// 弹出面板：0 关闭，1 软笔面板，2 橡皮面板
static int g_panel = 0;

// 幻灯片缩略图预览窗是否打开（主条页码按钮的高亮态）
static bool g_slidePickOpen = false;
// 首次导出缩略图要同步跑几秒，COM 等待期间仍会派发消息，用它挡住重入
static bool g_slideExporting = false;

// 橡皮细/中/粗三档直径（物理 px），默认中档
static const float kEraseWidth[3] = { 14.f, 30.f, 52.f };
static const wchar_t* const kEraseName[3] = { L"细", L"中", L"粗" };
static int g_eraseSizeIdx = 1;

// 指针悬停位置（橡皮圆形尺寸环跟随用，客户区坐标）
static bool  g_hover = false;
static float g_hx = 0.f, g_hy = 0.f;

static const int ID_PEN = 1;
static const int ID_COLOR0 = 10;        // 10..15 六个色点
static const int ID_WIDTH_SLIDE = 21;   // 粗细滑块（整块高命中区）
static const int ID_CLEAR = 40;
static const int ID_UNDO = 42;
static const int ID_REDO = 43;
static const int ID_ERASER = 44;
static const int ID_EXIT = 50;          // 退出 PowerPoint 全屏放映（不是退出进程）
static const int ID_PAGE = 70;          // 主控制条内页码按钮：打开每页缩略图预览
static const int ID_SELECT = 51;        // 选择/指针：穿透给 PPT，不书写
static const int ID_MENU = 52;          // 菜单（与托盘右键同一组动作）
static const int ID_PREV = 53;          // 两角胶囊里的“上一页”（左右各一个）
static const int ID_NEXT = 54;          // 两角胶囊里的“下一页”（左右各一个）
static const int ID_PEN_HARD = 110;
static const int ID_PEN_SOFT = 111;
static const int ID_ERASE_MODE = 120;
static const int ID_ERASE_SIZE0 = 130;  // 130..132 = 细/中/粗
static const int ID_PANEL_BG = 150;     // 面板空白区：吞掉点击，避免误起笔

// 中间主控制条从左到右的按钮（漫游/手掌按用户要求不做；页码在恢复与退出之间）
static const int kBarIds[] = {
    ID_MENU, ID_SELECT, ID_PEN, ID_ERASER, ID_UNDO, ID_REDO, ID_PAGE, ID_EXIT
};

static D2D1_RECT_F BtnRect(int id)
{
    for (const auto& b : g_chrome)
        if (b.id == id) return b.r;
    return D2D1::RectF(0, 0, 0, 0);
}

// 每帧（以及每次命中前）重建所有控件矩形。全部用物理像素，D2D 固定 96DPI。
static void LayoutChrome()
{
    g_chrome.clear();
    g_sliderTrack = D2D1::RectF(0, 0, 0, 0);
    g_barBg = D2D1::RectF(0, 0, 0, 0);
    for (auto& r : g_navBg)  r = D2D1::RectF(0, 0, 0, 0);
    for (auto& r : g_navBtn) r = D2D1::RectF(0, 0, 0, 0);
    g_penPanelRc = g_erasePanelRc = D2D1::RectF(0, 0, 0, 0);
    g_erModeRc = g_erClearRc = D2D1::RectF(0, 0, 0, 0);
    for (auto& r : g_penTypeRc) r = D2D1::RectF(0, 0, 0, 0);
    for (auto& r : g_colorRc)   r = D2D1::RectF(0, 0, 0, 0);
    for (auto& r : g_erSizeRc)  r = D2D1::RectF(0, 0, 0, 0);

    if (!g_probe.State().inShow) return;

    const float W = static_cast<float>(g_w);
    const float H = static_cast<float>(g_h);

    // ---- 中间主控制条：图标 + 文字竖排，贴屏幕底边居中 ----
    const float BAR_H = 66.f, BTN_W = 64.f, PAD_X = 10.f;
    const int n = static_cast<int>(_countof(kBarIds));
    const float barW = PAD_X * 2.f + BTN_W * n;
    const float barX = (W - barW) * 0.5f;
    const float barY = H - BAR_H - 12.f;
    g_barBg = D2D1::RectF(barX, barY, barX + barW, barY + BAR_H);
    for (int i = 0; i < n; ++i) {
        const float x = barX + PAD_X + i * BTN_W;
        g_chrome.push_back({ kBarIds[i], D2D1::RectF(x, barY, x + BTN_W, barY + BAR_H) });
    }

    // ---- 左下角、右下角各一个 ‹ › 翻页胶囊（两侧都是完整的上一页+下一页）----
    // 胶囊只放纯箭头、不显示页码；页码统一收进中间主控制条。
    const float NW = 98.f, NH = 46.f;
    const float ny = barY + (BAR_H - NH) * 0.5f;
    const float navX[2] = { 24.f, W - 24.f - NW };
    for (int c = 0; c < 2; ++c) {
        const float x0 = navX[c];
        g_navBg[c] = D2D1::RectF(x0, ny, x0 + NW, ny + NH);
        const float half = NW * 0.5f;
        g_navBtn[c * 2 + 0] = D2D1::RectF(x0, ny, x0 + half, ny + NH);
        g_navBtn[c * 2 + 1] = D2D1::RectF(x0 + half, ny, x0 + NW, ny + NH);
        // 左右两侧用相同 ID，OnToolbar 只按动作处理；重复矩形由反序命中表统一扫描
        g_chrome.push_back({ ID_PREV, g_navBtn[c * 2 + 0] });
        g_chrome.push_back({ ID_NEXT, g_navBtn[c * 2 + 1] });
    }

    // ---- 软笔弹出面板（锚到“软笔”按钮上方，整体夹在屏幕内）----
    if (g_panel == 1) {
        const float PW2 = 624.f, PH2 = 178.f;
        const float anchorCx = (BtnRect(ID_PEN).left + BtnRect(ID_PEN).right) * 0.5f;
        const float x = std::clamp(anchorCx - PW2 * 0.5f, 12.f, std::max(12.f, W - PW2 - 12.f));
        const float bottom = barY - 10.f;
        const float top = bottom - PH2;
        g_penPanelRc = D2D1::RectF(x, top, x + PW2, bottom);
        g_chrome.push_back({ ID_PANEL_BG, g_penPanelRc });   // 先压背景，子项后压以便反序命中

        // 左列：软笔 / 硬笔 两张卡片（g_penModeIdx：0 软笔，1 硬笔）
        g_penTypeRc[0] = D2D1::RectF(x + 16.f, top + 20.f, x + 112.f, top + 82.f);
        g_penTypeRc[1] = D2D1::RectF(x + 16.f, top + 92.f, x + 112.f, top + 154.f);
        g_chrome.push_back({ ID_PEN_SOFT, g_penTypeRc[0] });
        g_chrome.push_back({ ID_PEN_HARD, g_penTypeRc[1] });

        // 右侧：六个色块
        const float cyColor = top + 48.f;
        for (int i = 0; i < 6; ++i) {
            const float cx = x + 170.f + i * 66.f;
            g_colorRc[i] = D2D1::RectF(cx - 22.f, cyColor - 22.f, cx + 22.f, cyColor + 22.f);
            g_chrome.push_back({ ID_COLOR0 + i, g_colorRc[i] });
        }

        // 底部：粗细滑杆（视觉轨道 g_sliderTrack；命中区加高到 ±18）
        const float cySlide = top + 124.f;
        g_sliderTrack = D2D1::RectF(x + 214.f, cySlide - 3.f, x + PW2 - 44.f, cySlide + 3.f);
        g_chrome.push_back({ ID_WIDTH_SLIDE,
            D2D1::RectF(g_sliderTrack.left, cySlide - 18.f, g_sliderTrack.right, cySlide + 18.f) });
    }

    // ---- 橡皮弹出面板：橡皮 / 清除笔迹 + 细中粗三档 ----
    if (g_panel == 2) {
        const float EW = 408.f, EH = 206.f;
        const float anchorCx = (BtnRect(ID_ERASER).left + BtnRect(ID_ERASER).right) * 0.5f;
        const float x = std::clamp(anchorCx - EW * 0.5f, 12.f, std::max(12.f, W - EW - 12.f));
        const float bottom = barY - 10.f;
        const float top = bottom - EH;
        g_erasePanelRc = D2D1::RectF(x, top, x + EW, bottom);
        g_chrome.push_back({ ID_PANEL_BG, g_erasePanelRc });

        const float tileW = (EW - 16.f * 3.f) / 2.f;   // 180
        g_erModeRc  = D2D1::RectF(x + 16.f, top + 16.f, x + 16.f + tileW, top + 92.f);
        g_erClearRc = D2D1::RectF(x + 32.f + tileW, top + 16.f,
                                  x + 32.f + tileW * 2.f, top + 92.f);
        g_chrome.push_back({ ID_ERASE_MODE, g_erModeRc });
        g_chrome.push_back({ ID_CLEAR, g_erClearRc });

        const float cellW = 112.f;
        const float rowW = cellW * 3.f;
        const float sx = x + (EW - rowW) * 0.5f;
        for (int i = 0; i < 3; ++i) {
            g_erSizeRc[i] = D2D1::RectF(sx + i * cellW, top + 104.f,
                                        sx + (i + 1) * cellW, top + 194.f);
            g_chrome.push_back({ ID_ERASE_SIZE0 + i, g_erSizeRc[i] });
        }
    }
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

// 反序扫描：弹出面板的子控件在背景之后压入，命中时子项优先；各区域互不重叠
static int HitChrome(int cx, int cy)
{
    const float fx = static_cast<float>(cx), fy = static_cast<float>(cy);
    for (auto it = g_chrome.rbegin(); it != g_chrome.rend(); ++it) {
        const D2D1_RECT_F& r = it->r;
        if (fx >= r.left && fx <= r.right && fy >= r.top && fy <= r.bottom)
            return it->id;
    }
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

static const D2D1_COLOR_F kAccent{ 0.10f, 0.78f, 0.38f, 1.f };   // 与图标 _DOWN 选中绿一致
static const D2D1_COLOR_F kBarBg{ 0.075f, 0.078f, 0.09f, 0.92f };

// ================= 图标资源（icons\*.png；普通态灰，_DOWN 为绿色选中态）=================

enum IcoId {
    ICO_SELECT = 0, ICO_SELECT_ON,
    ICO_BRUSH, ICO_BRUSH_ON,
    ICO_PENCIL, ICO_PENCIL_ON,
    ICO_UNDO, ICO_UNDO_ON,
    ICO_REDO, ICO_REDO_ON,
    ICO_FLASH, ICO_FLASH_ON,
    ICO__N
};

static const wchar_t* const kIcoFile[ICO__N] = {
    L"ID_ITEM_STROKE_SELECT.png",      L"ID_ITEM_STROKE_SELECT_DOWN.png",
    L"ID_ITEM_STROKE_BRUSH.png",       L"ID_ITEM_STROKE_BRUSH_DOWN.png",
    L"ID_ITEM_STROKE_SMOOTH.png",      L"ID_ITEM_STROKE_SMOOTH_DOWN.png",
    L"ID_HH_EDIT_UNDO.png",            L"ID_HH_EDIT_UNDO_DOWN.png",
    L"ID_HH_EDIT_REDO1.png",           L"ID_HH_EDIT_REDO1_DOWN.png",
    L"IDR_MEDIA_FLASH_NOR.png",        L"IDR_MEDIA_FLASH_NOR_HOVER.png"
};

static ComPtr<ID2D1Bitmap> g_icoBmp[ICO__N];
static bool g_icoTried[ICO__N] = {};

static std::wstring IconPath(const wchar_t* file)
{
    const std::wstring dir = store::ExeDir();
    std::wstring a = dir + L"\\icons\\" + file;
    if (GetFileAttributesW(a.c_str()) != INVALID_FILE_ATTRIBUTES) return a;
    // 开发布局：exe 在 build 子目录，图标在上级项目根的 icons 目录
    std::wstring b = dir + L"\\..\\icons\\" + file;
    if (GetFileAttributesW(b.c_str()) != INVALID_FILE_ATTRIBUTES) return b;
    return a;
}

static ID2D1Bitmap* GetIcon(int id)
{
    if (id < 0 || id >= ICO__N || !g_wic || !g_dc) return nullptr;
    if (g_icoTried[id]) return g_icoBmp[id].Get();
    g_icoTried[id] = true;

    const std::wstring path = IconPath(kIcoFile[id]);
    ComPtr<IWICBitmapDecoder> dec;
    HRESULT hr = g_wic->CreateDecoderFromFilename(path.c_str(), nullptr, GENERIC_READ,
                                                  WICDecodeMetadataCacheOnLoad, &dec);
    if (FAILED(hr)) {
        LogF(L"[icon] 打开失败 %s 0x%08X", kIcoFile[id], static_cast<unsigned>(hr));
        return nullptr;
    }
    ComPtr<IWICBitmapFrameDecode> frame;
    if (FAILED(dec->GetFrame(0, &frame))) return nullptr;

    ComPtr<IWICFormatConverter> conv;
    if (FAILED(g_wic->CreateFormatConverter(&conv))) return nullptr;
    hr = conv->Initialize(frame.Get(), GUID_WICPixelFormat32bppPBGRA,
                          WICBitmapDitherTypeNone, nullptr, 0.0,
                          WICBitmapPaletteTypeMedianCut);
    if (FAILED(hr)) return nullptr;

    hr = g_dc->CreateBitmapFromWicBitmap(conv.Get(), nullptr, &g_icoBmp[id]);
    if (FAILED(hr)) {
        LogF(L"[icon] 建位图失败 %s 0x%08X", kIcoFile[id], static_cast<unsigned>(hr));
        return nullptr;
    }
    return g_icoBmp[id].Get();
}

static void DrawIcon(int id, const D2D1_RECT_F& dst, float alpha = 1.f)
{
    ID2D1Bitmap* bmp = GetIcon(id);
    if (!bmp) return;
    g_dc->DrawBitmap(bmp, dst, alpha,
                     D2D1_INTERPOLATION_MODE_HIGH_QUALITY_CUBIC, nullptr);
}

// ================= 资源包里没有的图标，用 D2D 矢量补（菜单/橡皮/退出/垃圾桶）=================

static void GlyphMenu(const D2D1_RECT_F& r, D2D1_COLOR_F c)
{
    const float cx = (r.left + r.right) * 0.5f, cy = (r.top + r.bottom) * 0.5f;
    g_brush->SetColor(c);
    for (int i = -1; i <= 1; ++i) {
        const float y = cy + i * 7.f;
        g_dc->FillRoundedRectangle(
            D2D1::RoundedRect(D2D1::RectF(cx - 12, y - 1.6f, cx + 12, y + 1.6f), 1.6f, 1.6f),
            g_brush.Get());
    }
}

static void GlyphEraser(const D2D1_RECT_F& r, D2D1_COLOR_F c)
{
    const float cx = (r.left + r.right) * 0.5f, cy = (r.top + r.bottom) * 0.5f;
    D2D1::Matrix3x2F old;
    g_dc->GetTransform(&old);
    g_dc->SetTransform(D2D1::Matrix3x2F::Rotation(-28.f, D2D1::Point2F(cx, cy)) * old);
    g_brush->SetColor(c);
    g_dc->FillRoundedRectangle(
        D2D1::RoundedRect(D2D1::RectF(cx - 14, cy - 9, cx + 14, cy + 9), 4.f, 4.f),
        g_brush.Get());
    g_brush->SetColor(D2D1::ColorF(0, 0, 0, 0.25f));
    g_dc->FillRectangle(D2D1::RectF(cx - 14, cy + 1, cx + 14, cy + 4), g_brush.Get());
    g_dc->SetTransform(old);
}

static void GlyphExit(const D2D1_RECT_F& r, D2D1_COLOR_F c)
{
    const float cx = (r.left + r.right) * 0.5f, cy = (r.top + r.bottom) * 0.5f;
    g_brush->SetColor(c);
    g_dc->DrawRoundedRectangle(
        D2D1::RoundedRect(D2D1::RectF(cx - 13, cy - 12, cx + 3, cy + 12), 3.f, 3.f),
        g_brush.Get(), 2.f);
    g_dc->DrawLine(D2D1::Point2F(cx - 3, cy), D2D1::Point2F(cx + 13, cy), g_brush.Get(), 2.2f);
    g_dc->DrawLine(D2D1::Point2F(cx + 7, cy - 6), D2D1::Point2F(cx + 13, cy), g_brush.Get(), 2.2f);
    g_dc->DrawLine(D2D1::Point2F(cx + 7, cy + 6), D2D1::Point2F(cx + 13, cy), g_brush.Get(), 2.2f);
}

static void GlyphTrash(const D2D1_RECT_F& r, D2D1_COLOR_F c)
{
    const float cx = (r.left + r.right) * 0.5f, cy = (r.top + r.bottom) * 0.5f;
    g_brush->SetColor(c);
    g_dc->DrawLine(D2D1::Point2F(cx - 11, cy - 7), D2D1::Point2F(cx + 11, cy - 7), g_brush.Get(), 2.2f);
    g_dc->DrawLine(D2D1::Point2F(cx - 4, cy - 11), D2D1::Point2F(cx + 4, cy - 11), g_brush.Get(), 2.2f);
    g_dc->DrawRoundedRectangle(
        D2D1::RoundedRect(D2D1::RectF(cx - 9, cy - 5, cx + 9, cy + 12), 2.5f, 2.5f),
        g_brush.Get(), 2.f);
    g_dc->DrawLine(D2D1::Point2F(cx - 3, cy - 1), D2D1::Point2F(cx - 3, cy + 8), g_brush.Get(), 1.8f);
    g_dc->DrawLine(D2D1::Point2F(cx + 3, cy - 1), D2D1::Point2F(cx + 3, cy + 8), g_brush.Get(), 1.8f);
}

// 翻页胶囊里的纯 V 形箭头：left=true 画 ‹，否则画 ›
static void GlyphChevron(const D2D1_RECT_F& r, bool left, D2D1_COLOR_F c)
{
    const float cx = (r.left + r.right) * 0.5f;
    const float cy = (r.top + r.bottom) * 0.5f;
    const float dx = 5.f;    // 尖端到两端的水平距离
    const float hy = 11.f;   // 箭头半高
    g_brush->SetColor(c);
    if (left) {
        g_dc->DrawLine(D2D1::Point2F(cx + dx, cy - hy),
                       D2D1::Point2F(cx - dx, cy), g_brush.Get(), 3.f);
        g_dc->DrawLine(D2D1::Point2F(cx - dx, cy),
                       D2D1::Point2F(cx + dx, cy + hy), g_brush.Get(), 3.f);
    } else {
        g_dc->DrawLine(D2D1::Point2F(cx - dx, cy - hy),
                       D2D1::Point2F(cx + dx, cy), g_brush.Get(), 3.f);
        g_dc->DrawLine(D2D1::Point2F(cx + dx, cy),
                       D2D1::Point2F(cx - dx, cy + hy), g_brush.Get(), 3.f);
    }
}

// 页码按钮上的“幻灯片网格/总览”图标：2×2 四个小圆角块
static void GlyphSlides(const D2D1_RECT_F& r, D2D1_COLOR_F c)
{
    const float cx = (r.left + r.right) * 0.5f;
    const float cy = (r.top + r.bottom) * 0.5f;
    const float s = 9.5f;    // 每块边长
    const float gap = 3.5f;
    const float step = s + gap;
    g_brush->SetColor(c);
    for (int iy = 0; iy < 2; ++iy) {
        for (int ix = 0; ix < 2; ++ix) {
            const float x0 = cx - step + ix * step + gap * 0.5f;
            const float y0 = cy - step + iy * step + gap * 0.5f;
            g_dc->FillRoundedRectangle(
                D2D1::RoundedRect(D2D1::RectF(x0, y0, x0 + s, y0 + s), 2.f, 2.f),
                g_brush.Get());
        }
    }
}

// ================= 中间主控制条 =================

static void DrawMainBar()
{
    FillRound(g_barBg, kBarBg, 14.f);

    const auto& pst = g_probe.State();
    wchar_t pageLabel[24]{};

    for (int id : kBarIds) {
        const D2D1_RECT_F r = BtnRect(id);
        const float cx = (r.left + r.right) * 0.5f;

        bool active = false, enabled = true;
        int ico = -1, icoOn = -1;
        const wchar_t* label = L"";
        D2D1_COLOR_F glyphColor = kInkWhite;

        switch (id) {
        case ID_MENU:   label = L"菜单"; break;
        case ID_SELECT: active = !g_penEnabled;
                        ico = ICO_SELECT; icoOn = ICO_SELECT_ON; label = L"选择"; break;
        case ID_PEN:    active = (g_penEnabled && !g_eraserTool);
                        ico = ICO_BRUSH; icoOn = ICO_BRUSH_ON; label = L"软笔"; break;
        case ID_ERASER: active = g_eraserTool; label = L"橡皮";
                        glyphColor = active ? kAccent : kInkWhite; break;
        case ID_UNDO:   enabled = g_ink.CanUndo(); ico = ICO_UNDO; label = L"撤销"; break;
        case ID_REDO:   enabled = g_ink.CanRedo(); ico = ICO_REDO; label = L"恢复"; break;
        case ID_PAGE:
            // 页码收进主条：图标是幻灯片网格，下面一行 “当前/总数”，点开是缩略图预览
            active = g_slidePickOpen;
            if (pst.slideCount > 0)
                swprintf_s(pageLabel, L"%d/%d", pst.page, pst.slideCount);
            else
                swprintf_s(pageLabel, L"%d", pst.page);
            label = pageLabel;
            break;
        case ID_EXIT:   label = L"退出"; break;
        }

        const D2D1_COLOR_F labelColor = !enabled ? kDim : (active ? kAccent : kInkWhite);
        if (active)
            FillRound(D2D1::RectF(r.left + 4, r.top + 4, r.right - 4, r.bottom - 4),
                      D2D1::ColorF(kAccent.r, kAccent.g, kAccent.b, 0.16f), 10.f);

        const float alpha = enabled ? 1.f : 0.35f;
        const D2D1_RECT_F ib = D2D1::RectF(cx - 15, r.top + 7, cx + 15, r.top + 37);

        if (id == ID_MENU)            GlyphMenu(ib, enabled ? kInkWhite : kDim);
        else if (id == ID_ERASER)      GlyphEraser(ib, glyphColor);
        else if (id == ID_EXIT)        GlyphExit(ib, enabled ? kInkWhite : kDim);
        else if (id == ID_PAGE)        GlyphSlides(ib, active ? kAccent : kInkWhite);
        else if (ico >= 0)             DrawIcon((active && icoOn >= 0) ? icoOn : ico, ib, alpha);

        TextIn(label, D2D1::RectF(r.left, r.top + 38, r.right, r.bottom - 2),
               labelColor, g_txtSm, -1.f);
    }
}

// ================= 左右两角的 ‹ › 翻页胶囊（纯箭头、无页码）=================

static void DrawNavClusters()
{
    for (int c = 0; c < 2; ++c) {
        const D2D1_RECT_F& bg = g_navBg[c];
        FillRound(bg, kBarBg, 23.f);

        // 左右两半之间的细分隔线
        const float midX = (bg.left + bg.right) * 0.5f;
        g_brush->SetColor(D2D1::ColorF(1.f, 1.f, 1.f, 0.14f));
        g_dc->DrawLine(D2D1::Point2F(midX, bg.top + 12.f),
                       D2D1::Point2F(midX, bg.bottom - 12.f),
                       g_brush.Get(), 1.4f);

        GlyphChevron(g_navBtn[c * 2 + 0], /*left=*/true, kInkWhite);
        GlyphChevron(g_navBtn[c * 2 + 1], /*left=*/false, kInkWhite);
    }
}

// ================= 软笔弹出面板（硬笔/软笔、六色、粗细）=================

static void DrawPenPanel()
{
    const D2D1_RECT_F P = g_penPanelRc;
    FillRound(P, kBarBg, 14.f);
    g_brush->SetColor(D2D1::ColorF(1, 1, 1, 0.12f));
    g_dc->DrawRoundedRectangle(D2D1::RoundedRect(P, 14.f, 14.f), g_brush.Get(), 1.f);

    // 软笔 / 硬笔 两张卡片（0 软笔，1 硬笔）
    for (int i = 0; i < 2; ++i) {
        const D2D1_RECT_F r = g_penTypeRc[i];
        const bool sel = (g_penModeIdx == i);
        FillRound(r, sel ? D2D1::ColorF(kAccent.r, kAccent.g, kAccent.b, 0.18f)
                         : D2D1::ColorF(1, 1, 1, 0.07f), 10.f);
        g_brush->SetColor(sel ? kAccent : D2D1::ColorF(1, 1, 1, 0.20f));
        g_dc->DrawRoundedRectangle(D2D1::RoundedRect(r, 10.f, 10.f), g_brush.Get(),
                                   sel ? 2.f : 1.f);

        const float cy = (r.top + r.bottom) * 0.5f;
        const D2D1_RECT_F ib = D2D1::RectF(r.left + 10, cy - 12, r.left + 34, cy + 12);
        if (i == 0) DrawIcon(sel ? ICO_BRUSH_ON : ICO_BRUSH, ib);
        else        DrawIcon(sel ? ICO_PENCIL_ON : ICO_PENCIL, ib);

        TextIn(i == 0 ? L"软笔" : L"硬笔",
               D2D1::RectF(r.left + 36, r.top, r.right - 2, r.bottom),
               sel ? kAccent : kInkWhite, g_txtSm, -1.f);
    }

    // 六个色块
    for (int i = 0; i < 6; ++i) {
        const D2D1_RECT_F r = g_colorRc[i];
        const float cx = (r.left + r.right) * 0.5f;
        const float cy = (r.top + r.bottom) * 0.5f;
        g_brush->SetColor(kColors[i]);
        g_dc->FillEllipse(D2D1::Ellipse(D2D1::Point2F(cx, cy), 18.f, 18.f), g_brush.Get());
        const bool sel = (i == g_colorIdx);
        g_brush->SetColor(sel ? kAccent : D2D1::ColorF(1, 1, 1, 0.25f));
        const float ringR = sel ? 21.f : 19.5f;
        g_dc->DrawEllipse(D2D1::Ellipse(D2D1::Point2F(cx, cy), ringR, ringR),
                          g_brush.Get(), sel ? 3.f : 1.2f);
    }

    // 粗细滑杆：绿色已选段 + 白色圆形拇指（拇指内显示数值，对照参考图）
    TextIn(L"粗细", D2D1::RectF(P.left + 150, P.top + 106, P.left + 212, P.top + 142),
           kDim, g_txtSm, -1.f);

    const float x0 = g_sliderTrack.left, x1 = g_sliderTrack.right;
    const float cy = (g_sliderTrack.top + g_sliderTrack.bottom) * 0.5f;
    const float tx = SliderXFromWidth(g_widthPx);

    FillRound(D2D1::RectF(x0, cy - 3, x1, cy + 3), D2D1::ColorF(1, 1, 1, 0.22f), 3.f);
    if (tx > x0 + 1.f)
        FillRound(D2D1::RectF(x0, cy - 3, tx, cy + 3), kAccent, 3.f);

    g_brush->SetColor(D2D1::ColorF(1, 1, 1, 1));
    g_dc->FillEllipse(D2D1::Ellipse(D2D1::Point2F(tx, cy), 15.f, 15.f), g_brush.Get());
    wchar_t wb[16];
    swprintf_s(wb, L"%d", static_cast<int>(g_widthPx + 0.5f));
    TextIn(wb, D2D1::RectF(tx - 15, cy - 15, tx + 15, cy + 15),
           D2D1::ColorF(0.12f, 0.12f, 0.14f, 1), g_txtSm, -1.f);
}

// ================= 橡皮弹出面板（橡皮 / 清除笔迹 + 细中粗）=================

static void DrawErasePanel()
{
    const D2D1_RECT_F P = g_erasePanelRc;
    FillRound(P, kBarBg, 14.f);
    g_brush->SetColor(D2D1::ColorF(1, 1, 1, 0.12f));
    g_dc->DrawRoundedRectangle(D2D1::RoundedRect(P, 14.f, 14.f), g_brush.Get(), 1.f);

    // “橡皮擦”模式卡
    {
        const D2D1_RECT_F r = g_erModeRc;
        const bool sel = g_eraserTool;
        FillRound(r, sel ? D2D1::ColorF(kAccent.r, kAccent.g, kAccent.b, 0.18f)
                         : D2D1::ColorF(1, 1, 1, 0.07f), 10.f);
        g_brush->SetColor(sel ? kAccent : D2D1::ColorF(1, 1, 1, 0.20f));
        g_dc->DrawRoundedRectangle(D2D1::RoundedRect(r, 10.f, 10.f), g_brush.Get(),
                                   sel ? 2.f : 1.f);
        const float cy = (r.top + r.bottom) * 0.5f;
        GlyphEraser(D2D1::RectF(r.left + 12, cy - 13, r.left + 40, cy + 13),
                    sel ? kAccent : kInkWhite);
        TextIn(L"橡皮擦", D2D1::RectF(r.left + 44, r.top, r.right - 6, r.bottom),
               sel ? kAccent : kInkWhite, g_txtSm, -1.f);
    }

    // “清除笔迹”动作卡（清当前页全部笔迹，可撤销）
    {
        const D2D1_RECT_F r = g_erClearRc;
        FillRound(r, D2D1::ColorF(1, 1, 1, 0.07f), 10.f);
        g_brush->SetColor(D2D1::ColorF(1, 1, 1, 0.20f));
        g_dc->DrawRoundedRectangle(D2D1::RoundedRect(r, 10.f, 10.f), g_brush.Get(), 1.f);
        const float cy = (r.top + r.bottom) * 0.5f;
        GlyphTrash(D2D1::RectF(r.left + 12, cy - 13, r.left + 40, cy + 13), kInkWhite);
        TextIn(L"清除笔迹", D2D1::RectF(r.left + 44, r.top, r.right - 6, r.bottom),
               kInkWhite, g_txtSm, -1.f);
    }

    // 细 / 中 / 粗 三档圆点
    for (int i = 0; i < 3; ++i) {
        const D2D1_RECT_F r = g_erSizeRc[i];
        const bool sel = (g_eraseSizeIdx == i);
        if (sel) {
            FillRound(r, D2D1::ColorF(kAccent.r, kAccent.g, kAccent.b, 0.14f), 10.f);
            g_brush->SetColor(kAccent);
            g_dc->DrawRoundedRectangle(D2D1::RoundedRect(r, 10.f, 10.f), g_brush.Get(), 2.f);
        }
        const float cx = (r.left + r.right) * 0.5f;
        const float cy = r.top + 34.f;
        g_brush->SetColor(D2D1::ColorF(1, 1, 1, 0.85f));
        g_dc->FillEllipse(D2D1::Ellipse(D2D1::Point2F(cx, cy),
                                       kEraseWidth[i] * 0.5f, kEraseWidth[i] * 0.5f),
                          g_brush.Get());
        TextIn(kEraseName[i], D2D1::RectF(r.left, r.bottom - 28, r.right, r.bottom - 4),
               sel ? kAccent : kDim, g_txtSm, -1.f);
    }
}

static void DrawChrome()
{
    if (g_chrome.empty()) return;
    DrawMainBar();
    DrawNavClusters();
    if (g_panel == 1) DrawPenPanel();
    else if (g_panel == 2) DrawErasePanel();
}

// 橡皮工具下跟随指针的圆形尺寸环（系统箭头仍保留，满足“批注时显示指针”）
static void DrawEraserCursor()
{
    if (!g_eraserTool || !g_penEnabled || g_panel != 0 || !g_hover) return;
    if (HitChrome(static_cast<int>(g_hx), static_cast<int>(g_hy)) != 0) return;

    const float r = kEraseWidth[g_eraseSizeIdx] * 0.5f;
    const D2D1_ELLIPSE e = D2D1::Ellipse(D2D1::Point2F(g_hx, g_hy), r, r);
    g_brush->SetColor(D2D1::ColorF(0, 0, 0, 0.45f));
    g_dc->DrawEllipse(e, g_brush.Get(), 3.f);
    g_brush->SetColor(D2D1::ColorF(1, 1, 1, 0.95f));
    g_dc->DrawEllipse(e, g_brush.Get(), 1.4f);
    g_brush->SetColor(D2D1::ColorF(1, 1, 1, 0.9f));
    g_dc->FillEllipse(D2D1::Ellipse(D2D1::Point2F(g_hx, g_hy), 1.8f, 1.8f), g_brush.Get());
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
    // 橡皮走独立的细/中/粗档位；画笔才用粗细滑杆值
    s.base = (mode == PenMode::Eraser) ? kEraseWidth[g_eraseSizeIdx] : g_widthPx;
    s.t0 = static_cast<float>(NowMs());
    s.tEnd = s.t0;
    s.pageKey = PageKey();   // 钉住起笔页：即便书写中途被外部翻页，抬笔也提交回这一页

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
        // 提交到“起笔时”的页，而不是抬笔瞬间的当前页，防止中途翻页把笔画记到别页
        const long long commitKey = (s.pageKey != 0) ? s.pageKey : PageKey();
        // 会话录制要在 move 进 InkBook 之前复制一份（Recorder 内部会换算会话时间）
        if (g_rec.active()) g_rec.AddStroke(s);
        g_ink.AddStroke(commitKey, std::move(s));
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

// 鼠标通道补点：UI 线程繁忙时 WM_MOUSEMOVE 会被系统合并，快速书写只剩稀疏两点、
// 曲线被拉成直线。GetMouseMovePointsEx 可取回系统保留的最近最多 64 个鼠标坐标。
// 以“本笔最后一个已记录点”为锚点，只追加它之后的新点；锚点丢失或调用失败就返回 false，
// 由调用方回退到只加当前点，绝不把按下前的悬停点等旧坐标混进笔画。
static bool AppendMouseHistory(HWND hwnd, Stroke& s, int clientX, int clientY)
{
    if (s.pts.empty()) return false;

    POINT cur{ clientX, clientY };
    if (!ClientToScreen(hwnd, &cur)) return false;

    MOUSEMOVEPOINT in{};
    in.x = cur.x & 0x0000FFFF;   // 多显示器负坐标按文档先掩成 16 位再传入
    in.y = cur.y & 0x0000FFFF;

    MOUSEMOVEPOINT buf[64]{};
    const int got = GetMouseMovePointsEx(sizeof(MOUSEMOVEPOINT), &in, buf, 64,
                                        GMMP_USE_DISPLAY_POINTS);
    if (got <= 0) return false;

    // 返回顺序在不同资料上表述不一，统一按时间戳升序（同时间再按坐标）排序后使用
    std::sort(buf, buf + got, [](const MOUSEMOVEPOINT& a, const MOUSEMOVEPOINT& b) {
        if (a.time != b.time) return a.time < b.time;
        if (a.x != b.x) return a.x < b.x;
        return a.y < b.y;
    });

    // 客户区 (0,0) 的屏幕原点；历史点是屏幕坐标，减掉它得到与 lParam 一致的客户坐标
    POINT origin{ 0, 0 };
    if (!ClientToScreen(hwnd, &origin)) return false;

    auto toClientX = [&](int v) -> float {
        if (v > 32767) v -= 65536;   // 多屏负坐标的符号扩展
        return static_cast<float>(v - origin.x);
    };
    auto toClientY = [&](int v) -> float {
        if (v > 32767) v -= 65536;
        return static_cast<float>(v - origin.y);
    };

    // 锚点 = 历史中最后一个与本笔末点重合（1.5px 容差）的位置；只接受它之后的点
    const Sample& tail = s.pts.back();
    int anchor = -1;
    for (int i = 0; i < got; ++i) {
        const float hx = toClientX(buf[i].x);
        const float hy = toClientY(buf[i].y);
        if (fabsf(hx - tail.x) <= 1.5f && fabsf(hy - tail.y) <= 1.5f) anchor = i;
    }
    if (anchor < 0) return false;   // 长笔画超出 64 点历史等：保守回退，避免插入旧点折返

    for (int i = anchor + 1; i < got; ++i)
        PushSample(s, toClientX(buf[i].x), toClientY(buf[i].y), 1.f);

    // 保证当前消息的 lParam 点一定进入（历史缺最后一点时也不丢），重复点由 PushSample 去重
    PushSample(s, static_cast<float>(clientX), static_cast<float>(clientY), 1.f);
    return true;
}

// 线宽与输入设备、书写速度都无关：只看用户选的软笔/硬笔。
// 一体机上那支笔的压力曲线各家不同，接进来只会退化成等宽线。
static PenMode ModeFor(POINTER_INPUT_TYPE, UINT32)
{
    if (g_eraserTool) return PenMode::Eraser;
    return g_penModeIdx == 1 ? PenMode::Hard : PenMode::Pseudo;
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
    // 橡皮擦不直接出色：由 DrawLiveInk 做几何布尔减，这里兜底跳过，避免被当成彩笔描出
    if (s.mode == PenMode::Eraser) return;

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

// ---------------------------------------------------------------- 橡皮擦
//
// 浮层背景是透明的（下面就是 PPT），不能用“画背景色”的方式擦。这里把橡皮擦轨迹
// 做成圆头宽走廊几何，再从被擦笔迹的填充轮廓里做布尔差（EXCLUDE），得到真正被挖空
// 的笔迹几何；橡皮擦本身不留颜色。几何方案在现有 ID2D1DeviceContext 上直接可用，
// 且不会擦穿到 PPT。

// 一笔普通笔迹的覆盖几何：多点用缓存轮廓，单点用与 DrawDot 同半径的圆几何
static ComPtr<ID2D1Geometry> PenCoverGeometry(Stroke& s)
{
    if (s.pts.size() == 1) {
        const float r = std::max(0.8f, s.base * 0.25f);   // 与 DrawDot 的半径保持一致
        ComPtr<ID2D1EllipseGeometry> e;
        if (SUCCEEDED(g_d2d->CreateEllipseGeometry(
                D2D1::Ellipse(D2D1::Point2F(s.pts[0].x, s.pts[0].y), r, r), &e)))
            return e;
        return nullptr;
    }

    const FhOptions opt = MakeInkOptions(s.base, s.mode == PenMode::Hard);
    if (s.geoDirty || !s.geo) {
        s.geo = BuildFreehand(g_d2d.Get(), s.pts.data(), s.pts.size(), opt);
        s.geoDirty = false;
    }
    return s.geo;
}

// 橡皮擦轨迹的加宽走廊（缓存进 Stroke.geo，和普通笔轮廓共用一个缓存位，类型不冲突）
static ID2D1Geometry* EraserCorridor(Stroke& s)
{
    if (s.geoDirty || !s.geo) {
        s.geo = BuildEraserGeometry(g_d2d.Get(), s.pts.data(), s.pts.size(), s.base);
        s.geoDirty = false;
    }
    return s.geo.Get();
}

static ComPtr<ID2D1Geometry> BoolGeom(ID2D1Geometry* a, ID2D1Geometry* b,
                                      D2D1_COMBINE_MODE mode)
{
    return CombineGeom(g_d2d.Get(), a, b, mode);
}

// 已提交笔迹“擦除后场景”的几何缓存。橡皮布尔很贵，而已提交笔迹只在新增/撤销/重做/清页/
// 切页/读档时才变；因此把“已提交橡皮对已提交笔”的 EXCLUDE 结果缓存，只在签名变化时重建。
// 拖动中的活动橡皮每帧只在该缓存上再减当前走廊，并用包围盒跳过根本不相交的笔。
static std::vector<ComPtr<ID2D1Geometry>> g_sceneVis;
static long long          g_scenePage = 0;
static size_t             g_sceneCount = static_cast<size_t>(-1);
static unsigned long long g_sceneHash = 0;

static unsigned int FloatBits(float f)
{
    unsigned int u = 0;
    std::memcpy(&u, &f, sizeof(u));
    return u;
}

// 笔迹集合的廉价内容签名：提交后的 Stroke 不可变，这里把类型/点数/线宽以及每个采样的
// 坐标与时间戳都混入（BuildFreehand 会按 t 算速度与收锋，t 也决定几何），读档换成同页数
// 的另一套笔迹、甚至跨课件 slideId 撞号都能识别。每帧 O(总点数) 的浮点读取，远便宜于布尔。
static unsigned long long SceneSignature(const std::vector<Stroke>& v, long long page)
{
    unsigned long long h = static_cast<unsigned long long>(page) * 1000003ULL
                         + 0x9e3779b97f4a7c15ULL;
    auto mix = [&h](unsigned long long x) {
        h ^= x + 0x9e3779b97f4a7c15ULL + (h << 6) + (h >> 2);
    };
    mix(v.size());
    for (const Stroke& s : v) {
        mix(static_cast<unsigned long long>(s.mode));
        mix(s.pts.size());
        mix(FloatBits(s.base));
        for (const Sample& q : s.pts) {
            mix(FloatBits(q.x));
            mix(FloatBits(q.y));
            mix(FloatBits(q.t));
        }
    }
    return h;
}

// 一笔笔迹覆盖范围的宽松包围盒（含线宽与端帽余量），用于橡皮局部擦除时做不相交剔除
static bool StrokeBounds(const Stroke& s, D2D1_RECT_F& b)
{
    if (s.pts.empty()) return false;
    float minX = s.pts[0].x, maxX = minX, minY = s.pts[0].y, maxY = minY;
    for (const Sample& q : s.pts) {
        if (q.x < minX) minX = q.x;
        if (q.x > maxX) maxX = q.x;
        if (q.y < minY) minY = q.y;
        if (q.y > maxY) maxY = q.y;
    }
    const float pad = s.base * 0.75f + 3.f;
    b = D2D1::RectF(minX - pad, minY - pad, maxX + pad, maxY + pad);
    return true;
}

static bool RectIntersects(const D2D1_RECT_F& a, const D2D1_RECT_F& b)
{
    return !(a.right < b.left || b.right < a.left ||
             a.bottom < b.top || b.bottom < a.top);
}

// 依据当前已提交笔迹重建缓存：反向累积已提交橡皮掩码，对每支普通笔做一次 EXCLUDE。
static void RebuildCommittedScene(std::vector<Stroke>& strokes)
{
    const size_t n = strokes.size();
    g_sceneVis.assign(n, nullptr);
    ComPtr<ID2D1Geometry> mask;
    for (size_t k = n; k-- > 0;) {
        Stroke& s = strokes[k];
        if (s.mode == PenMode::Eraser) {
            if (ID2D1Geometry* eg = EraserCorridor(s))
                mask = BoolGeom(mask.Get(), eg, D2D1_COMBINE_MODE_UNION);
        } else {
            ComPtr<ID2D1Geometry> cover = PenCoverGeometry(s);
            if (mask && cover)
                g_sceneVis[k] = BoolGeom(cover.Get(), mask.Get(), D2D1_COMBINE_MODE_EXCLUDE);
            else
                g_sceneVis[k] = cover;
        }
    }
}

// 绘制当前页全部已提交笔迹 + 正在写的笔。时序：后写的橡皮只擦它之前的墨迹；
// 活动橡皮（尚未抬笔）视为最新一笔，作用于全部已提交笔；活动笔直接画在最上层。
static void DrawLiveInk(std::vector<Stroke>& strokes, long long pageKey)
{
    // 1) 汇总活动橡皮走廊（多点同时可能有多条）与活动笔
    ComPtr<ID2D1Geometry> liveMask;
    std::vector<Stroke*> livePens;
    bool haveLiveBox = false;
    D2D1_RECT_F liveBox = D2D1::RectF(0, 0, 0, 0);
    for (auto& kv : g_live) {
        Stroke& ls = kv.second;
        if (ls.mode == PenMode::Eraser) {
            if (ID2D1Geometry* eg = EraserCorridor(ls))
                liveMask = BoolGeom(liveMask.Get(), eg, D2D1_COMBINE_MODE_UNION);
            D2D1_RECT_F b;
            if (StrokeBounds(ls, b)) {
                if (!haveLiveBox) {
                    liveBox = b;
                    haveLiveBox = true;
                } else {
                    liveBox.left   = (std::min)(liveBox.left, b.left);
                    liveBox.top    = (std::min)(liveBox.top, b.top);
                    liveBox.right  = (std::max)(liveBox.right, b.right);
                    liveBox.bottom = (std::max)(liveBox.bottom, b.bottom);
                }
            }
        } else {
            livePens.push_back(&ls);
        }
    }

    const size_t n = strokes.size();

    // 2) 已提交场景缓存：签名不变就复用上一帧的几何布尔结果
    const unsigned long long sig = SceneSignature(strokes, pageKey);
    if (g_scenePage != pageKey || g_sceneCount != n || g_sceneHash != sig ||
        g_sceneVis.size() != n) {
        RebuildCommittedScene(strokes);
        g_scenePage = pageKey;
        g_sceneCount = n;
        g_sceneHash = sig;
    }

    // 3) 没有活动橡皮：直接正向填充缓存几何（从无橡皮的页，缓存即原始笔轮廓，零额外布尔）
    if (!liveMask) {
        for (size_t k = 0; k < n; ++k) {
            if (!g_sceneVis[k]) continue;
            g_brush->SetColor(strokes[k].color);
            g_dc->FillGeometry(g_sceneVis[k].Get(), g_brush.Get());
        }
        for (Stroke* p : livePens) DrawStroke(*p, -1, true);
        return;
    }

    // 4) 正在拖橡皮：在“已提交擦除结果”上再减当前活动走廊；包围盒不相交的笔直接用缓存
    for (size_t k = 0; k < n; ++k) {
        ComPtr<ID2D1Geometry> base = g_sceneVis[k];
        if (!base) continue;   // 已提交橡皮本身不填色
        const Stroke& s = strokes[k];

        bool hit = true;
        D2D1_RECT_F pb;
        if (StrokeBounds(s, pb) && haveLiveBox) hit = RectIntersects(pb, liveBox);

        ComPtr<ID2D1Geometry> cur = base;
        if (hit) {
            if (ComPtr<ID2D1Geometry> cut =
                    BoolGeom(base.Get(), liveMask.Get(), D2D1_COMBINE_MODE_EXCLUDE))
                cur = cut;
        }
        g_brush->SetColor(s.color);
        g_dc->FillGeometry(cur.Get(), g_brush.Get());
    }
    for (Stroke* p : livePens) DrawStroke(*p, -1, true);

    // 刻意不再给整条活动橡皮走廊描白边：旧实现对不断增长且反复折返的加宽走廊做白色
    // DrawGeometry，自交轮廓会变成一大团白色线框/毛刺，深色背景上尤其明显，看起来就是
    // “来回擦几次就越来越重的白色残影”。橡皮位置与粗细改由 DrawEraserCursor 的圆环表达。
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

        DrawLiveInk(strokes, key);

        LayoutChrome();
        DrawEraserCursor();
        DrawChrome();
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

// ---------------------------------------------- 选择模式的独立控件输入窗（shim）
//
// 本机跨进程对照实验结论（2026-12，真实 DComp 浮层 + 独立进程目标窗 + SendInput）：
//   * WM_NCHITTEST 对画布返回 HTTRANSPARENT：跨进程时点击不会交给 PowerPoint，而是被丢弃；
//   * 仅给主窗加 WS_EX_TRANSPARENT：对这种 NOREDIRECTIONBITMAP 顶层窗不产生跨进程穿透；
//   * 加 WS_EX_LAYERED|WS_EX_TRANSPARENT：整窗可靠跨进程穿透，且 DComp 墨迹/工具条照常显示。
// 整窗穿透会连工具条一起穿透，因此选择模式把控件拆到 g_chromeHwnd：一个 alpha=1（非 0 才可
// 命中；alpha=0 的分层窗会整窗放行鼠标）的分层区域窗，用 SetWindowRgn 把可点范围裁成
// 主条 / 两角胶囊 / 弹出面板的“表面”。区域外该窗不参与命中，点击穿过已穿透的主窗落到 PPT。

static void ApplyMainClickThrough(bool through)
{
    if (!g_hwnd) return;
    const LONG_PTR kBits = WS_EX_LAYERED | WS_EX_TRANSPARENT;
    const LONG_PTR ex = GetWindowLongPtrW(g_hwnd, GWL_EXSTYLE);
    const LONG_PTR want = through ? (ex | kBits) : (ex & ~kBits);
    if (want == ex) return;
    SetWindowLongPtrW(g_hwnd, GWL_EXSTYLE, want);
    // 运行时增删 LAYERED/TRANSPARENT 位必须补 FRAMECHANGED，命中测试与样式才会立即刷新
    SetWindowPos(g_hwnd, HWND_TOPMOST, 0, 0, 0, 0,
                 SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_FRAMECHANGED);
}

// 把控件“表面”矩形（含按钮间隙）并成 shim 的窗口区域。条上间隙也必须纳入：否则用户瞄准
// 工具条却点在按钮间隙，点击会穿过浮层落到 PPT，触发 PowerPoint 单击翻页。
static void BuildChromeShimRegion()
{
    if (!g_chromeHwnd) return;

    HRGN total = CreateRectRgn(0, 0, 0, 0);
    int count = 0;
    auto addRect = [&](const D2D1_RECT_F& rf) {
        if (rf.right <= rf.left || rf.bottom <= rf.top) return;
        RECT rc{
            static_cast<LONG>(floorf(rf.left)),  static_cast<LONG>(floorf(rf.top)),
            static_cast<LONG>(ceilf(rf.right)), static_cast<LONG>(ceilf(rf.bottom))
        };
        HRGN part = CreateRectRgnIndirect(&rc);
        if (part) {
            CombineRgn(total, total, part, RGN_OR);
            DeleteObject(part);
            ++count;
        }
    };

    addRect(g_barBg);
    addRect(g_navBg[0]);
    addRect(g_navBg[1]);
    addRect(g_penPanelRc);
    addRect(g_erasePanelRc);

    if (count == 0) {
        DeleteObject(total);
        SetWindowRgn(g_chromeHwnd, nullptr, TRUE);
        return;
    }
    // SetWindowRgn 成功后该区域归系统所有，不能再 DeleteObject(total)
    SetWindowRgn(g_chromeHwnd, total, TRUE);
}

// 按当前模式显隐 / 对齐 shim，并在尺寸或面板变化时重建区域。放映探测每 250ms 调一次，
// SetPenEnabled 与 shim 点击后也立即调用，保证显隐、层级与几何跟手。
static void SyncChromeShim()
{
    if (!g_chromeHwnd) return;

    const bool active = g_visible && g_probe.State().inShow && !g_penEnabled;
    if (!active) {
        if (IsWindowVisible(g_chromeHwnd)) ShowWindow(g_chromeHwnd, SW_HIDE);
        g_shimRgnKey = 0;
        return;
    }

    RECT mr{};
    GetWindowRect(g_hwnd, &mr);
    const int mw = mr.right - mr.left;
    const int mh = mr.bottom - mr.top;

    RECT sr{};
    GetWindowRect(g_chromeHwnd, &sr);
    if (sr.left != mr.left || sr.top != mr.top ||
        (sr.right - sr.left) != mw || (sr.bottom - sr.top) != mh) {
        SetWindowPos(g_chromeHwnd, HWND_TOPMOST, mr.left, mr.top, mw, mh, SWP_NOACTIVATE);
    } else {
        // 主窗每拍会重新提顶；shim 虽为其属主窗（默认在主窗之上），仍显式压一次确保最上层
        SetWindowPos(g_chromeHwnd, HWND_TOPMOST, 0, 0, 0, 0,
                     SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    }

    LayoutChrome();
    const long long key =
        (static_cast<long long>(mw) << 32) ^ static_cast<unsigned>(mh) ^
        (static_cast<long long>(g_panel) << 8) ^ 0x5A5ALL;
    if (key != g_shimRgnKey) {
        BuildChromeShimRegion();
        g_shimRgnKey = key;
    }

    if (!IsWindowVisible(g_chromeHwnd))
        ShowWindow(g_chromeHwnd, SW_SHOWNOACTIVATE);
}

// 切换笔 / 选择（穿透）模式。笔模式主窗整窗接收输入；选择模式主窗整窗跨进程穿透，
// 控件输入改由 g_chromeHwnd 承接。
static void SetPenEnabled(bool on, bool force = false)
{
    if (!force && g_penEnabled == on) return;
    g_penEnabled = on;

    if (on) {
        ApplyMainClickThrough(false);
        // 这两个注册在 uiAccess=false 时会被系统拒绝（无害）；触摸/笔正常走窗口命中。
        RegisterPointerInputTarget(g_hwnd, PT_TOUCH);
        RegisterPointerInputTarget(g_hwnd, PT_PEN);
    } else {
        UnregisterPointerInputTarget(g_hwnd, PT_TOUCH);
        UnregisterPointerInputTarget(g_hwnd, PT_PEN);
        g_live.clear();   // 切到选择时手上未抬的笔作废，免得抬笔后补进一条断线
        g_panel = 0;      // 选择模式不展开笔/橡皮面板，控件只剩主条与两角箭头
        ApplyMainClickThrough(true);
    }
    SyncChromeShim();
    LogF(L"[input] 笔模式=%d（0=穿透给 PPT，控件由独立输入窗承接）", static_cast<int>(on));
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

// F8~F12 批注功能键同样只在放映期间占用。进程常驻托盘，若启动即全局注册 F11，
// 课后独立回放窗的 F11 全屏会被本隐藏窗的 WM_HOTKEY 截走；退出放映立即释放。
static void RegisterFunctionHotkeys()
{
    RegisterHotKey(g_hwnd, 1, 0, VK_F12);
    RegisterHotKey(g_hwnd, 2, 0, VK_F11);
    RegisterHotKey(g_hwnd, 3, 0, VK_F10);
    RegisterHotKey(g_hwnd, 4, 0, VK_F9);
    RegisterHotKey(g_hwnd, 5, 0, VK_F8);
}

static void UnregisterFunctionHotkeys()
{
    for (int id = 1; id <= 5; ++id) UnregisterHotKey(g_hwnd, id);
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
            RegisterFunctionHotkeys();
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

        // 选择模式下让控件输入窗跟随主浮层的矩形与层级；笔模式下它会自行隐藏
        SyncChromeShim();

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
            // 退出放映只落盘、隐藏浮层，撤销/重做历史保留在内存里：
            // 同一进程再次进入同一文稿时，上次（含跨页）的动作仍可撤销/重做。
            // 跨程序重启的历史不持久化；重启后由 Load + SeedBaseline 把现存笔迹
            // 重建成干净的逐笔基线，不会复活旧的清页动作（避免 #17 的整页误清）。
            SaveIfDirty();
            UnregisterEditHotkeys();
            UnregisterFunctionHotkeys();
            g_live.clear();
            slidepick::CloseIfOpen();   // 预览窗只服务于当前放映，退出一并关掉
            g_slidePickOpen = false;
            ShowWindow(g_hwnd, SW_HIDE);
            g_visible = false;
            SyncChromeShim();           // 一并隐藏选择模式的控件输入窗
            s_viewKey = 0;
            LogLine(L"[win] 退出放映，浮层隐藏（保留本次撤销历史）");
        }
    }
}

// ---------------------------------------------------------------- 工具条动作

// 动作所属 ink key -> 真实页码：合成 key（page*1e6）直接解，SlideID 走 COM 反查
static int PageIndexOfInkKey(long long key)
{
    if (key <= 0) return 0;
    if (key >= 1000000LL && (key % 1000000LL) == 0)
        return static_cast<int>(key / 1000000LL);
    return g_probe.SlideIndexForId(key);
}

// 跨页撤销/重做后把 PowerPoint 跳到动作所在页，让用户立刻看到变化
static void JumpToInkKey(long long key)
{
    const int idx = PageIndexOfInkKey(key);
    if (idx > 0) g_probe.GotoSlideIndex(idx);
}

// 全局跨页撤销/重做：最近一步在当前页就直接做；在别的页先弹 Yes/No，
// 选“否”严格取消本次操作（不回退去撤本页更早的动作）。会改动落盘内容，立即保存。
static void ApplyUndoRedo(bool undo)
{
    const long long cur = PageKey();
    // 页码/SlideID 尚未稳定（key=0）时不向未知页写撤销，避免误建/误清第 0 页
    if (cur == 0) return;

    const long long target = undo ? g_ink.PeekUndoKey() : g_ink.PeekRedoKey();
    if (target == 0) return;

    if (target != cur) {
        const int tp = PageIndexOfInkKey(target);
        const int cp = PageIndexOfInkKey(cur);

        std::wstring msg = undo ? L"最近一步撤销动作位于第 " : L"最近一步重做动作位于第 ";
        msg += (tp > 0 ? std::to_wstring(tp) : std::wstring(L"?"));
        msg += L" 页";
        if (cp > 0) {
            msg += L"（当前第 ";
            msg += std::to_wstring(cp);
            msg += L" 页）";
        }
        msg += undo ? L"。\n\n是否跨页撤销并跳转到该页？\n选“否”将取消本次撤销。"
                    : L"。\n\n是否跨页重做并跳转到该页？\n选“否”将取消本次重做。";

        const int ans = MessageBoxW(
            g_hwnd, msg.c_str(), undo ? L"跨页撤销" : L"跨页重做",
            MB_YESNO | MB_ICONQUESTION | MB_TOPMOST | MB_SETFOREGROUND | MB_DEFBUTTON1);
        if (ans != IDYES) {
            LogLine(L"[edit] 用户取消跨页撤销/重做");
            return;
        }
    }

    const long long affected = undo ? g_ink.Undo() : g_ink.Redo();
    if (affected == 0) return;

    g_live.clear();
    g_dirty = true;
    SaveIfDirty();
    if (affected != cur) JumpToInkKey(affected);
    LogF(L"[edit] %s一步，影响页 key=%lld", undo ? L"撤销" : L"重做", affected);
}

// 页码按钮 -> 每页缩略图预览。缩略图是可再生成的缓存，放在 exe\cache\thumbs，
// 按文稿 FullName 哈希分目录；meta.txt 记录“完整路径|页数|文件修改时间”，未变即复用。

static unsigned long long Fnv1aW(const std::wstring& s)
{
    unsigned long long h = 1469598103934665603ULL;
    for (wchar_t ch : s) {
        h ^= static_cast<unsigned long long>(static_cast<unsigned>(ch));
        h *= 1099511628211ULL;
    }
    return h;
}

static std::wstring HashHex16(unsigned long long v)
{
    wchar_t b[20];
    swprintf_s(b, L"%016llx", v);
    return b;
}

static std::wstring FileMtimeHex(const std::wstring& path)
{
    WIN32_FILE_ATTRIBUTE_DATA fad{};
    if (!GetFileAttributesExW(path.c_str(), GetFileExInfoStandard, &fad)) return L"0";
    ULARGE_INTEGER li;
    li.LowPart = fad.ftLastWriteTime.dwLowDateTime;
    li.HighPart = fad.ftLastWriteTime.dwHighDateTime;
    return HashHex16(li.QuadPart);
}

// meta 由本程序以 UTF-16LE（带 BOM）写入，这里直接按宽字符读回
static std::wstring ReadMetaFile(const std::wstring& path)
{
    HANDLE h = CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr,
                           OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (h == INVALID_HANDLE_VALUE) return L"";

    DWORD size = GetFileSize(h, nullptr);
    if (size == INVALID_FILE_SIZE || size > 4096) { CloseHandle(h); return L""; }

    std::string raw(size, '\0');
    DWORD got = 0;
    ReadFile(h, raw.data(), size, &got, nullptr);
    CloseHandle(h);
    raw.resize(got);

    const bool bom = raw.size() >= 2 &&
                     static_cast<unsigned char>(raw[0]) == 0xFF &&
                     static_cast<unsigned char>(raw[1]) == 0xFE;
    const size_t off = bom ? 2 : 0;
    if (raw.size() < off + sizeof(wchar_t)) return L"";
    return std::wstring(reinterpret_cast<const wchar_t*>(raw.data() + off),
                        (raw.size() - off) / sizeof(wchar_t));
}

static void WriteMetaFile(const std::wstring& path, const std::wstring& text)
{
    HANDLE h = CreateFileW(path.c_str(), GENERIC_WRITE, 0, nullptr,
                           CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (h == INVALID_HANDLE_VALUE) return;
    const wchar_t bom = 0xFEFF;
    DWORD wr = 0;
    WriteFile(h, &bom, sizeof(bom), &wr, nullptr);
    WriteFile(h, text.c_str(), static_cast<DWORD>(text.size() * sizeof(wchar_t)), &wr, nullptr);
    CloseHandle(h);
}

static void DeleteSlidePngs(const std::wstring& dir)
{
    WIN32_FIND_DATAW fd;
    HANDLE f = FindFirstFileW((dir + L"\\slide_*.png").c_str(), &fd);
    if (f == INVALID_HANDLE_VALUE) return;
    do {
        if (!(fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY))
            DeleteFileW((dir + L"\\" + fd.cFileName).c_str());
    } while (FindNextFileW(f, &fd));
    FindClose(f);
}

static void OpenSlidePicker()
{
    const auto& st = g_probe.State();
    if (!st.inShow) return;
    if (g_slideExporting) return;   // 导出期间的再次点击/消息重入直接忽略

    // 函数有多个提前返回，用 RAII 保证忙标志一定复位
    struct BusyGuard {
        bool& f;
        explicit BusyGuard(bool& b) : f(b) { f = true; }
        ~BusyGuard() { f = false; }
    } busyGuard(g_slideExporting);

    const std::wstring pres = st.presName;
    if (pres.empty()) {
        MessageBoxW(g_hwnd, L"还没读到当前演示文稿，稍等片刻再点页码。",
                    L"playback", MB_OK | MB_ICONINFORMATION | MB_TOPMOST);
        return;
    }

    const int expected = st.slideCount > 0 ? st.slideCount : std::max(1, st.page);

    const std::wstring root = store::ExeDir() + L"\\cache\\thumbs";
    store::EnsureDir(root);
    const std::wstring dir = root + L"\\" + HashHex16(Fnv1aW(pres));
    store::EnsureDir(dir);
    const std::wstring metaPath = dir + L"\\meta.txt";

    const std::wstring signature =
        pres + L"|" + std::to_wstring(expected) + L"|" + FileMtimeHex(pres);

    // 缓存命中：签名一致且最后一页 PNG 在位（中间缺页在构建列表时按存在性过滤）
    bool fresh = false;
    if (expected > 0 && ReadMetaFile(metaPath) == signature) {
        const std::wstring last = dir + L"\\slide_" + std::to_wstring(expected) + L".png";
        if (GetFileAttributesW(last.c_str()) != INVALID_FILE_ATTRIBUTES) fresh = true;
    }

    int total = expected;
    if (!fresh) {
        HCURSOR oldCur = SetCursor(LoadCursorW(nullptr, IDC_WAIT));
        DeleteSlidePngs(dir);
        total = g_probe.ExportAllSlidePngs(dir, 320);   // 同步导出，期间显示等待光标
        SetCursor(oldCur);
        if (total <= 0) {
            MessageBoxW(g_hwnd,
                        L"PowerPoint 没能导出幻灯片预览图。\n"
                        L"请确认文稿已保存、没有打开的模态对话框，然后重试。",
                        L"playback", MB_OK | MB_ICONWARNING | MB_TOPMOST);
            return;
        }
        WriteMetaFile(metaPath, signature);
    }

    std::vector<slidepick::Item> items;
    items.reserve(static_cast<size_t>(total));
    for (int i = 1; i <= total; ++i) {
        const std::wstring png = dir + L"\\slide_" + std::to_wstring(i) + L".png";
        if (GetFileAttributesW(png.c_str()) == INVALID_FILE_ATTRIBUTES) continue;

        slidepick::Item it;
        it.index = i;
        it.pngPath = png;
        wchar_t b[32];
        swprintf_s(b, L"第 %d 页", i);
        it.title = b;
        items.push_back(std::move(it));
    }

    if (items.empty()) {
        MessageBoxW(g_hwnd, L"没有可用的幻灯片预览图。", L"playback",
                    MB_OK | MB_ICONWARNING | MB_TOPMOST);
        return;
    }

    g_slidePickOpen = true;
    slidepick::Open(
        g_hInst, g_hwnd, std::move(items), st.page,
        [](int slideIndex) { g_probe.GotoSlideIndex(slideIndex); },
        []() { g_slidePickOpen = false; Render(); });
}

static void OnToolbar(int id)
{
    LogF(L"[ui] 控件 id=%d", id);

    // 六个颜色块（ID 连续，MSVC 不支持 case 区间，单独判断）
    if (id >= ID_COLOR0 && id < ID_COLOR0 + 6) {
        g_colorIdx = id - ID_COLOR0;
        g_eraserTool = false;   // 选颜色即回到画笔
        return;
    }

    switch (id) {
    case ID_MENU:
        // 与托盘右键完全一致：打开笔记目录 / 回放 / 退出 playback 进程
        tray::ShowContextMenuAtCursor();
        break;

    case ID_SELECT:
        // 选择工具 = 不批注，指针/点击全部穿透给 PowerPoint
        if (g_penEnabled) {
            SetPenEnabled(false);
            g_eraserTool = false;
            g_panel = 0;
        } else {
            SetPenEnabled(true, /*force=*/true);
        }
        break;

    case ID_PEN:
        g_eraserTool = false;
        if (!g_penEnabled) SetPenEnabled(true);
        g_panel = (g_panel == 1) ? 0 : 1;   // 再点一次收起软笔面板
        break;

    case ID_ERASER:
        g_eraserTool = true;
        if (!g_penEnabled) SetPenEnabled(true);
        g_panel = (g_panel == 2) ? 0 : 2;
        break;

    case ID_PEN_SOFT:
        g_penModeIdx = 0;
        g_eraserTool = false;
        break;
    case ID_PEN_HARD:
        g_penModeIdx = 1;
        g_eraserTool = false;
        break;

    case ID_ERASE_MODE:
        g_eraserTool = true;
        if (!g_penEnabled) SetPenEnabled(true);
        break;

    case ID_ERASE_SIZE0:
    case ID_ERASE_SIZE0 + 1:
    case ID_ERASE_SIZE0 + 2:
        g_eraseSizeIdx = id - ID_ERASE_SIZE0;
        g_eraserTool = true;
        if (!g_penEnabled) SetPenEnabled(true);
        break;

    case ID_UNDO: ApplyUndoRedo(true);  break;
    case ID_REDO: ApplyUndoRedo(false); break;

    case ID_CLEAR:
        // 清除当前页全部笔迹；整批进全局撤销栈，可跨页撤销恢复
        g_ink.Clear(PageKey());
        g_live.clear();
        g_dirty = true;
        SaveIfDirty();
        LogLine(L"[ink] 清除本页全部笔迹（可撤销）");
        break;

    case ID_PREV: g_probe.PrevSlide(); break;
    case ID_NEXT: g_probe.NextSlide(); break;
    case ID_PAGE: OpenSlidePicker(); break;

    case ID_EXIT:
        // 一键退出 PowerPoint 全屏放映；playback 进程仍常驻托盘
        g_panel = 0;
        g_probe.ExitShow();
        break;

    case ID_PANEL_BG:
        break;   // 点在面板空白处：仅吞掉，不起笔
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
        if (ovVis) ShowWindow(g_hwnd, SW_HIDE);
        Sleep(70);   // 等 DWM 把浮层隐藏后的画面合成出来
        ok = cap::CaptureScreen(rc, path, 0);
        if (ovVis) ShowWindow(g_hwnd, SW_SHOWNOACTIVATE);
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

// ---------------------------------------------------------------- 书写中拦截翻页
//
// 快速书写时手掌边缘、翻页笔或误触方向键/空格/滚轮会让 PowerPoint 在一笔未抬时翻页：
// 当前笔画的页 key、采样与提交都会被切走，表现为线条被拉直/错页。这里装两个低级钩子，
// 只在“确有未抬笔笔画”（g_live 非空）的短暂窗口内吞掉翻页输入，其余时间全部放行，
// 不影响正常翻页、课后播放器和其他软件。低级钩子回调就在本 UI 线程的消息循环上执行。

static bool StrokeActive() { return !g_live.empty(); }

static LRESULT CALLBACK BlockNavKeyProc(int code, WPARAM wp, LPARAM lp)
{
    if (code == HC_ACTION && StrokeActive()) {
        const auto* k = reinterpret_cast<const KBDLLHOOKSTRUCT*>(lp);
        switch (k->vkCode) {
        case VK_LEFT: case VK_RIGHT: case VK_UP: case VK_DOWN:
        case VK_PRIOR: case VK_NEXT:        // PageUp / PageDown
        case VK_SPACE: case VK_BACK:       // 空格 / Backspace 也是 PPT 翻页
        case VK_HOME: case VK_END:
        case VK_RETURN:
            return 1;                       // 非零 = 吞掉该事件，不交给 PPT
        }
    }
    return CallNextHookEx(nullptr, code, wp, lp);
}

static LRESULT CALLBACK BlockNavMouseProc(int code, WPARAM wp, LPARAM lp)
{
    if (code == HC_ACTION && StrokeActive()) {
        // 书写拖动中滚轮与鼠标侧键（XButton）也可能触发翻页，一并拦住；移动/左右键放行
        if (wp == WM_MOUSEWHEEL || wp == WM_MOUSEHWHEEL ||
            wp == WM_XBUTTONDOWN || wp == WM_XBUTTONUP)
            return 1;
    }
    return CallNextHookEx(nullptr, code, wp, lp);
}

static void InstallNavHooks()
{
    // 低级钩子不需要独立 DLL；dwThreadId=0 为全局，回调由安装线程的消息循环派发
    g_kbHook = SetWindowsHookExW(WH_KEYBOARD_LL, BlockNavKeyProc, g_hInst, 0);
    g_mouseHook = SetWindowsHookExW(WH_MOUSE_LL, BlockNavMouseProc, g_hInst, 0);
    LogF(L"[input] 翻页拦截钩子 kb=%p mouse=%p",
         static_cast<void*>(g_kbHook), static_cast<void*>(g_mouseHook));
}

static void UninstallNavHooks()
{
    if (g_kbHook)    { UnhookWindowsHookEx(g_kbHook);    g_kbHook = nullptr; }
    if (g_mouseHook) { UnhookWindowsHookEx(g_mouseHook); g_mouseHook = nullptr; }
}

// ------------------------------------------------- 选择模式的控件输入窗过程
//
// shim 与主浮层同原点、同尺寸，客户区坐标和主浮层一致，直接复用 LayoutChrome/HitChrome/
// OnToolbar。这里只承接“点控件”，不做书写与滑块拖拽：选择模式下主窗已整窗穿透，画布点击
// 会落到 PowerPoint，不会进入被窗口区域裁过的 shim。
static LRESULT CALLBACK ChromeWndProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam)
{
    switch (msg) {

    case WM_MOUSEACTIVATE:
        // 本窗 NOACTIVATE：显式不激活、也不吞掉这次按下，避免首击被系统激活逻辑吃掉
        return MA_NOACTIVATE;

    case WM_POINTERDOWN: {
        if (!g_probe.State().inShow) return 0;
        // 与主窗 WM_POINTERDOWN 一致：指针消息给的是屏幕坐标，要减掉浮层原点
        const POINT sp{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
        const int cx = sp.x - g_winX, cy = sp.y - g_winY;
        LayoutChrome();
        const int id = HitChrome(cx, cy);
        if (id) {
            OnToolbar(id);
            Render();
            SyncChromeShim();   // 点“选择/软笔/橡皮”会切回笔模式，需立刻隐藏 shim
        }
        return 0;
    }
    case WM_POINTERUPDATE:
    case WM_POINTERUP:
    case WM_POINTERCAPTURECHANGED:
        return 0;   // 选择模式不在 shim 书写；直接吞掉，避免落到 DefWindowProc

    case WM_LBUTTONDOWN: {
        // 触摸/笔会被兼容层提升出带 0xFF515700 签名的鼠标消息，已在 WM_POINTERDOWN 处理
        if ((GetMessageExtraInfo() & 0xFFFFFF00ULL) == 0xFF515700ULL) return 0;
        if (!g_probe.State().inShow) return 0;
        const POINT pt{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };   // 鼠标消息是客户区坐标
        LayoutChrome();
        const int id = HitChrome(pt.x, pt.y);
        if (id) {
            OnToolbar(id);
            Render();
            SyncChromeShim();
        }
        // 区域内但没命中具体按钮（主条两端 padding、面板空白）：吞掉，绝不起笔也不穿透到 PPT
        return 0;
    }

    case WM_LBUTTONUP:
        if ((GetMessageExtraInfo() & 0xFFFFFF00ULL) == 0xFF515700ULL) return 0;
        return 0;

    case WM_MOUSEMOVE: {
        if ((GetMessageExtraInfo() & 0xFFFFFF00ULL) == 0xFF515700ULL) break;
        g_hx = static_cast<float>(GET_X_LPARAM(lParam));
        g_hy = static_cast<float>(GET_Y_LPARAM(lParam));
        g_hover = true;
        if (!g_chromeTracking) {
            TRACKMOUSEEVENT tme{};
            tme.cbSize = sizeof(tme);
            tme.dwFlags = TME_LEAVE;
            tme.hwndTrack = hwnd;
            TrackMouseEvent(&tme);
            g_chromeTracking = true;
        }
        Render();   // 主窗按 g_hx/g_hy 画按钮悬停高亮（Render 内部有 10ms 节流）
        return 0;
    }

    case WM_MOUSELEAVE:
        g_hover = false;
        g_chromeTracking = false;
        Render();
        return 0;

    case WM_SETCURSOR:
        if (LOWORD(lParam) == HTCLIENT) {
            SetCursor(LoadCursorW(nullptr, IDC_ARROW));
            return TRUE;
        }
        break;

    case WM_DESTROY:
        g_chromeHwnd = nullptr;
        return 0;
    }

    return DefWindowProcW(hwnd, msg, wParam, lParam);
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
        const int hit = HitChrome(cx, cy);
        if (hit == ID_WIDTH_SLIDE) {
            SliderBegin(pid, cx);
            Render();
            return 0;
        }

        if (hit) { OnToolbar(hit); Render(); return 0; }

        // 面板打开时在画布按下：先收起面板并“武装”这笔；纯点击抬起不留点，移动越过阈值
        // 才在最初按下的位置起笔，避免第一次按下直接拖动被“点空白收面板”整段吞掉。
        if (g_panel != 0) {
            g_panel = 0;
            g_arm = true;
            g_armPid = pid;
            g_armX = static_cast<float>(cx);
            g_armY = static_cast<float>(cy);
            g_armPressure = 1.f;
            Render();
            return 0;
        }
        g_arm = false;   // 面板已关时的全新按下，作废可能残留的武装态

        POINTER_INPUT_TYPE t = PT_MOUSE;
        if (!GetPointerType(pid, &t)) return 0;

        Stroke* s = BeginStroke(pid, ModeFor(t, pid), static_cast<float>(cx), static_cast<float>(cy), 1.f);
        AppendHistory(pid, t, s);
        Render();
        return 0;
    }

    case WM_POINTERUPDATE: {
        if (!g_probe.State().inShow) return 0;
        const UINT32 pid = GET_POINTERID_WPARAM(wParam);

        {   // 指针屏幕坐标 -> 客户区，供橡皮尺寸环跟随
            POINT hp{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
            g_hx = static_cast<float>(hp.x - g_winX);
            g_hy = static_cast<float>(hp.y - g_winY);
            g_hover = true;
        }

        // 正在拖滑块：只更新数值，不产生笔迹
        if (SliderActive(pid)) {
            POINT pt{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
            SliderMove(pid, pt.x - g_winX);
            Render();
            return 0;
        }

        // 面板收起后的武装手势：移动越过阈值才在最初按下点补起这笔，随后走正常历史合并
        if (g_arm && g_armPid == pid) {
            const float adx = g_hx - g_armX, ady = g_hy - g_armY;
            if (adx * adx + ady * ady < kArmSlopPx * kArmSlopPx) return 0;
            POINTER_INPUT_TYPE at = PT_MOUSE;
            GetPointerType(pid, &at);
            BeginStroke(pid, ModeFor(at, pid), g_armX, g_armY, g_armPressure);
            g_arm = false;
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

        // 武装手势抬手（或捕获丢失）：未形成拖动就只当一次收面板的点击，不留笔迹
        if (g_arm && g_armPid == pid) {
            g_arm = false;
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
        const int hit = HitChrome(pt.x, pt.y);
        if (hit == ID_WIDTH_SLIDE) {
            SliderBegin(0xFFFFFFFFu, pt.x);
            SetCapture(hwnd);
            Render();
            return 0;
        }
        if (hit) { OnToolbar(hit); Render(); return 0; }

        // 面板打开时在画布按下：先收起面板并武装这笔；纯点击抬起不留点，按住直接拖动则
        // 立即在原点起擦/起写，不再吞掉第一次拖动（旧逻辑必须先点一下收面板才能拖）。
        if (g_panel != 0) {
            g_panel = 0;
            g_arm = true;
            g_armPid = 0xFFFFFFFFu;
            g_armX = static_cast<float>(pt.x);
            g_armY = static_cast<float>(pt.y);
            g_armPressure = 1.f;
            SetCapture(hwnd);   // 与正常落笔一致，按住后移出客户区也能收到 move/up
            Render();
            return 0;
        }
        g_arm = false;   // 面板已关时的全新按下，作废残留武装态

        const PenMode mouseMode = g_eraserTool
            ? PenMode::Eraser
            : (g_penModeIdx == 1 ? PenMode::Hard : PenMode::Pseudo);
        Stroke* s = BeginStroke(0xFFFFFFFFu, mouseMode,
                                static_cast<float>(pt.x), static_cast<float>(pt.y), 1.f);
        SetCapture(hwnd);
        Render();
        return 0;
    }

    case WM_MOUSEMOVE:
        if ((GetMessageExtraInfo() & 0xFFFFFF00ULL) == 0xFF515700ULL) break;
        // WM_MOUSEMOVE 的 lParam 已经是客户区坐标
        g_hx = static_cast<float>(GET_X_LPARAM(lParam));
        g_hy = static_cast<float>(GET_Y_LPARAM(lParam));
        g_hover = true;
        if (SliderActive(0xFFFFFFFFu)) {
            POINT pt{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
            SliderMove(0xFFFFFFFFu, pt.x);
            Render();
            return 0;
        }
        // 武装手势：移动越过阈值就在最初按下点起笔，随后落入下面的正常移动采样
        if (g_arm && g_armPid == 0xFFFFFFFFu && (wParam & MK_LBUTTON)) {
            const float adx = g_hx - g_armX, ady = g_hy - g_armY;
            if (adx * adx + ady * ady < kArmSlopPx * kArmSlopPx) return 0;
            const PenMode armMode = g_eraserTool
                ? PenMode::Eraser
                : (g_penModeIdx == 1 ? PenMode::Hard : PenMode::Pseudo);
            BeginStroke(0xFFFFFFFFu, armMode, g_armX, g_armY, 1.f);
            g_arm = false;
        }

        if (!g_live.empty() && (wParam & MK_LBUTTON)) {
            auto it = g_live.find(0xFFFFFFFFu);
            if (it != g_live.end()) {
                POINT pt{ GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
                // 优先补回系统合并掉的鼠标历史点（快写不拉直）；失败则只加当前点
                if (!AppendMouseHistory(hwnd, it->second, pt.x, pt.y))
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
        // 武装手势的单击抬手：只收起面板，不产生墨点/橡皮动作
        if (g_arm && g_armPid == 0xFFFFFFFFu) {
            g_arm = false;
            ReleaseCapture();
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

    case WM_NCHITTEST:
        // 选择模式的跨进程穿透由主窗的 WS_EX_LAYERED|WS_EX_TRANSPARENT 整窗承担，控件在
        // 独立的 g_chromeHwnd 区域窗里承接。这里不再按区域返回 HTTRANSPARENT——实测那套
        // 无法把点击交给另一个进程的 PowerPoint，只会把点击丢掉。笔模式整窗 HTCLIENT 起笔。
        if (!g_probe.State().inShow) return HTTRANSPARENT;
        return HTCLIENT;

    case WM_SETCURSOR:
        // 浮层客户区始终显示普通指针箭头；橡皮的尺寸由额外圆环表达。
        // 穿透画布在 WM_NCHITTEST 已让给 PPT，不会走到这里，光标由 PPT 决定。
        if (LOWORD(lParam) == HTCLIENT) {
            SetCursor(LoadCursorW(nullptr, IDC_ARROW));
            return TRUE;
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

                // 把载入的现存笔迹重建为干净的逐笔可撤销基线，打开时所在页排到栈顶
                g_ink.SeedBaseline(PageKey());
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
        if (g_chromeHwnd) DestroyWindow(g_chromeHwnd);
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

    // 选择模式专用的控件输入窗：几乎全透明的分层区域窗，属主设为主浮层以保证始终在其之上。
    // 初始隐藏，进入选择模式时由 SyncChromeShim 按工具条/箭头表面设置区域并显示。
    WNDCLASSEXW cc{};
    cc.cbSize = sizeof(cc);
    cc.style = CS_HREDRAW | CS_VREDRAW;
    cc.lpfnWndProc = ChromeWndProc;
    cc.hInstance = hInst;
    cc.hCursor = LoadCursorW(nullptr, IDC_ARROW);
    cc.hbrBackground = static_cast<HBRUSH>(GetStockObject(BLACK_BRUSH));
    cc.lpszClassName = L"PlaybackChromeInput";
    if (!RegisterClassExW(&cc)) {
        LogLine(L"[win] 控件输入窗类注册失败");
        return 1;
    }
    g_chromeHwnd = CreateWindowExW(
        WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_LAYERED,
        cc.lpszClassName, L"playback-chrome", WS_POPUP,
        0, 0, static_cast<int>(g_w), static_cast<int>(g_h),
        g_hwnd, nullptr, hInst, nullptr);
    if (!g_chromeHwnd) {
        LogLine(L"[win] 控件输入窗创建失败");
        return 1;
    }
    // alpha 必须非 0：分层窗 alpha=0 的区域会被判定为透明而放行鼠标；1/255 肉眼几乎不可见
    SetLayeredWindowAttributes(g_chromeHwnd, 0, 1, LWA_ALPHA);

    if (FAILED(InitGraphics())) {
        LogLine(L"[gfx] 图形初始化失败，退出");
        return 2;
    }

    // 窗口平时隐藏，只在检测到放映时出现；F8~F12 与 Ctrl+Z/Y 热键都在进放映时才注册，
    // 退出放映即释放，避免常驻进程在课后抢走回放窗/其他软件的按键。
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

    InstallNavHooks();

    MSG msg;
    while (GetMessageW(&msg, nullptr, 0, 0)) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }

    UninstallNavHooks();
    tray::Shutdown();
    CoUninitialize();
    return 0;
}
