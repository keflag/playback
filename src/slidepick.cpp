// slidepick.cpp —— 幻灯片缩略图网格选择窗（实现见 slidepick.h）
//
// 纯 Win32 + ListView 图标视图：缩略图由 WIC 解码并等比 letterbox 到统一尺寸，
// 装进 32 位 ImageList。窗口是独立置顶顶层窗（放映本身全屏置顶），与批注浮层
// 的 NOACTIVATE/DirectComposition 路径互不干扰。
#define WINVER 0x0A00
#define _WIN32_WINNT 0x0A00
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX

#include <windows.h>
#include <windowsx.h>
#include <commctrl.h>
#include <wincodec.h>

#include <wrl/client.h>

#include <algorithm>
#include <cmath>
#include <cstring>
#include <functional>
#include <initializer_list>
#include <string>
#include <utility>
#include <vector>

#include "slidepick.h"

#pragma comment(lib, "comctl32.lib")
#pragma comment(lib, "windowscodecs.lib")
#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "gdi32.lib")

using Microsoft::WRL::ComPtr;

namespace slidepick {

namespace {

constexpr wchar_t kClassName[] = L"PlaybackSlidePickWnd";

constexpr int kWinW = 1040;
constexpr int kWinH = 720;
constexpr int kThumbW = 200;   // ImageList 单图宽（统一尺寸）
constexpr int kThumbH = 112;   // 16:9 单元；4:3 文稿在内部留白居中
constexpr int kCellW = 226;    // ListView 每格布局宽（含标题与间距）
constexpr int kCellH = 168;    // 每格布局高

constexpr int IDC_SP_LIST   = 2201;
constexpr int IDC_SP_OK     = 2202;
constexpr int IDC_SP_CANCEL = 2203;

struct InitData {
    std::vector<Item> items;
    int current = 0;
    std::function<void(int)> onPick;
    std::function<void()> onClose;
};

struct State {
    std::vector<Item> items;
    std::function<void(int)> onPick;
    std::function<void()> onClose;
    int current = 0;

    HWND list = nullptr;
    HWND btnOk = nullptr;
    HWND btnCancel = nullptr;
    HWND hint = nullptr;
    HWND count = nullptr;
    HFONT font = nullptr;
    HIMAGELIST iml = nullptr;
    WNDPROC oldListProc = nullptr;
};

HWND g_hwnd = nullptr;
ComPtr<IWICImagingFactory> g_wic;
WNDPROC g_savedListProc = nullptr;   // 单实例，子类化 ListView 用

void EnsureWic()
{
    if (!g_wic) {
        CoCreateInstance(CLSID_WICImagingFactory, nullptr, CLSCTX_INPROC_SERVER,
                         IID_PPV_ARGS(&g_wic));
    }
}

// 生成一张 kThumbW×kThumbH 的纯色占位图（某页 PNG 解码失败时兜底）
HBITMAP MakePlaceholder(COLORREF bg)
{
    BITMAPINFO bmi{};
    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bmi.bmiHeader.biWidth = kThumbW;
    bmi.bmiHeader.biHeight = -kThumbH;   // 自上而下
    bmi.bmiHeader.biPlanes = 1;
    bmi.bmiHeader.biBitCount = 32;
    bmi.bmiHeader.biCompression = BI_RGB;

    void* bits = nullptr;
    HBITMAP hb = CreateDIBSection(nullptr, &bmi, DIB_RGB_COLORS, &bits, nullptr, 0);
    if (hb && bits) {
        const DWORD fill = 0xFF000000u |
                           (static_cast<DWORD>(GetBValue(bg)) << 16) |
                           (static_cast<DWORD>(GetGValue(bg)) << 8) |
                           static_cast<DWORD>(GetRValue(bg));
        DWORD* p = static_cast<DWORD*>(bits);
        for (int i = 0; i < kThumbW * kThumbH; ++i) p[i] = fill;
    }
    return hb;
}

// 解码 PNG，等比缩放进 kThumbW×kThumbH 并居中铺白底，返回 32 位 DIB（调用方销毁）
HBITMAP LoadThumbnail(const std::wstring& path)
{
    if (!g_wic) return MakePlaceholder(RGB(225, 226, 230));

    ComPtr<IWICBitmapDecoder> dec;
    HRESULT hr = g_wic->CreateDecoderFromFilename(
        path.c_str(), nullptr, GENERIC_READ, WICDecodeMetadataCacheOnLoad, &dec);
    if (FAILED(hr) || !dec) return MakePlaceholder(RGB(225, 226, 230));

    ComPtr<IWICBitmapFrameDecode> frame;
    if (FAILED(dec->GetFrame(0, &frame)) || !frame)
        return MakePlaceholder(RGB(225, 226, 230));

    UINT iw = 0, ih = 0;
    frame->GetSize(&iw, &ih);
    if (iw == 0 || ih == 0) return MakePlaceholder(RGB(225, 226, 230));

    const double scale = std::min(static_cast<double>(kThumbW) / iw,
                                  static_cast<double>(kThumbH) / ih);
    UINT dw = std::max(1u, static_cast<UINT>(std::lround(iw * scale)));
    UINT dh = std::max(1u, static_cast<UINT>(std::lround(ih * scale)));

    ComPtr<IWICBitmapSource> src = frame;
    ComPtr<IWICBitmapScaler> scaler;
    if (dw != iw || dh != ih) {
        if (SUCCEEDED(g_wic->CreateBitmapScaler(&scaler)) && scaler &&
            SUCCEEDED(scaler->Initialize(frame.Get(), dw, dh,
                                         WICBitmapInterpolationModeFant))) {
            src = scaler;
        } else {
            dw = iw;
            dh = ih;
        }
    }

    ComPtr<IWICFormatConverter> cv;
    if (FAILED(g_wic->CreateFormatConverter(&cv)) || !cv)
        return MakePlaceholder(RGB(225, 226, 230));
    if (FAILED(cv->Initialize(src.Get(), GUID_WICPixelFormat32bppPBGRA,
                             WICBitmapDitherTypeNone, nullptr, 0.0,
                             WICBitmapPaletteTypeCustom)))
        return MakePlaceholder(RGB(225, 226, 230));

    BITMAPINFO bmi{};
    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bmi.bmiHeader.biWidth = kThumbW;
    bmi.bmiHeader.biHeight = -kThumbH;
    bmi.bmiHeader.biPlanes = 1;
    bmi.bmiHeader.biBitCount = 32;
    bmi.bmiHeader.biCompression = BI_RGB;

    void* bits = nullptr;
    HBITMAP hb = CreateDIBSection(nullptr, &bmi, DIB_RGB_COLORS, &bits, nullptr, 0);
    if (!hb || !bits) return nullptr;

    // 白底（BGRA 内存字节 FF FF FF FF）
    const int stride = kThumbW * 4;
    for (int y = 0; y < kThumbH; ++y)
        std::memset(static_cast<BYTE*>(bits) + static_cast<size_t>(y) * stride, 0xFF, stride);

    std::vector<BYTE> tmp(static_cast<size_t>(dw) * dh * 4);
    if (FAILED(cv->CopyPixels(nullptr, dw * 4, static_cast<UINT>(tmp.size()), tmp.data()))) {
        DeleteObject(hb);
        return MakePlaceholder(RGB(225, 226, 230));
    }

    const int ox = (kThumbW - static_cast<int>(dw)) / 2;
    const int oy = (kThumbH - static_cast<int>(dh)) / 2;
    for (UINT y = 0; y < dh; ++y) {
        BYTE* dst = static_cast<BYTE*>(bits) +
                    static_cast<size_t>(oy + y) * stride + static_cast<size_t>(ox) * 4;
        std::memcpy(dst, tmp.data() + static_cast<size_t>(y) * dw * 4,
                    static_cast<size_t>(dw) * 4);
    }
    return hb;
}

// ListView 子类：在列表获得焦点时接管回车/Esc（主消息循环未跑 IsDialogMessage）
LRESULT CALLBACK ListSubProc(HWND h, UINT msg, WPARAM wp, LPARAM lp)
{
    if (msg == WM_KEYDOWN) {
        if (wp == VK_RETURN) {
            SendMessageW(GetParent(h), WM_COMMAND, IDC_SP_OK, 0);
            return 0;
        }
        if (wp == VK_ESCAPE) {
            DestroyWindow(GetParent(h));
            return 0;
        }
    }
    return CallWindowProcW(g_savedListProc, h, msg, wp, lp);
}

void LayoutControls(HWND h)
{
    auto* st = reinterpret_cast<State*>(GetWindowLongPtrW(h, GWLP_USERDATA));
    if (!st) return;

    RECT rc{};
    GetClientRect(h, &rc);
    const int W = rc.right - rc.left;
    const int H = rc.bottom - rc.top;
    const int pad = 12;
    const int topH = 40;
    const int bottomH = 52;

    MoveWindow(st->hint, pad, 11, W - pad * 2, 22, TRUE);
    MoveWindow(st->list, pad, topH, W - pad * 2, H - topH - bottomH, TRUE);

    const int by = H - 42;
    MoveWindow(st->count, pad + 2, by + 7, 380, 22, TRUE);

    const int bw = 120, gap = 10;
    MoveWindow(st->btnCancel, W - pad - bw, by, bw, 32, TRUE);
    MoveWindow(st->btnOk, W - pad - bw * 2 - gap, by, bw, 32, TRUE);
}

void DoPick(HWND h)
{
    auto* st = reinterpret_cast<State*>(GetWindowLongPtrW(h, GWLP_USERDATA));
    if (!st || !st->list) return;

    const int sel = ListView_GetNextItem(st->list, -1, LVNI_SELECTED);
    if (sel < 0) {
        MessageBeep(MB_OK);
        return;
    }

    LVITEMW it{};
    it.mask = LVIF_PARAM;
    it.iItem = sel;
    if (!ListView_GetItem(st->list, &it)) return;

    const int slideIndex = static_cast<int>(it.lParam);
    std::function<void(int)> cb = st->onPick;   // DestroyWindow 会删掉 st，先拷出回调
    DestroyWindow(h);
    if (cb) cb(slideIndex);
}

LRESULT CALLBACK WndProc(HWND h, UINT msg, WPARAM wp, LPARAM lp)
{
    switch (msg) {
    case WM_CREATE: {
        auto* cs = reinterpret_cast<CREATESTRUCTW*>(lp);
        auto* init = static_cast<InitData*>(cs->lpCreateParams);

        auto* st = new State();
        st->items = std::move(init->items);
        st->current = init->current;
        st->onPick = std::move(init->onPick);
        st->onClose = std::move(init->onClose);
        delete init;
        SetWindowLongPtrW(h, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(st));

        st->font = CreateFontW(-14, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
                               DEFAULT_CHARSET, OUT_DEFAULT_PRECIS,
                               CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
                               DEFAULT_PITCH | FF_DONTCARE,
                               L"Microsoft YaHei UI");

        HINSTANCE hi = cs->hInstance;

        st->hint = CreateWindowExW(0, L"STATIC",
                                   L"单击选中一页，双击或点「跳转到此页」直接跳转；Esc 关闭。",
                                   WS_CHILD | WS_VISIBLE,
                                   12, 11, 700, 22, h, nullptr, hi, nullptr);

        st->list = CreateWindowExW(WS_EX_CLIENTEDGE, WC_LISTVIEWW, L"",
                                   WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL |
                                   LVS_ICON | LVS_AUTOARRANGE | LVS_SINGLESEL |
                                   LVS_SHOWSELALWAYS,
                                   12, 40, 990, 600, h,
                                   reinterpret_cast<HMENU>(static_cast<INT_PTR>(IDC_SP_LIST)),
                                   hi, nullptr);
        if (st->list) {
            ListView_SetExtendedListViewStyle(st->list, LVS_EX_DOUBLEBUFFER);
            // 每格尺寸（MAKELPARAM(宽, 高)），给标题留出两行空间
            SendMessageW(st->list, LVM_SETICONSPACING, 0,
                         MAKELPARAM(kCellW, kCellH));

            const int n = static_cast<int>(st->items.size());
            st->iml = ImageList_Create(kThumbW, kThumbH, ILC_COLOR32,
                                       std::max(1, n), 8);

            for (int i = 0; i < n; ++i) {
                HBITMAP hb = LoadThumbnail(st->items[i].pngPath);
                if (st->iml && hb) ImageList_Add(st->iml, hb, nullptr);
                if (hb) DeleteObject(hb);   // ImageList_Add 已复制
            }
            if (st->iml)
                ListView_SetImageList(st->list, st->iml, LVSIL_NORMAL);

            int selectRow = 0;
            for (int i = 0; i < n; ++i) {
                LVITEMW it{};
                it.mask = LVIF_TEXT | LVIF_IMAGE | LVIF_PARAM;
                it.iItem = i;
                it.iImage = i;
                it.pszText = const_cast<LPWSTR>(st->items[i].title.c_str());
                it.lParam = st->items[i].index;
                ListView_InsertItem(st->list, &it);

                if (st->items[i].index == st->current) selectRow = i;
            }

            if (n > 0) {
                ListView_SetItemState(st->list, selectRow,
                                      LVIS_SELECTED | LVIS_FOCUSED,
                                      LVIS_SELECTED | LVIS_FOCUSED);
                ListView_EnsureVisible(st->list, selectRow, FALSE);
            }

            g_savedListProc = reinterpret_cast<WNDPROC>(SetWindowLongPtrW(
                st->list, GWLP_WNDPROC, reinterpret_cast<LONG_PTR>(ListSubProc)));

            SendMessageW(st->list, WM_SETFONT, reinterpret_cast<WPARAM>(st->font), TRUE);
        }

        st->count = CreateWindowExW(0, L"STATIC", L"",
                                    WS_CHILD | WS_VISIBLE,
                                    14, 678, 380, 22, h, nullptr, hi, nullptr);
        wchar_t cnt[48];
        swprintf_s(cnt, L"共 %zu 页", st->items.size());
        SetWindowTextW(st->count, cnt);

        st->btnOk = CreateWindowExW(0, L"BUTTON", L"跳转到此页",
                                    WS_CHILD | WS_VISIBLE | BS_DEFPUSHBUTTON | WS_TABSTOP,
                                    760, 674, 120, 32, h,
                                    reinterpret_cast<HMENU>(static_cast<INT_PTR>(IDC_SP_OK)),
                                    hi, nullptr);
        st->btnCancel = CreateWindowExW(0, L"BUTTON", L"关闭",
                                        WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON | WS_TABSTOP,
                                        890, 674, 120, 32, h,
                                        reinterpret_cast<HMENU>(static_cast<INT_PTR>(IDC_SP_CANCEL)),
                                        hi, nullptr);

        for (HWND c : { st->hint, st->count, st->btnOk, st->btnCancel })
            if (c) SendMessageW(c, WM_SETFONT, reinterpret_cast<WPARAM>(st->font), TRUE);

        LayoutControls(h);
        return 0;
    }

    case WM_SIZE:
        LayoutControls(h);
        return 0;

    case WM_COMMAND: {
        const int id = LOWORD(wp);
        if (id == IDC_SP_OK) {
            DoPick(h);
            return 0;
        }
        if (id == IDC_SP_CANCEL || id == IDCANCEL) {
            DestroyWindow(h);
            return 0;
        }
        break;
    }

    case WM_NOTIFY: {
        auto* nm = reinterpret_cast<NMHDR*>(lp);
        if (nm->idFrom == IDC_SP_LIST &&
            (nm->code == NM_DBLCLK || nm->code == LVN_ITEMACTIVATE ||
             nm->code == NM_RETURN)) {
            DoPick(h);
            return 0;
        }
        break;
    }

    case WM_CLOSE:
        DestroyWindow(h);
        return 0;

    case WM_DESTROY: {
        if (g_hwnd == h) g_hwnd = nullptr;
        auto* st = reinterpret_cast<State*>(GetWindowLongPtrW(h, GWLP_USERDATA));
        if (st) {
            std::function<void()> closeCb = st->onClose;
            if (st->iml) ImageList_Destroy(st->iml);
            if (st->font) DeleteObject(st->font);
            SetWindowLongPtrW(h, GWLP_USERDATA, 0);
            delete st;
            if (closeCb) closeCb();
        }
        return 0;
    }
    }

    return DefWindowProcW(h, msg, wp, lp);
}

void RegisterClass(HINSTANCE hi)
{
    static bool done = false;
    if (done) return;
    done = true;

    WNDCLASSEXW wc{};
    wc.cbSize = sizeof(wc);
    wc.style = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
    wc.lpfnWndProc = WndProc;
    wc.hInstance = hi;
    wc.hCursor = LoadCursorW(nullptr, IDC_ARROW);
    // 必须给父窗背景画刷：失焦/最小化恢复时否则无人擦背景，会出现黑底
    wc.hbrBackground = reinterpret_cast<HBRUSH>(COLOR_BTNFACE + 1);
    wc.lpszClassName = kClassName;
    RegisterClassExW(&wc);

    INITCOMMONCONTROLSEX icc{ sizeof(icc), ICC_LISTVIEW_CLASSES | ICC_STANDARD_CLASSES };
    InitCommonControlsEx(&icc);
}

} // namespace

// ---------------------------------------------------------------- 对外接口

void Open(HINSTANCE hInst, HWND owner,
          std::vector<Item> items, int currentIndex,
          std::function<void(int)> onPick,
          std::function<void()> onClose)
{
    EnsureWic();
    RegisterClass(hInst);

    if (g_hwnd && IsWindow(g_hwnd)) {
        if (IsIconic(g_hwnd)) ShowWindow(g_hwnd, SW_RESTORE);
        SetForegroundWindow(g_hwnd);
        return;
    }

    // 优先居中到 owner（批注浮层）所在显示器：放映可能在副屏，预览窗要跟过去
    RECT wa{};
    HMONITOR mon = owner ? MonitorFromWindow(owner, MONITOR_DEFAULTTONEAREST) : nullptr;
    MONITORINFO mi{};
    mi.cbSize = sizeof(mi);
    if (mon && GetMonitorInfoW(mon, &mi))
        wa = mi.rcWork;
    else
        SystemParametersInfoW(SPI_GETWORKAREA, 0, &wa, 0);

    const int W = std::min(kWinW, static_cast<int>(wa.right - wa.left) - 20);
    const int H = std::min(kWinH, static_cast<int>(wa.bottom - wa.top) - 20);
    const int x = wa.left + ((wa.right - wa.left) - W) / 2;
    const int y = wa.top + ((wa.bottom - wa.top) - H) / 2;

    auto* init = new InitData{
        std::move(items), currentIndex, std::move(onPick), std::move(onClose)
    };

    g_hwnd = CreateWindowExW(
        WS_EX_TOPMOST, kClassName, L"playback —— 幻灯片预览（点选跳页）",
        WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN,
        x, y, W, H, owner, nullptr, hInst, init);

    if (!g_hwnd) {
        delete init;
        MessageBoxW(owner, L"无法打开幻灯片预览窗口。", L"playback",
                    MB_OK | MB_ICONWARNING | MB_TOPMOST);
        return;
    }

    ShowWindow(g_hwnd, SW_SHOW);
    UpdateWindow(g_hwnd);
    SetForegroundWindow(g_hwnd);
}

void CloseIfOpen()
{
    if (g_hwnd && IsWindow(g_hwnd)) DestroyWindow(g_hwnd);
}

} // namespace slidepick
