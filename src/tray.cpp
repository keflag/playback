// tray.cpp —— 系统托盘常驻图标与右键菜单
//
// 图标在运行时用 32bpp DIB 手绘（深蓝圆角底 + 白色播放三角），不依赖 .ico/.rc
// 二进制资源。菜单命令直接复用 store（打开目录）与 player（回放选择器）。
#ifndef NOMINMAX
#define NOMINMAX
#endif

#include "tray.h"
#include "store.h"
#include "player.h"

#include <shellapi.h>
#include <algorithm>
#include <vector>

#pragma comment(lib, "shell32.lib")
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "gdi32.lib")

namespace tray {

namespace {

constexpr UINT     WM_TRAYICON = WM_APP + 1;
constexpr UINT     IDM_NOTES   = 2101;
constexpr UINT     IDM_REPLAY  = 2102;
constexpr UINT     IDM_EXIT    = 2103;
constexpr UINT_PTR TRAY_UID    = 1;

HINSTANCE        g_hInst = nullptr;
HWND             g_hMain = nullptr;
HWND             g_hWnd  = nullptr;
HICON            g_icon  = nullptr;
NOTIFYICONDATAW  g_nid{};
bool             g_added = false;
UINT             g_msgTaskbarRestart = 0;

// 32×32 带 Alpha 的托盘图标；失败时回退系统默认图标
HICON CreateTrayIcon()
{
    constexpr int S = 32;

    BITMAPINFO bi{};
    bi.bmiHeader.biSize        = sizeof(BITMAPINFOHEADER);
    bi.bmiHeader.biWidth       = S;
    bi.bmiHeader.biHeight      = -S;   // 自上而下，方便按行列写像素
    bi.bmiHeader.biPlanes      = 1;
    bi.bmiHeader.biBitCount    = 32;
    bi.bmiHeader.biCompression = BI_RGB;

    HDC screen = GetDC(nullptr);
    void* bits = nullptr;
    HBITMAP color = CreateDIBSection(screen, &bi, DIB_RGB_COLORS, &bits, nullptr, 0);
    ReleaseDC(nullptr, screen);
    if (!color || !bits)
        return LoadIconW(nullptr, IDI_APPLICATION);

    auto* px = static_cast<uint32_t*>(bits);
    std::fill_n(px, S * S, 0u);   // 全透明

    // 深蓝圆角方块（#2563EB，内存字节序 B,G,R,A）
    constexpr int x0 = 1, y0 = 1, x1 = S - 2, y1 = S - 2, rad = 7;
    const uint32_t kBlue = 0xFF2563EBu;
    for (int y = y0; y <= y1; ++y) {
        for (int x = x0; x <= x1; ++x) {
            const int cx = std::clamp(x, x0 + rad, x1 - rad);
            const int cy = std::clamp(y, y0 + rad, y1 - rad);
            const int dx = x - cx, dy = y - cy;
            if (dx * dx + dy * dy <= rad * rad)
                px[y * S + x] = kBlue;
        }
    }

    // 白色播放三角 (13,9) (24,16) (13,23)
    auto edge = [](int ax, int ay, int bx, int by, int px, int py) {
        return (px - bx) * (ay - by) - (ax - bx) * (py - by);
    };
    const uint32_t kWhite = 0xFFFFFFFFu;
    for (int y = 8; y <= 24; ++y) {
        for (int x = 12; x <= 25; ++x) {
            const int d1 = edge(13, 9, 24, 16, x, y);
            const int d2 = edge(24, 16, 13, 23, x, y);
            const int d3 = edge(13, 23, 13, 9, x, y);
            const bool hasNeg = (d1 < 0) || (d2 < 0) || (d3 < 0);
            const bool hasPos = (d1 > 0) || (d2 > 0) || (d3 > 0);
            if (!(hasNeg && hasPos))
                px[y * S + x] = kWhite;
        }
    }

    // 单色 AND 掩码：全 0；32bpp 图标的透明度由颜色位图 Alpha 通道决定
    std::vector<BYTE> maskBits(static_cast<size_t>(((S + 31) / 32) * 4 * S), 0);
    HBITMAP mask = CreateBitmap(S, S, 1, 1, maskBits.data());

    ICONINFO ii{};
    ii.fIcon    = TRUE;
    ii.hbmMask  = mask;
    ii.hbmColor = color;
    HICON icon = CreateIconIndirect(&ii);

    DeleteObject(color);
    if (mask) DeleteObject(mask);

    if (!icon) return LoadIconW(nullptr, IDI_APPLICATION);
    return icon;
}

void ShowContextMenu(HWND h)
{
    HMENU menu = CreatePopupMenu();
    AppendMenuW(menu, MF_STRING, IDM_NOTES,  L"打开笔记目录");
    AppendMenuW(menu, MF_STRING, IDM_REPLAY, L"回放");
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(menu, MF_STRING, IDM_EXIT,   L"退出 playback");

    POINT pt{};
    GetCursorPos(&pt);

    // 经典做法：菜单显示前抢一下前台，否则点击菜单外区域时菜单可能不消失
    SetForegroundWindow(h);
    const UINT cmd = static_cast<UINT>(TrackPopupMenuEx(
        menu,
        TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_BOTTOMALIGN,
        pt.x, pt.y, h, nullptr));
    DestroyMenu(menu);
    PostMessageW(h, WM_NULL, 0, 0);

    if (cmd == IDM_NOTES) {
        store::OpenInExplorer(store::NotesDir());
    } else if (cmd == IDM_REPLAY) {
        player::OpenPicker(g_hInst);
    } else if (cmd == IDM_EXIT) {
        // 走主窗 WM_DESTROY：结束进行中的会话、保存笔记、PostQuitMessage
        if (g_hMain && IsWindow(g_hMain))
            DestroyWindow(g_hMain);
    }
}

LRESULT CALLBACK TrayWndProc(HWND h, UINT msg, WPARAM wp, LPARAM lp)
{
    // 资源管理器重启后任务栏会重新广播 TaskbarCreated，需要重新加图标
    if (g_msgTaskbarRestart && msg == g_msgTaskbarRestart) {
        if (!g_added) {
            g_nid.hWnd = h;
            g_added = Shell_NotifyIconW(NIM_ADD, &g_nid) != FALSE;
        }
        return 0;
    }

    switch (msg) {
    case WM_TRAYICON: {
        const UINT mouse = static_cast<UINT>(LOWORD(lp));
        if (mouse == WM_RBUTTONUP || mouse == WM_CONTEXTMENU) {
            ShowContextMenu(h);
        } else if (mouse == WM_LBUTTONDBLCLK) {
            player::OpenPicker(g_hInst);
        }
        return 0;
    }
    case WM_DESTROY:
        return 0;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

} // namespace

// ================= 供主浮层复用的公开菜单 =================

void ShowContextMenuAtCursor()
{
    // 复用托盘宿主窗作为菜单 owner（隐藏窗承载 TrackPopupMenu 最稳）
    if (g_hWnd && IsWindow(g_hWnd))
        ShowContextMenu(g_hWnd);
}

int PickFromMenu(const std::vector<std::wstring>& items)
{
    if (items.empty() || !g_hWnd || !IsWindow(g_hWnd)) return 0;

    constexpr UINT kBase = 3100;
    HMENU menu = CreatePopupMenu();
    for (size_t i = 0; i < items.size(); ++i) {
        AppendMenuW(menu, MF_STRING, kBase + static_cast<UINT>(i), items[i].c_str());
    }

    POINT pt{};
    GetCursorPos(&pt);

    SetForegroundWindow(g_hWnd);
    const UINT cmd = static_cast<UINT>(TrackPopupMenuEx(
        menu,
        TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_BOTTOMALIGN,
        pt.x, pt.y, g_hWnd, nullptr));
    DestroyMenu(menu);
    PostMessageW(g_hWnd, WM_NULL, 0, 0);

    if (cmd >= kBase && cmd < kBase + items.size())
        return static_cast<int>(cmd - kBase) + 1;   // 转成 1 基序号
    return 0;
}

bool Init(HINSTANCE hInst, HWND hMain)
{
    g_hInst = hInst;
    g_hMain = hMain;
    g_msgTaskbarRestart = RegisterWindowMessageW(L"TaskbarCreated");

    WNDCLASSEXW wc{};
    wc.cbSize        = sizeof(wc);
    wc.lpfnWndProc   = TrayWndProc;
    wc.hInstance     = hInst;
    wc.lpszClassName = L"PlaybackTrayHost";
    RegisterClassExW(&wc);   // 已注册时返回失败，忽略即可

    // 永不 ShowWindow 的普通顶层窗（比 HWND_MESSAGE 对弹出菜单更稳妥）
    g_hWnd = CreateWindowExW(0, L"PlaybackTrayHost", L"playback-tray",
                             WS_OVERLAPPED, 0, 0, 0, 0,
                             nullptr, nullptr, hInst, nullptr);
    if (!g_hWnd) return false;

    g_icon = CreateTrayIcon();

    g_nid = NOTIFYICONDATAW{};
    g_nid.cbSize           = sizeof(g_nid);
    g_nid.hWnd             = g_hWnd;
    g_nid.uID              = TRAY_UID;
    g_nid.uFlags           = NIF_ICON | NIF_MESSAGE | NIF_TIP;
    g_nid.uCallbackMessage = WM_TRAYICON;
    g_nid.hIcon            = g_icon;
    wcscpy_s(g_nid.szTip, L"playback —— PPT 批注与回放");

    g_added = Shell_NotifyIconW(NIM_ADD, &g_nid) != FALSE;
    return g_added;
}

void Shutdown()
{
    if (g_added) {
        Shell_NotifyIconW(NIM_DELETE, &g_nid);
        g_added = false;
    }
    if (g_hWnd && IsWindow(g_hWnd)) {
        DestroyWindow(g_hWnd);
    }
    g_hWnd = nullptr;
    if (g_icon) {
        DestroyIcon(g_icon);
        g_icon = nullptr;
    }
    g_hMain = nullptr;
}

} // namespace tray
