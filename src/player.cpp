// player.cpp —— 课后独立回放窗口与会话选择器
//
// 选择器是标准 ListView 报表；回放窗用独立的 ID2D1HwndRenderTarget 自绘，
// 与主浮层的 DirectComposition 路径互不干扰。关键帧经 WIC 按需解码，
// 笔迹复用 freehand.cpp 的同一套轮廓算法，保证和上课时观感一致。
#ifndef NOMINMAX
#define NOMINMAX
#endif

#include "player.h"

#include "session.h"
#include "store.h"
#include "freehand.h"

#include <windowsx.h>
#include <d2d1_3.h>
#include <dwrite.h>
#include <wincodec.h>
#include <wrl/client.h>
#include <commctrl.h>

#include <algorithm>
#include <cstdio>
#include <string>
#include <vector>

#pragma comment(lib, "d2d1.lib")
#pragma comment(lib, "dwrite.lib")
#pragma comment(lib, "windowscodecs.lib")
#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "comctl32.lib")
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "gdi32.lib")

using Microsoft::WRL::ComPtr;

namespace player {

namespace {

// 两个窗口共用的工厂（几何缓存挂在 Stroke 上，必须来自同一个 D2D 工厂）
ComPtr<ID2D1Factory1>  g_pf;
ComPtr<IDWriteFactory> g_dw;
ComPtr<IWICImagingFactory> g_wic;
HFONT g_font = nullptr;

void EnsureFactories()
{
    if (!g_pf) {
        D2D1_FACTORY_OPTIONS fo{};
        D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, __uuidof(ID2D1Factory1),
                         &fo, reinterpret_cast<void**>(g_pf.GetAddressOf()));
    }
    if (!g_dw) {
        DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory),
                            reinterpret_cast<IUnknown**>(g_dw.GetAddressOf()));
    }
    if (!g_wic) {
        CoCreateInstance(CLSID_WICImagingFactory, nullptr, CLSCTX_INPROC_SERVER,
                         IID_PPV_ARGS(&g_wic));
    }
    if (!g_font) {
        g_font = CreateFontW(-15, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
                             DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                             CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
                             L"Microsoft YaHei UI");
    }
}

void MakeTextFormat(float size, IDWriteTextFormat** out, bool center = true)
{
    if (!g_dw || !out) return;
    *out = nullptr;
    g_dw->CreateTextFormat(L"Microsoft YaHei UI", nullptr,
                           DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STYLE_NORMAL,
                           DWRITE_FONT_STRETCH_NORMAL, size, L"zh-cn", out);
    if (*out && center) {
        (*out)->SetTextAlignment(DWRITE_TEXT_ALIGNMENT_CENTER);
        (*out)->SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_CENTER);
    }
}

std::wstring FormatTime(float ms)
{
    int total = static_cast<int>(std::max(0.f, ms) / 1000.f + 0.5f);
    wchar_t b[16];
    swprintf_s(b, L"%02d:%02d", total / 60, total % 60);
    return b;
}

void UnixToLocalSystem(std::int64_t sec, SYSTEMTIME* st)
{
    ULARGE_INTEGER u;
    u.QuadPart = static_cast<ULONGLONG>(sec) * 10000000ULL + 116444736000000000ULL;
    FILETIME ft{ u.LowPart, u.HighPart }, lft;
    FileTimeToLocalFileTime(&ft, &lft);
    FileTimeToSystemTime(&lft, st);
}

// ================================================================ 回放窗

struct PlayerState
{
    sess::Session ses;
    std::wstring  dir;
    double dur = 0.0;
    double pos = 0.0;
    bool   playing = true;
    int    speedIdx = 0;
    ULONGLONG lastTick = 0;

    ComPtr<ID2D1HwndRenderTarget> rt;
    ComPtr<ID2D1SolidColorBrush>  brush;
    ComPtr<IDWriteTextFormat>     tf;
    ComPtr<IDWriteTextFormat>     tfSm;

    int frameIdx = -2;
    ComPtr<ID2D1Bitmap> frameBmp;

    bool dragging = false;

    // 真全屏（无边框弹出窗覆盖整个显示器）。进入前保存样式与窗口位置，退出还原。
    bool fullscreen = false;
    LONG savedStyle = 0;
    WINDOWPLACEMENT savedWp{};
};

// 一帧内所有可点区域的统一几何描述，绘制与命中测试共用同一份布局，避免错位
struct PlayerGeom
{
    D2D1_RECT_F video{};
    D2D1_RECT_F bar{};
    D2D1_RECT_F btnPlay{};
    D2D1_RECT_F btnAgain{};
    D2D1_RECT_F btnSpeed{};
    D2D1_RECT_F btnFs{};
    D2D1_RECT_F track{};
    D2D1_RECT_F timeRc{};
};

const wchar_t* kSpeedLabel[] = { L"1×", L"2×", L"4×", L"8×" };
const double   kSpeedValue[] = { 1.0, 2.0, 4.0, 8.0 };

D2D1_RECT_F Rc(float l, float t, float r, float b) { return D2D1::RectF(l, t, r, b); }

void LoadCurrentFrame(PlayerState* st)
{
    int want = -1;
    for (const auto& e : st->ses.events) {
        if (e.kind != 2) continue;
        if (e.t <= st->pos) want = e.frame;
        else break;
    }
    if (want == st->frameIdx) return;

    st->frameIdx = want;
    st->frameBmp.Reset();
    if (want <= 0 || !st->rt || !g_wic) return;

    // 新版关键帧是高清 PNG；2026-12-20 之前的旧会话是 JPG，按序号两种扩展名都找
    std::wstring path;
    static const wchar_t* kExts[2] = { L".png", L".jpg" };
    for (const wchar_t* ext : kExts) {
        wchar_t name[40];
        swprintf_s(name, L"\\frames\\f%06d%s", want, ext);
        std::wstring cand = st->dir + name;
        if (GetFileAttributesW(cand.c_str()) != INVALID_FILE_ATTRIBUTES) {
            path = std::move(cand);
            break;
        }
    }
    if (path.empty()) return;

    ComPtr<IWICBitmapDecoder> dec;
    if (FAILED(g_wic->CreateDecoderFromFilename(path.c_str(), nullptr, GENERIC_READ,
                                                WICDecodeMetadataCacheOnLoad, &dec)))
        return;
    ComPtr<IWICBitmapFrameDecode> frame;
    if (FAILED(dec->GetFrame(0, &frame))) return;
    ComPtr<IWICFormatConverter> cv;
    if (FAILED(g_wic->CreateFormatConverter(&cv))) return;
    if (FAILED(cv->Initialize(frame.Get(), GUID_WICPixelFormat32bppPBGRA,
                              WICBitmapDitherTypeNone, nullptr, 0.0,
                              WICBitmapPaletteTypeCustom)))
        return;
    st->rt->CreateBitmapFromWicBitmap(cv.Get(), nullptr, &st->frameBmp);
}

// 与 main.cpp 的 DrawStroke 同一套逻辑，只是渲染目标换成回放窗
void DrawPlayerStroke(PlayerState* st, Stroke& s, double localT)
{
    if (s.pts.empty() || !st->rt || !st->brush) return;
    // 橡皮不作为彩色笔迹直接画；含橡皮的会话由 DrawPlayerInk 走几何布尔减
    if (s.mode == PenMode::Eraser) return;
    auto* rt = st->rt.Get();
    auto* br = st->brush.Get();

    size_t n = s.pts.size();
    bool partial = false;
    if (localT >= 0) {
        n = 0;
        while (n < s.pts.size() && s.pts[n].t <= localT) ++n;
        if (n == 0) return;
        partial = n < s.pts.size();
    }

    if (n == 1) {
        br->SetColor(s.color);
        rt->FillEllipse(D2D1::Ellipse(D2D1::Point2F(s.pts[0].x, s.pts[0].y),
                                      std::max(0.8f, s.base * 0.5f),
                                      std::max(0.8f, s.base * 0.5f)), br);
        return;
    }

    const FhOptions opt = MakeInkOptions(s.base, s.mode == PenMode::Hard);
    if (partial) {
        ComPtr<ID2D1PathGeometry> g = BuildFreehand(g_pf.Get(), s.pts.data(), n, opt);
        if (g) { br->SetColor(s.color); rt->FillGeometry(g.Get(), br); }
        return;
    }

    if (s.geoDirty || !s.geo) {
        s.geo = BuildFreehand(g_pf.Get(), s.pts.data(), s.pts.size(), opt);
        s.geoDirty = false;
    }
    if (s.geo) { br->SetColor(s.color); rt->FillGeometry(s.geo.Get(), br); }
}

// 该笔在当前播放时刻应显示到第几个采样点（截断规则与 DrawPlayerStroke 完全一致）
size_t PlayerVisibleCount(const Stroke& s, double pos)
{
    const double localT = pos - static_cast<double>(s.t0);
    if (localT < 0) return s.pts.size();
    size_t n = 0;
    while (n < s.pts.size() && s.pts[n].t <= localT) ++n;
    return n;
}

// 普通笔迹“当前可见前缀”的填充几何：单点用与 DrawPlayerStroke 相同半径的圆，
// 多点前缀走轮廓算法；整条已出现时复用 Stroke.geo 缓存。
ComPtr<ID2D1Geometry> PlayerPenGeom(Stroke& s, size_t n)
{
    if (n == 0) return nullptr;
    auto* f = g_pf.Get();

    if (n == 1) {
        const float r = std::max(0.8f, s.base * 0.5f);
        ComPtr<ID2D1EllipseGeometry> e;
        if (SUCCEEDED(f->CreateEllipseGeometry(
                D2D1::Ellipse(D2D1::Point2F(s.pts[0].x, s.pts[0].y), r, r), &e)))
            return e;
        return nullptr;
    }

    const FhOptions opt = MakeInkOptions(s.base, s.mode == PenMode::Hard);
    if (n == s.pts.size()) {
        if (s.geoDirty || !s.geo) {
            s.geo = BuildFreehand(f, s.pts.data(), s.pts.size(), opt);
            s.geoDirty = false;
        }
        return s.geo;
    }
    return BuildFreehand(f, s.pts.data(), n, opt);
}

// 橡皮擦“当前可见前缀”的圆头走廊几何；整条已出现时复用缓存
ComPtr<ID2D1Geometry> PlayerEraserGeom(Stroke& s, size_t n)
{
    if (n == 0) return nullptr;
    if (n == s.pts.size()) {
        if (s.geoDirty || !s.geo) {
            s.geo = BuildEraserGeometry(g_pf.Get(), s.pts.data(), s.pts.size(), s.base);
            s.geoDirty = false;
        }
        return s.geo;
    }
    return BuildEraserGeometry(g_pf.Get(), s.pts.data(), n, s.base);
}

// 按播放时刻绘制全部已出现笔迹。无橡皮的会话严格走旧的逐笔生长路径（零回归）；
// 含橡皮时按会话顺序反向累积“截至当前时刻已出现的橡皮走廊”掩码，对每支普通笔做
// EXCLUDE，保证后写的橡皮只擦它之前的墨迹，且播放进度同时约束笔与橡皮的前缀长度。
// 调用前需已在 RT 上设好会话坐标 -> 视频矩形的变换。
void DrawPlayerInk(PlayerState* st)
{
    auto& all = st->ses.strokes;

    bool hasEraser = false;
    for (const Stroke& s : all) {
        if (st->pos + 0.5 < s.t0) continue;
        if (s.mode == PenMode::Eraser) { hasEraser = true; break; }
    }

    if (!hasEraser) {
        for (auto& s : all) {
            if (st->pos + 0.5 < s.t0) continue;
            DrawPlayerStroke(st, s, st->pos - static_cast<double>(s.t0));
        }
        return;
    }

    struct Item { size_t idx; size_t n; };
    std::vector<Item> items;
    items.reserve(all.size());
    for (size_t i = 0; i < all.size(); ++i) {
        Stroke& s = all[i];
        if (st->pos + 0.5 < s.t0) continue;
        const size_t n = PlayerVisibleCount(s, st->pos);
        if (n > 0) items.push_back({ i, n });
    }

    const size_t m = items.size();
    std::vector<ComPtr<ID2D1Geometry>> vis(m);
    ComPtr<ID2D1Geometry> mask;

    for (size_t k = m; k-- > 0;) {
        Stroke& s = all[items[k].idx];
        const size_t n = items[k].n;
        if (s.mode == PenMode::Eraser) {
            ComPtr<ID2D1Geometry> eg = PlayerEraserGeom(s, n);
            if (eg)
                mask = CombineGeom(g_pf.Get(), mask.Get(), eg.Get(), D2D1_COMBINE_MODE_UNION);
        } else {
            ComPtr<ID2D1Geometry> cover = PlayerPenGeom(s, n);
            if (mask && cover)
                vis[k] = CombineGeom(g_pf.Get(), cover.Get(), mask.Get(),
                                     D2D1_COMBINE_MODE_EXCLUDE);
            else
                vis[k] = cover;
        }
    }

    auto* rt = st->rt.Get();
    auto* br = st->brush.Get();
    for (size_t k = 0; k < m; ++k) {
        if (!vis[k]) continue;
        Stroke& s = all[items[k].idx];
        br->SetColor(s.color);
        rt->FillGeometry(vis[k].Get(), br);
    }
}

// 视频按比例铺满整个客户区（四周仅留窄边），控制条作为半透明胶囊悬浮在画面底部
// 之上，不再单独占一条布局高度——最大化/全屏时同理，控件始终浮在批注回放上面。
void PlayerLayout(HWND h, PlayerState* st, PlayerGeom& g)
{
    RECT cr{};
    GetClientRect(h, &cr);
    const float W = static_cast<float>(cr.right);
    const float H = static_cast<float>(cr.bottom);

    const float W0 = st->ses.h.screenW > 0 ? static_cast<float>(st->ses.h.screenW) : 1920.f;
    const float H0 = st->ses.h.screenH > 0 ? static_cast<float>(st->ses.h.screenH) : 1080.f;

    const float margin = 10.f;
    const float availW = std::max(1.f, W - margin * 2.f);
    const float availH = std::max(1.f, H - margin * 2.f);
    const float sc = std::min(availW / W0, availH / H0);
    const float vw = W0 * sc, vh = H0 * sc;
    g.video = Rc((W - vw) * 0.5f, (H - vh) * 0.5f,
                 (W + vw) * 0.5f, (H + vh) * 0.5f);

    // 悬浮控制胶囊：水平居中、距底 14px，宽度随窗口伸缩但封顶 760
    const float barH = 52.f;
    const float barW = std::min(760.f, std::max(360.f, W - 28.f));
    g.bar = Rc((W - barW) * 0.5f, H - barH - 14.f,
               (W + barW) * 0.5f, H - 14.f);

    const float pad = 14.f, gap = 10.f, bh = 34.f;
    const float by0 = g.bar.top + (barH - bh) * 0.5f;
    const float by1 = by0 + bh;

    float x = g.bar.left + pad;
    g.btnPlay  = Rc(x, by0, x + 64.f, by1); x += 64.f + gap;
    g.btnAgain = Rc(x, by0, x + 54.f, by1); x += 54.f + gap;
    g.btnSpeed = Rc(x, by0, x + 54.f, by1); x += 54.f + gap;

    g.btnFs   = Rc(g.bar.right - pad - 76.f, by0, g.bar.right - pad, by1);
    g.timeRc  = Rc(g.btnFs.left - gap - 104.f, by0, g.btnFs.left - gap, by1);
    g.track   = Rc(x, g.bar.top + barH * 0.5f - 5.f,
                   g.timeRc.left - gap, g.bar.top + barH * 0.5f + 5.f);
}

// 无边框全屏弹出窗覆盖当前显示器；再次调用还原进入前的样式与窗口位置。
void ToggleFullscreen(HWND h, PlayerState* st)
{
    if (!st) return;

    if (!st->fullscreen) {
        st->savedStyle = GetWindowLongW(h, GWL_STYLE);
        st->savedWp.length = sizeof(st->savedWp);
        GetWindowPlacement(h, &st->savedWp);

        MONITORINFO mi{};
        mi.cbSize = sizeof(mi);
        HMONITOR mon = MonitorFromWindow(h, MONITOR_DEFAULTTONEAREST);
        GetMonitorInfoW(mon, &mi);

        SetWindowLongW(h, GWL_STYLE, WS_POPUP | WS_VISIBLE);
        SetWindowPos(h, HWND_TOPMOST,
                     mi.rcMonitor.left, mi.rcMonitor.top,
                     mi.rcMonitor.right - mi.rcMonitor.left,
                     mi.rcMonitor.bottom - mi.rcMonitor.top,
                     SWP_FRAMECHANGED | SWP_SHOWWINDOW);
        st->fullscreen = true;
    } else {
        SetWindowLongW(h, GWL_STYLE, st->savedStyle);
        SetWindowPlacement(h, &st->savedWp);
        SetWindowPos(h, HWND_NOTOPMOST, 0, 0, 0, 0,
                     SWP_NOMOVE | SWP_NOSIZE | SWP_FRAMECHANGED | SWP_SHOWWINDOW);
        st->fullscreen = false;
    }
    InvalidateRect(h, nullptr, FALSE);
}

bool Hit(const D2D1_RECT_F& r, int x, int y)
{
    return x >= r.left && x <= r.right && y >= r.top && y <= r.bottom;
}

void FillRound(PlayerState* st, const D2D1_RECT_F& r, const D2D1_COLOR_F& c, float rad)
{
    st->brush->SetColor(c);
    st->rt->FillRoundedRectangle(D2D1::RoundedRect(r, rad, rad), st->brush.Get());
}

void DrawText(PlayerState* st, const wchar_t* s, const D2D1_RECT_F& r,
              const D2D1_COLOR_F& c, IDWriteTextFormat* f)
{
    st->brush->SetColor(c);
    st->rt->DrawTextW(s, static_cast<UINT32>(wcslen(s)), f, r, st->brush.Get());
}

void RenderPlayer(HWND h)
{
    auto* st = reinterpret_cast<PlayerState*>(GetWindowLongPtrW(h, GWLP_USERDATA));
    if (!st || !st->rt) return;

    PlayerGeom g;
    PlayerLayout(h, st, g);
    const D2D1_RECT_F& video = g.video;
    const D2D1_RECT_F& bp = g.btnPlay;
    const D2D1_RECT_F& ba = g.btnAgain;
    const D2D1_RECT_F& bs = g.btnSpeed;
    const D2D1_RECT_F& bf = g.btnFs;
    const D2D1_RECT_F& track = g.track;
    const D2D1_RECT_F& timeRc = g.timeRc;

    st->rt->BeginDraw();
    st->rt->Clear(D2D1::ColorF(0.055f, 0.055f, 0.07f, 1.f));

    // ---- 视频/关键帧区域
    FillRound(st, video, D2D1::ColorF(0, 0, 0, 1.f), 4.f);
    LoadCurrentFrame(st);
    if (st->frameBmp) {
        st->rt->DrawBitmap(st->frameBmp.Get(), video, 1.f,
                           D2D1_BITMAP_INTERPOLATION_MODE_LINEAR, nullptr);
    } else {
        DrawText(st, L"本会话没有关键帧画面（可能由旧版本录制），下方为笔迹回放",
                 video, D2D1::ColorF(1, 1, 1, 0.55f), st->tfSm.Get());
    }

    // ---- 笔迹：会话坐标 -> video 矩形的等比缩放变换
    const float W0 = st->ses.h.screenW > 0 ? static_cast<float>(st->ses.h.screenW) : 1920.f;
    const float H0 = st->ses.h.screenH > 0 ? static_cast<float>(st->ses.h.screenH) : 1080.f;
    const float scale = (video.right - video.left) / W0;
    D2D1_MATRIX_3X2_F xf = D2D1::Matrix3x2F::Scale(scale, scale, D2D1::Point2F(0, 0));
    xf._31 = video.left;
    xf._32 = video.top;
    st->rt->SetTransform(xf);
    DrawPlayerInk(st);
    st->rt->SetTransform(D2D1::Matrix3x2F::Identity());

    // 视频边框
    st->brush->SetColor(D2D1::ColorF(1, 1, 1, 0.14f));
    st->rt->DrawRectangle(video, st->brush.Get(), 1.f);

    // ---- 左上角：PPT 进度（页码 + 动画步骤）
    int page = 0, click = 0;
    for (const auto& e : st->ses.events) {
        if (e.kind == 1 && e.t <= st->pos) { page = e.page; click = e.click; }
        else if (e.kind == 1) break;
    }
    wchar_t chip[96];
    if (page > 0)
        swprintf_s(chip, L"第 %d 页 · 动画步骤 %d", page, click);
    else
        wcscpy_s(chip, L"PPT 进度未知");
    const D2D1_RECT_F chipR = Rc(video.left + 12.f, video.top + 10.f,
                                 video.left + 230.f, video.top + 42.f);
    FillRound(st, chipR, D2D1::ColorF(0, 0, 0, 0.55f), 8.f);
    DrawText(st, chip, chipR, D2D1::ColorF(1, 1, 1, 0.95f), st->tfSm.Get());

    // ---- 悬浮控制条：半透明胶囊浮在画面/批注之上，不挤占视频布局
    FillRound(st, g.bar, D2D1::ColorF(0.06f, 0.06f, 0.08f, 0.72f), 14.f);
    st->brush->SetColor(D2D1::ColorF(1, 1, 1, 0.16f));
    st->rt->DrawRoundedRectangle(
        D2D1::RoundedRect(g.bar, 14.f, 14.f), st->brush.Get(), 1.f);

    const bool playing = st->playing;
    FillRound(st, bp, D2D1::ColorF(1, 1, 1, playing ? 0.22f : 0.12f), 8.f);
    DrawText(st, playing ? L"暂停" : L"播放", bp, D2D1::ColorF(1, 1, 1, 0.95f), st->tf.Get());

    FillRound(st, ba, D2D1::ColorF(1, 1, 1, 0.12f), 8.f);
    DrawText(st, L"重播", ba, D2D1::ColorF(1, 1, 1, 0.95f), st->tf.Get());

    FillRound(st, bs, D2D1::ColorF(1, 1, 1, 0.12f), 8.f);
    DrawText(st, kSpeedLabel[st->speedIdx], bs, D2D1::ColorF(1, 1, 1, 0.95f), st->tf.Get());

    FillRound(st, bf, D2D1::ColorF(1, 1, 1, st->fullscreen ? 0.22f : 0.12f), 8.f);
    DrawText(st, st->fullscreen ? L"退出全屏" : L"全屏", bf,
             D2D1::ColorF(1, 1, 1, 0.95f), st->tfSm.Get());

    // 进度槽 + 已播放段
    FillRound(st, track, D2D1::ColorF(1, 1, 1, 0.18f), 6.f);
    if (st->dur > 0) {
        const float frac = static_cast<float>(std::clamp(st->pos / st->dur, 0.0, 1.0));
        D2D1_RECT_F fill = track;
        fill.right = track.left + (track.right - track.left) * frac;
        if (fill.right > fill.left + 2.f)
            FillRound(st, fill, D2D1::ColorF(1.f, 0.55f, 0.30f, 0.95f), 6.f);
        st->brush->SetColor(D2D1::ColorF(1, 1, 1, 0.95f));
        const float kx = fill.right;
        st->rt->FillEllipse(D2D1::Ellipse(D2D1::Point2F(kx, (track.top + track.bottom) * 0.5f),
                                          7.f, 7.f), st->brush.Get());
    }

    const std::wstring tl = FormatTime(static_cast<float>(st->pos)) + L" / " +
                            FormatTime(static_cast<float>(st->dur));
    DrawText(st, tl.c_str(), timeRc, D2D1::ColorF(1, 1, 1, 0.85f), st->tfSm.Get());

    st->rt->EndDraw();
}

void SeekFromX(PlayerState* st, const D2D1_RECT_F& track, int x)
{
    if (st->dur <= 0 || track.right <= track.left) return;
    const double f = std::clamp(
        static_cast<double>(x - track.left) / (track.right - track.left), 0.0, 1.0);
    st->pos = f * st->dur;
}

LRESULT CALLBACK PlayerWndProc(HWND h, UINT msg, WPARAM wp, LPARAM lp)
{
    auto* st = reinterpret_cast<PlayerState*>(GetWindowLongPtrW(h, GWLP_USERDATA));

    switch (msg) {
    case WM_CREATE: {
        auto* cs = reinterpret_cast<CREATESTRUCTW*>(lp);
        const std::wstring* dir = static_cast<const std::wstring*>(cs->lpCreateParams);
        auto* ps = new PlayerState();
        ps->dir = *dir;

        const std::wstring pb = ps->dir + L"\\session.pb";
        if (!sess::LoadSession(pb, ps->ses)) {
            delete ps;
            return -1;   // 让 CreateWindow 失败
        }
        if (ps->ses.h.presName.empty()) ps->ses.h.presName = L"未命名文稿";

        ps->dur = ps->ses.h.durationMs;
        for (const auto& e : ps->ses.events) ps->dur = std::max(ps->dur, static_cast<double>(e.t));
        for (const auto& s : ps->ses.strokes) ps->dur = std::max(ps->dur, static_cast<double>(s.tEnd));
        ps->dur = std::max(1000.0, ps->dur) + 300.0;
        ps->lastTick = GetTickCount64();

        RECT cr{};
        GetClientRect(h, &cr);
        if (FAILED(g_pf->CreateHwndRenderTarget(
                D2D1::RenderTargetProperties(),
                D2D1::HwndRenderTargetProperties(h, D2D1::SizeU(cr.right, cr.bottom)),
                &ps->rt))) {
            delete ps;
            return -1;
        }
        ps->rt->CreateSolidColorBrush(D2D1::ColorF(1, 1, 1, 1), &ps->brush);
        MakeTextFormat(17.f, &ps->tf);
        MakeTextFormat(14.f, &ps->tfSm);

        SetWindowLongPtrW(h, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(ps));
        SetTimer(h, 1, 30, nullptr);

        const std::wstring title = L"playback 回放 — " + ps->ses.h.presName;
        SetWindowTextW(h, title.c_str());
        return 0;
    }

    case WM_SIZE:
        if (st && st->rt && LOWORD(lp) > 0 && HIWORD(lp) > 0)
            st->rt->Resize(D2D1::SizeU(LOWORD(lp), HIWORD(lp)));
        return 0;

    case WM_TIMER:
        if (wp == 1 && st) {
            const ULONGLONG now = GetTickCount64();
            double dt = static_cast<double>(now - st->lastTick) / 1000.0;
            st->lastTick = now;
            dt = std::min(dt, 0.1);   // 卡住后不要一次跳一大段
            if (st->playing) {
                st->pos += dt * 1000.0 * kSpeedValue[st->speedIdx];
                if (st->pos >= st->dur) {
                    st->pos = st->dur;
                    st->playing = false;
                }
            }
            InvalidateRect(h, nullptr, FALSE);
        }
        return 0;

    case WM_LBUTTONDOWN: {
        if (!st) return 0;
        const int x = GET_X_LPARAM(lp), y = GET_Y_LPARAM(lp);
        PlayerGeom g;
        PlayerLayout(h, st, g);
        const D2D1_RECT_F& bp = g.btnPlay;
        const D2D1_RECT_F& ba = g.btnAgain;
        const D2D1_RECT_F& bs = g.btnSpeed;
        const D2D1_RECT_F& bf = g.btnFs;
        const D2D1_RECT_F& track = g.track;

        if (Hit(bp, x, y)) {
            if (!st->playing && st->pos >= st->dur - 1.0) st->pos = 0.0;
            st->playing = !st->playing;
            st->lastTick = GetTickCount64();
            InvalidateRect(h, nullptr, FALSE);
            return 0;
        }
        if (Hit(ba, x, y)) {
            st->pos = 0.0;
            st->playing = true;
            st->lastTick = GetTickCount64();
            InvalidateRect(h, nullptr, FALSE);
            return 0;
        }
        if (Hit(bs, x, y)) {
            st->speedIdx = (st->speedIdx + 1) % 4;
            InvalidateRect(h, nullptr, FALSE);
            return 0;
        }
        if (Hit(bf, x, y)) {
            ToggleFullscreen(h, st);
            return 0;
        }
        if (Hit(track, x, y)) {
            st->dragging = true;
            SetCapture(h);
            SeekFromX(st, track, x);
            InvalidateRect(h, nullptr, FALSE);
            return 0;
        }
        return 0;
    }

    case WM_LBUTTONDBLCLK: {
        // 双击画面（避开悬浮控制条）切换全屏，符合常见播放器习惯
        if (!st) break;
        const int x = GET_X_LPARAM(lp), y = GET_Y_LPARAM(lp);
        PlayerGeom g;
        PlayerLayout(h, st, g);
        if (!Hit(g.bar, x, y) && Hit(g.video, x, y)) ToggleFullscreen(h, st);
        return 0;
    }

    case WM_MOUSEMOVE:
        if (st && st->dragging) {
            PlayerGeom g;
            PlayerLayout(h, st, g);
            const int x = GET_X_LPARAM(lp);
            SeekFromX(st, g.track, x);
            InvalidateRect(h, nullptr, FALSE);
        }
        return 0;

    case WM_LBUTTONUP:
        if (st && st->dragging) {
            st->dragging = false;
            ReleaseCapture();
            return 0;
        }
        break;

    case WM_KEYDOWN:
        if (st && wp == VK_SPACE) {
            if (!st->playing && st->pos >= st->dur - 1.0) st->pos = 0.0;
            st->playing = !st->playing;
            st->lastTick = GetTickCount64();
            InvalidateRect(h, nullptr, FALSE);
            return 0;
        }
        if (st && wp == VK_F11) { ToggleFullscreen(h, st); return 0; }
        if (st && wp == VK_ESCAPE && st->fullscreen) { ToggleFullscreen(h, st); return 0; }
        break;

    case WM_PAINT: {
        PAINTSTRUCT ps;
        BeginPaint(h, &ps);
        RenderPlayer(h);
        EndPaint(h, &ps);
        return 0;
    }

    case WM_GETMINMAXINFO: {
        auto* mm = reinterpret_cast<MINMAXINFO*>(lp);
        mm->ptMinTrackSize.x = 760;
        mm->ptMinTrackSize.y = 540;
        return 0;
    }

    case WM_DESTROY:
        KillTimer(h, 1);
        if (st) {
            SetWindowLongPtrW(h, GWLP_USERDATA, 0);
            delete st;
        }
        return 0;
    }

    return DefWindowProcW(h, msg, wp, lp);
}

// ================================================================ 选择器

struct PickerState
{
    std::vector<sess::Summary> items;
    HWND list = nullptr;
};

HWND g_picker = nullptr;

constexpr int IDC_PB_LIST = 2010;
constexpr int IDC_PB_PLAY = 2001;
constexpr int IDC_PB_DIR = 2002;
constexpr int IDC_PB_CLOSE = 2003;

void RefreshPicker(HWND h)
{
    auto* st = reinterpret_cast<PickerState*>(GetWindowLongPtrW(h, GWLP_USERDATA));
    if (!st || !st->list) return;

    st->items = sess::ListSessions(store::NotesDir());
    ListView_DeleteAllItems(st->list);

    int row = 0;
    for (const auto& s : st->items) {
        SYSTEMTIME lt{};
        UnixToLocalSystem(s.h.wallStart, &lt);
        wchar_t when[32];
        swprintf_s(when, L"%04d/%02d/%02d %02d:%02d",
                   lt.wYear, lt.wMonth, lt.wDay, lt.wHour, lt.wMinute);

        const std::wstring dur = FormatTime(s.h.durationMs);
        wchar_t strokes[24], frames[24];
        swprintf_s(strokes, L"%d", s.strokeCount);
        swprintf_s(frames, L"%d", s.frameCount);

        LVITEMW it{};
        it.mask = LVIF_TEXT | LVIF_PARAM;
        it.iItem = row;
        it.iSubItem = 0;
        it.pszText = when;
        it.lParam = row;
        ListView_InsertItem(st->list, &it);
        ListView_SetItemText(st->list, row, 1, const_cast<LPWSTR>(s.h.presName.c_str()));
        ListView_SetItemText(st->list, row, 2, const_cast<LPWSTR>(dur.c_str()));
        ListView_SetItemText(st->list, row, 3, strokes);
        ListView_SetItemText(st->list, row, 4, frames);
        ++row;
    }

    if (row > 0) ListView_SetItemState(st->list, 0, LVIS_SELECTED | LVIS_FOCUSED,
                                       LVIS_SELECTED | LVIS_FOCUSED);
}

int SelectedRow(HWND list)
{
    return ListView_GetNextItem(list, -1, LVNI_SELECTED);
}

LRESULT CALLBACK PickerWndProc(HWND h, UINT msg, WPARAM wp, LPARAM lp)
{
    switch (msg) {
    case WM_CREATE: {
        auto* cs = reinterpret_cast<CREATESTRUCTW*>(lp);
        HINSTANCE hi = cs->hInstance;
        auto* st = new PickerState();
        SetWindowLongPtrW(h, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(st));

        st->list = CreateWindowExW(WS_EX_CLIENTEDGE, WC_LISTVIEWW, L"",
                                   WS_CHILD | WS_VISIBLE | LVS_REPORT | LVS_SINGLESEL |
                                   LVS_SHOWSELALWAYS | WS_TABSTOP,
                                   12, 40, 740, 360, h,
                                   reinterpret_cast<HMENU>(static_cast<INT_PTR>(IDC_PB_LIST)),
                                   hi, nullptr);
        if (st->list) {
            ListView_SetExtendedListViewStyle(st->list,
                LVS_EX_FULLROWSELECT | LVS_EX_GRIDLINES | LVS_EX_DOUBLEBUFFER);

            struct Col { const wchar_t* t; int w; };
            const Col cols[] = {
                { L"上课时间", 140 }, { L"演示文稿", 286 }, { L"时长", 70 },
                { L"笔迹", 60 }, { L"关键帧", 70 }
            };
            for (int i = 0; i < 5; ++i) {
                LVCOLUMNW c{};
                c.mask = LVCF_TEXT | LVCF_WIDTH | LVCF_SUBITEM;
                c.pszText = const_cast<LPWSTR>(cols[i].t);
                c.cx = cols[i].w;
                c.iSubItem = i;
                ListView_InsertColumn(st->list, i, &c);
            }
            SendMessageW(st->list, WM_SETFONT, reinterpret_cast<WPARAM>(g_font), TRUE);
        }

        const wchar_t* labels[] = { L"播放回放", L"打开所在目录", L"关闭" };
        const int ids[] = { IDC_PB_PLAY, IDC_PB_DIR, IDC_PB_CLOSE };
        const int xs[] = { 12, 132, 660 };
        const int ws[] = { 110, 140, 92 };
        for (int i = 0; i < 3; ++i) {
            HWND b = CreateWindowExW(0, L"BUTTON", labels[i],
                                     WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON | WS_TABSTOP,
                                     xs[i], 414, ws[i], 34, h,
                                     reinterpret_cast<HMENU>(static_cast<INT_PTR>(ids[i])),
                                     hi, nullptr);
            SendMessageW(b, WM_SETFONT, reinterpret_cast<WPARAM>(g_font), TRUE);
        }

        HWND hint = CreateWindowExW(0, L"STATIC",
                                    L"选择一次课堂会话（数据保存在安装目录 notes\\ 下，无需录音）：",
                                    WS_CHILD | WS_VISIBLE, 12, 12, 740, 22,
                                    h, nullptr, hi, nullptr);
        SendMessageW(hint, WM_SETFONT, reinterpret_cast<WPARAM>(g_font), TRUE);

        RefreshPicker(h);
        return 0;
    }

    case WM_COMMAND: {
        auto* st = reinterpret_cast<PickerState*>(GetWindowLongPtrW(h, GWLP_USERDATA));
        const int id = LOWORD(wp);
        if (id == IDC_PB_CLOSE) { DestroyWindow(h); return 0; }

        if (!st) break;
        const int sel = SelectedRow(st->list);

        if (id == IDC_PB_PLAY) {
            if (sel < 0 || sel >= static_cast<int>(st->items.size())) {
                MessageBoxW(h, L"列表里还没有可回放的会话。\n正常使用 PowerPoint 放映一次后会自动生成。",
                           L"playback", MB_OK | MB_ICONINFORMATION);
                return 0;
            }
            HINSTANCE hi = reinterpret_cast<HINSTANCE>(GetWindowLongPtrW(h, GWLP_HINSTANCE));
            OpenSession(hi, st->items[sel].dir);
            return 0;
        }
        if (id == IDC_PB_DIR) {
            if (sel >= 0 && sel < static_cast<int>(st->items.size()))
                store::OpenInExplorer(st->items[sel].dir);
            else
                store::OpenInExplorer(store::NotesDir());
            return 0;
        }
        break;
    }

    case WM_NOTIFY: {
        auto* st = reinterpret_cast<PickerState*>(GetWindowLongPtrW(h, GWLP_USERDATA));
        auto* nm = reinterpret_cast<NMHDR*>(lp);
        if (st && nm->idFrom == IDC_PB_LIST &&
            (nm->code == NM_DBLCLK || nm->code == LVN_ITEMACTIVATE)) {
            const int sel = SelectedRow(st->list);
            if (sel >= 0 && sel < static_cast<int>(st->items.size())) {
                HINSTANCE hi = reinterpret_cast<HINSTANCE>(GetWindowLongPtrW(h, GWLP_HINSTANCE));
                OpenSession(hi, st->items[sel].dir);
            }
        }
        return 0;
    }

    case WM_CLOSE:
        DestroyWindow(h);
        return 0;

    case WM_DESTROY:
        if (g_picker == h) g_picker = nullptr;
        if (auto* st = reinterpret_cast<PickerState*>(GetWindowLongPtrW(h, GWLP_USERDATA))) {
            SetWindowLongPtrW(h, GWLP_USERDATA, 0);
            delete st;
        }
        return 0;
    }

    return DefWindowProcW(h, msg, wp, lp);
}

void RegisterPlayerClasses(HINSTANCE hInst)
{
    static bool done = false;
    if (done) return;
    done = true;

    WNDCLASSEXW wc{};
    wc.cbSize = sizeof(wc);
    // CS_DBLCLKS：回放窗双击画面切换全屏；选择器复用同一类样式也无副作用
    wc.style = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
    wc.hInstance = hInst;
    wc.hCursor = LoadCursorW(nullptr, IDC_ARROW);

    wc.lpfnWndProc = PlayerWndProc;
    wc.lpszClassName = L"PlaybackPlayerWnd";
    RegisterClassExW(&wc);

    // 选择器由系统控件构成、自身不画背景，必须给父窗一个背景画刷；否则失焦/最小化
    // 再恢复时父窗背景无人擦除重绘，会变成一片黑。播放器每帧自绘整窗，仍用空画刷。
    wc.hbrBackground = reinterpret_cast<HBRUSH>(COLOR_BTNFACE + 1);
    wc.lpfnWndProc = PickerWndProc;
    wc.lpszClassName = L"PlaybackPickerWnd";
    RegisterClassExW(&wc);

    INITCOMMONCONTROLSEX icc{ sizeof(icc), ICC_LISTVIEW_CLASSES | ICC_STANDARD_CLASSES };
    InitCommonControlsEx(&icc);
}

} // namespace

// ---------------------------------------------------------------- 对外接口

void OpenSession(HINSTANCE hInst, const std::wstring& sessionDir)
{
    EnsureFactories();
    RegisterPlayerClasses(hInst);

    // 统一成绝对路径：选择器给的本就是绝对路径，这里主要兜底命令行 --play 的相对路径
    wchar_t full[MAX_PATH * 2] = {};
    std::wstring dir = sessionDir;
    const DWORD kBuf = static_cast<DWORD>(_countof(full));
    DWORD got = GetFullPathNameW(sessionDir.c_str(), kBuf, full, nullptr);
    if (got > 0 && got < kBuf) dir.assign(full);

    RECT wa{};
    SystemParametersInfoW(SPI_GETWORKAREA, 0, &wa, 0);
    int W = std::min(1280L, wa.right - wa.left - 20);
    int H = std::min(820L, wa.bottom - wa.top - 20);
    const int x = wa.left + ((wa.right - wa.left) - W) / 2;
    const int y = wa.top + ((wa.bottom - wa.top) - H) / 2;

    HWND h = CreateWindowExW(0, L"PlaybackPlayerWnd", L"playback 回放",
                             WS_OVERLAPPEDWINDOW,
                             x, y, W, H, nullptr, nullptr, hInst,
                             const_cast<std::wstring*>(&dir));
    if (h) {
        ShowWindow(h, SW_SHOW);
        UpdateWindow(h);
        SetForegroundWindow(h);
    } else {
        MessageBoxW(nullptr, L"无法打开回放：session.pb 可能已损坏或不存在。",
                    L"playback", MB_OK | MB_ICONWARNING);
    }
}

void OpenPicker(HINSTANCE hInst)
{
    EnsureFactories();
    RegisterPlayerClasses(hInst);

    if (g_picker && IsWindow(g_picker)) {
        RefreshPicker(g_picker);
        // SW_SHOW 不会把最小化的窗口还原；从任务栏/托盘再次打开时必须显式 SW_RESTORE
        if (IsIconic(g_picker))
            ShowWindow(g_picker, SW_RESTORE);
        else
            ShowWindow(g_picker, SW_SHOW);
        // 强制父窗与所有子控件（ListView/按钮）立即整体重绘，杜绝恢复后黑底
        RedrawWindow(g_picker, nullptr, nullptr,
                     RDW_INVALIDATE | RDW_ALLCHILDREN | RDW_ERASE |
                     RDW_UPDATENOW | RDW_FRAME);
        SetForegroundWindow(g_picker);
        return;
    }

    const int W = 780, H = 500;
    RECT wa{};
    SystemParametersInfoW(SPI_GETWORKAREA, 0, &wa, 0);
    const int x = wa.left + ((wa.right - wa.left) - W) / 2;
    const int y = wa.top + ((wa.bottom - wa.top) - H) / 2;

    g_picker = CreateWindowExW(0, L"PlaybackPickerWnd", L"playback —— 回放笔记",
                               WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU | WS_MINIMIZEBOX,
                               x, y, W, H, nullptr, nullptr, hInst, nullptr);
    if (g_picker) {
        ShowWindow(g_picker, SW_SHOW);
        UpdateWindow(g_picker);
        SetForegroundWindow(g_picker);
    }
}

} // namespace player
