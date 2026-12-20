// capture.cpp —— GDI 抓帧 + WIC 编码（高清 PNG / 兼容 JPEG）
#ifndef NOMINMAX
#define NOMINMAX
#endif

#include "capture.h"

#include <wincodec.h>
#include <wrl/client.h>

#include <algorithm>
#include <string>

#pragma comment(lib, "windowscodecs.lib")
#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "oleaut32.lib")
#pragma comment(lib, "gdi32.lib")
#pragma comment(lib, "user32.lib")

#ifndef PW_RENDERFULLCONTENT
#define PW_RENDERFULLCONTENT 0x00000002
#endif

using Microsoft::WRL::ComPtr;

namespace {

// 一块 32 位顶向下 DIB，选进兼容 DC 供 GDI 绘制
struct DibFrame
{
    HDC     dc = nullptr;
    HBITMAP bmp = nullptr;
    HBITMAP oldBmp = nullptr;
    void*   bits = nullptr;
    int     w = 0, h = 0;

    ~DibFrame()
    {
        if (oldBmp && dc) SelectObject(dc, oldBmp);
        if (bmp) DeleteObject(bmp);
        if (dc) DeleteDC(dc);
    }
};

bool CreateDib(HDC refDc, int w, int h, DibFrame& d)
{
    d.w = w;
    d.h = h;
    d.dc = CreateCompatibleDC(refDc);
    if (!d.dc) return false;

    BITMAPINFO bi{};
    bi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bi.bmiHeader.biWidth = w;
    bi.bmiHeader.biHeight = -h;   // 负值 = 顶向下，和屏幕坐标方向一致
    bi.bmiHeader.biPlanes = 1;
    bi.bmiHeader.biBitCount = 32;
    bi.bmiHeader.biCompression = BI_RGB;

    d.bmp = CreateDIBSection(d.dc, &bi, DIB_RGB_COLORS, &d.bits, nullptr, 0);
    if (!d.bmp) return false;
    d.oldBmp = static_cast<HBITMAP>(SelectObject(d.dc, d.bmp));
    return true;
}

// PrintWindow 在部分硬件加速窗口上会“成功”但给出全黑位图，采样判断一下
bool LooksNearBlack(const DibFrame& d)
{
    if (!d.bits || d.w <= 0 || d.h <= 0) return true;
    const unsigned char* p = static_cast<const unsigned char*>(d.bits);
    const int stride = d.w * 4;
    const int stepX = std::max(1, d.w / 48);
    const int stepY = std::max(1, d.h / 32);

    long sum = 0;
    long cnt = 0;
    for (int y = 0; y < d.h; y += stepY) {
        const unsigned char* row = p + static_cast<size_t>(y) * stride;
        for (int x = 0; x < d.w; x += stepX) {
            const unsigned char* q = row + static_cast<size_t>(x) * 4;
            sum += q[0] + q[1] + q[2];   // B,G,R
            ++cnt;
        }
    }
    if (cnt == 0) return true;
    return (sum / cnt) < 12;   // 每像素三通道总和均值，正常幻灯片远高于此
}

bool EndsWithNoCase(const std::wstring& s, const wchar_t* suffix)
{
    const size_t n = wcslen(suffix);
    if (s.size() < n) return false;
    return _wcsicmp(s.c_str() + s.size() - n, suffix) == 0;
}

// 统一编码出口：.png 走无损高清，其余按高质量 JPEG（兼容旧调用/旧会话）
bool EncodeFrame(HBITMAP src, int srcW, int srcH, int targetW, const std::wstring& path)
{
    const bool png = EndsWithNoCase(path, L".png");

    ComPtr<IWICImagingFactory> fac;
    HRESULT hr = CoCreateInstance(CLSID_WICImagingFactory, nullptr, CLSCTX_INPROC_SERVER,
                                  IID_PPV_ARGS(&fac));
    if (FAILED(hr) || !fac) return false;

    ComPtr<IWICStream> stream;
    if (FAILED(fac->CreateStream(&stream))) return false;
    if (FAILED(stream->InitializeFromFilename(path.c_str(), GENERIC_WRITE))) return false;

    ComPtr<IWICBitmapEncoder> enc;
    const GUID& container = png ? GUID_ContainerFormatPng : GUID_ContainerFormatJpeg;
    if (FAILED(fac->CreateEncoder(container, nullptr, &enc))) return false;
    if (FAILED(enc->Initialize(stream.Get(), WICBitmapEncoderNoCache))) return false;

    ComPtr<IWICBitmapFrameEncode> frame;
    ComPtr<IPropertyBag2> bag;
    if (FAILED(enc->CreateNewFrame(&frame, &bag))) return false;

    // JPEG 给高质量档；PNG 无损，不需要质量属性
    if (!png && bag) {
        PROPBAG2 opt{};
        opt.pstrName = const_cast<LPOLESTR>(L"ImageQuality");
        VARIANT v;
        VariantInit(&v);
        v.vt = VT_R4;
        v.fltVal = 0.92f;
        bag->Write(1, &opt, &v);
        VariantClear(&v);
    }
    if (FAILED(frame->Initialize(bag.Get()))) return false;

    ComPtr<IWICBitmap> raw;
    // 屏幕 DIB 的 alpha 通道无意义，必须 IgnoreAlpha，否则播放器可能按全透明解码
    if (FAILED(fac->CreateBitmapFromHBITMAP(src, nullptr, WICBitmapIgnoreAlpha, &raw)))
        return false;

    ComPtr<IWICBitmapSource> source = raw;
    if (targetW > 0 && srcW > targetW) {
        const int outH = std::max(1, MulDiv(srcH, targetW, srcW));
        ComPtr<IWICBitmapScaler> scaler;
        if (SUCCEEDED(fac->CreateBitmapScaler(&scaler)) &&
            SUCCEEDED(scaler->Initialize(raw.Get(), targetW, outH,
                                         WICBitmapInterpolationModeFant))) {
            source = scaler;
        }
    }

    // 显式转到各编码器稳吃的像素格式，避免 32bppBGR 在 PNG/JPEG 上的兼容差异
    ComPtr<IWICFormatConverter> cv;
    const WICPixelFormatGUID dstFmt =
        png ? GUID_WICPixelFormat32bppBGRA : GUID_WICPixelFormat24bppBGR;
    if (SUCCEEDED(fac->CreateFormatConverter(&cv)) &&
        SUCCEEDED(cv->Initialize(source.Get(), dstFmt, WICBitmapDitherTypeNone,
                                 nullptr, 0.0, WICBitmapPaletteTypeCustom))) {
        source = cv;
    }

    if (FAILED(frame->WriteSource(source.Get(), nullptr))) return false;
    if (FAILED(frame->Commit())) return false;
    if (FAILED(enc->Commit())) return false;
    return true;
}

} // namespace

namespace cap {

bool CaptureWindow(HWND hwnd, const RECT& rc, const std::wstring& path, int targetWidth)
{
    if (!hwnd || IsRectEmpty(&rc)) return false;
    const int w = rc.right - rc.left;
    const int h = rc.bottom - rc.top;
    if (w <= 0 || h <= 0) return false;

    HDC screen = GetDC(nullptr);
    bool ok = false;
    {
        DibFrame d;
        if (CreateDib(screen, w, h, d)) {
            const BOOL pw = PrintWindow(hwnd, d.dc, PW_RENDERFULLCONTENT);
            if (pw && !LooksNearBlack(d))
                ok = EncodeFrame(d.bmp, w, h, targetWidth, path);
        }
    }
    ReleaseDC(nullptr, screen);
    return ok;
}

bool CaptureScreen(const RECT& rc, const std::wstring& path, int targetWidth)
{
    if (IsRectEmpty(&rc)) return false;
    const int w = rc.right - rc.left;
    const int h = rc.bottom - rc.top;
    if (w <= 0 || h <= 0) return false;

    HDC screen = GetDC(nullptr);
    bool ok = false;
    {
        DibFrame d;
        if (CreateDib(screen, w, h, d)) {
            if (BitBlt(d.dc, 0, 0, w, h, screen, rc.left, rc.top,
                       SRCCOPY | CAPTUREBLT)) {
                ok = EncodeFrame(d.bmp, w, h, targetWidth, path);
            }
        }
    }
    ReleaseDC(nullptr, screen);
    return ok;
}

} // namespace cap
