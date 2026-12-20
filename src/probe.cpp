// probe.h 会引入 <windows.h>；先关掉 min/max 宏，否则 std::max 会被宏展开成语法错误
#ifndef NOMINMAX
#define NOMINMAX
#endif

#include "probe.h"

#include <oleacc.h>
#include <oleauto.h>

#include <cmath>
#include <string>

// 只读状态，全部经由 IDispatch 的后期绑定调用。
// 这里的三层取属性/取整/取项函数，对应 VBScript 里 obj.Prop / obj.Item(i) 的写法。
namespace {

bool  s_wasShow = false;   // 上一轮是否在放映，只在状态翻转时写日志
int   s_failLog = 0;       // 失败日志限流，避免每 400ms 刷一条
int   s_clickLog = 0;      // GetClickIndex/Count 失败日志单独限流
int   s_lastPage = -1;     // 上次记录的（归一化）页码，只在翻页时写日志

// 取对象属性（PROPERTYGET），结果必须是 VT_DISPATCH
bool GetDisp(IDispatch* d, const wchar_t* name, IDispatch** out)
{
    if (!d) return false;
    *out = nullptr;
    LPOLESTR n = const_cast<LPOLESTR>(name);
    DISPID id = DISPID_UNKNOWN;
    if (FAILED(d->GetIDsOfNames(IID_NULL, &n, 1, LOCALE_USER_DEFAULT, &id)))
        return false;

    DISPPARAMS dp{};
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = d->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET,
                           &dp, &v, nullptr, nullptr);
    if (FAILED(hr) || v.vt != VT_DISPATCH || v.pdispVal == nullptr) {
        VariantClear(&v);
        return false;
    }
    *out = v.pdispVal;   // 引用计数随所有权一起转移给调用方
    return true;
}

// 取字符串属性（VT_BSTR）
bool GetStr(IDispatch* d, const wchar_t* name, std::wstring* out)
{
    if (!d || !out) return false;
    LPOLESTR n = const_cast<LPOLESTR>(name);
    DISPID id = DISPID_UNKNOWN;
    if (FAILED(d->GetIDsOfNames(IID_NULL, &n, 1, LOCALE_USER_DEFAULT, &id)))
        return false;

    DISPPARAMS dp{};
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = d->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET,
                           &dp, &v, nullptr, nullptr);
    if (FAILED(hr)) {
        VariantClear(&v);
        return false;
    }
    bool ok = false;
    if (v.vt == VT_BSTR && v.bstrVal) {
        *out = v.bstrVal;
        ok = true;
    }
    VariantClear(&v);
    return ok;
}

// 取整数属性。PowerPoint 的同类属性会以不同 VT 返回（I4/I2/I1/UI4/R8/R4），得逐个接。
// vtOut 把真实 VT 带回去，读失败时便于查是哪一种形态出了问题。
bool GetInt(IDispatch* d, const wchar_t* name, int* out, VARTYPE* vtOut = nullptr)
{
    if (!d) return false;
    if (vtOut) *vtOut = VT_EMPTY;
    LPOLESTR n = const_cast<LPOLESTR>(name);
    DISPID id = DISPID_UNKNOWN;
    if (FAILED(d->GetIDsOfNames(IID_NULL, &n, 1, LOCALE_USER_DEFAULT, &id)))
        return false;

    DISPPARAMS dp{};
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = d->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET,
                           &dp, &v, nullptr, nullptr);
    bool ok = false;
    if (SUCCEEDED(hr)) {
        if (vtOut) *vtOut = v.vt;
        if (v.vt == VT_I4)      { *out = static_cast<int>(v.lVal);   ok = true; }
        else if (v.vt == VT_I2) { *out = static_cast<int>(v.iVal);   ok = true; }
        else if (v.vt == VT_I1) { *out = static_cast<int>(v.cVal);   ok = true; }
        else if (v.vt == VT_UI4){ *out = static_cast<int>(v.ulVal);  ok = true; }
        else if (v.vt == VT_R8) { *out = static_cast<int>(v.dblVal); ok = true; }
        else if (v.vt == VT_R4) { *out = static_cast<int>(v.fltVal); ok = true; }
    }
    VariantClear(&v);
    return ok;
}

// 调用无参方法取整数（如 SlideShowView.GetClickIndex）。
// 这些成员在类型库里是方法（DISPATCH_METHOD），和上面的属性 get 分开走。
bool CallInt0(IDispatch* d, const wchar_t* name, int* out, HRESULT* hrOut = nullptr)
{
    if (hrOut) *hrOut = E_FAIL;
    if (!d || !out) return false;
    LPOLESTR n = const_cast<LPOLESTR>(name);
    DISPID id = DISPID_UNKNOWN;
    if (FAILED(d->GetIDsOfNames(IID_NULL, &n, 1, LOCALE_USER_DEFAULT, &id)))
        return false;

    DISPPARAMS dp{};
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = d->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT,
                           DISPATCH_METHOD | DISPATCH_PROPERTYGET,
                           &dp, &v, nullptr, nullptr);
    if (hrOut) *hrOut = hr;
    bool ok = false;
    if (SUCCEEDED(hr)) {
        if (v.vt == VT_I4)       { *out = static_cast<int>(v.lVal);   ok = true; }
        else if (v.vt == VT_I2)  { *out = static_cast<int>(v.iVal);   ok = true; }
        else if (v.vt == VT_UI4) { *out = static_cast<int>(v.ulVal);  ok = true; }
        else if (v.vt == VT_R8)  { *out = static_cast<int>(v.dblVal); ok = true; }
        else if (v.vt == VT_R4)  { *out = static_cast<int>(v.fltVal); ok = true; }
    }
    VariantClear(&v);
    return ok;
}

// 取集合项：obj.Item(index)
bool GetItem(IDispatch* d, int index, IDispatch** out)
{
    if (!d) return false;
    *out = nullptr;
    LPOLESTR n = const_cast<LPOLESTR>(L"Item");
    DISPID id = DISPID_UNKNOWN;
    if (FAILED(d->GetIDsOfNames(IID_NULL, &n, 1, LOCALE_USER_DEFAULT, &id)))
        return false;

    VARIANT arg;
    VariantInit(&arg);
    arg.vt = VT_I4;
    arg.lVal = index;
    DISPPARAMS dp{ &arg, nullptr, 1, 0 };

    VARIANT v;
    VariantInit(&v);
    HRESULT hr = d->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT,
                           DISPATCH_METHOD | DISPATCH_PROPERTYGET,
                           &dp, &v, nullptr, nullptr);
    if (FAILED(hr) || v.vt != VT_DISPATCH || !v.pdispVal) {
        VariantClear(&v);
        return false;
    }
    *out = v.pdispVal;
    return true;
}

// 对象类型名，例如 "Application" / "SlideShowWindow"
std::wstring TypeNameOf(IDispatch* d)
{
    if (!d) return L"?";
    ITypeInfo* ti = nullptr;
    if (SUCCEEDED(d->GetTypeInfo(0, LOCALE_USER_DEFAULT, &ti)) && ti) {
        BSTR name = nullptr;
        BSTR doc = nullptr;
        std::wstring r = L"?";
        if (SUCCEEDED(ti->GetDocumentation(MEMBERID_NIL, &name, &doc, nullptr, nullptr)) && name)
            r = name;
        SysFreeString(name);
        SysFreeString(doc);
        ti->Release();
        return r;
    }
    return L"?";
}

// 日志里的 HRESULT 统一写成 0x???????? 形式，方便和文档对照
std::wstring Hex8(unsigned v)
{
    wchar_t b[16] = {};
    swprintf_s(b, L"%08X", v);
    return b;
}

// 调用无参方法（如 SlideShowView.Next / Previous / Exit）
bool CallMethod0(IDispatch* d, const wchar_t* name)
{
    if (!d) return false;
    LPOLESTR n = const_cast<LPOLESTR>(name);
    DISPID id = DISPID_UNKNOWN;
    if (FAILED(d->GetIDsOfNames(IID_NULL, &n, 1, LOCALE_USER_DEFAULT, &id)))
        return false;

    DISPPARAMS dp{};
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = d->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD,
                           &dp, &v, nullptr, nullptr);
    VariantClear(&v);
    return SUCCEEDED(hr);
}

// 调用带一个整型参数的方法（如 SlideShowView.GotoSlide(index)）
bool CallMethodI4(IDispatch* d, const wchar_t* name, int arg)
{
    if (!d) return false;
    LPOLESTR n = const_cast<LPOLESTR>(name);
    DISPID id = DISPID_UNKNOWN;
    if (FAILED(d->GetIDsOfNames(IID_NULL, &n, 1, LOCALE_USER_DEFAULT, &id)))
        return false;

    VARIANT a;
    VariantInit(&a);
    a.vt = VT_I4;
    a.lVal = arg;
    DISPPARAMS dp{};
    dp.rgvarg = &a;
    dp.cArgs = 1;

    VARIANT v;
    VariantInit(&v);
    HRESULT hr = d->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD,
                           &dp, &v, nullptr, nullptr);
    VariantClear(&v);
    return SUCCEEDED(hr);
}

// COM 通道不可用时的兜底：向前台（放映窗）发一个完整击键
void SendKeyTap(WORD vk)
{
    INPUT in[2]{};
    in[0].type = INPUT_KEYBOARD;
    in[0].ki.wVk = vk;
    in[1].type = INPUT_KEYBOARD;
    in[1].ki.wVk = vk;
    in[1].ki.dwFlags = KEYEVENTF_KEYUP;
    SendInput(2, in, sizeof(INPUT));
}

HWND FindTopWindowByClass(const wchar_t* cls)
{
    struct Ctx { const wchar_t* cls; HWND found; } ctx{ cls, nullptr };

    ::EnumWindows([](HWND w, LPARAM lp) -> BOOL {
        Ctx* c = reinterpret_cast<Ctx*>(lp);
        wchar_t buf[128] = {};
        if (::GetClassNameW(w, buf, 128) && lstrcmpiW(buf, c->cls) == 0) {
            c->found = w;
            return FALSE;   // 找到第一个就停
        }
        return TRUE;
    }, reinterpret_cast<LPARAM>(&ctx));

    return ctx.found;
}

// 调用 Slide.Export(FileName, FilterName, ScaleWidth, ScaleHeight) 导出单页 PNG。
// 注意：IDispatch 位置参数在 rgvarg 中必须逆序摆放（最后一个形参位于数组最前）。
bool CallSlideExport(IDispatch* slide, const std::wstring& path, int width, int height)
{
    if (!slide) return false;
    LPOLESTR n = const_cast<LPOLESTR>(L"Export");
    DISPID id = DISPID_UNKNOWN;
    if (FAILED(slide->GetIDsOfNames(IID_NULL, &n, 1, LOCALE_USER_DEFAULT, &id)))
        return false;

    VARIANT args[4]{};
    args[0].vt = VT_I4;   args[0].lVal = height;                          // ScaleHeight
    args[1].vt = VT_I4;   args[1].lVal = width;                           // ScaleWidth
    args[2].vt = VT_BSTR;  args[2].bstrVal = SysAllocString(L"PNG");       // FilterName
    args[3].vt = VT_BSTR;  args[3].bstrVal = SysAllocString(path.c_str()); // FileName

    DISPPARAMS dp{};
    dp.rgvarg = args;
    dp.cArgs = 4;

    VARIANT res;
    VariantInit(&res);
    HRESULT hr = slide->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT,
                               DISPATCH_METHOD, &dp, &res, nullptr, nullptr);
    VariantClear(&res);
    VariantClear(&args[2]);
    VariantClear(&args[3]);

    if (FAILED(hr)) {
        LogLine(L"[probe] Slide.Export 失败 hr=0x" + Hex8(static_cast<unsigned>(hr)) +
                L" path=" + path);
        return false;
    }
    return true;
}

} // namespace

PptProbe::~PptProbe()
{
    Detach();
}

void PptProbe::Detach()
{
    if (m_app) {
        m_app->Release();
        m_app = nullptr;
    }
    m_frame = nullptr;
}

// 走 ROT 挂到已在运行的 PowerPoint 实例。
// 这条通道就是 VBScript 里 GetObject(,"PowerPoint.Application") 用的那条，公开且稳定；
// 实测放映中 AccessibleObjectFromWindow(OBJID_NATIVEOM) 会被 PowerPoint 拒绝（E_FAIL）。
bool PptProbe::AttachRot()
{
    CLSID clsid{};
    HRESULT hr = ::CLSIDFromProgID(L"PowerPoint.Application", &clsid);
    if (FAILED(hr)) {
        LogLine(L"[probe] CLSIDFromProgID 失败 0x" + Hex8(static_cast<unsigned>(hr)));
        return false;
    }

    IUnknown* unk = nullptr;
    hr = ::GetActiveObject(clsid, nullptr, &unk);
    if (FAILED(hr) || !unk) {
        LogLine(L"[probe] GetActiveObject 失败 0x" + Hex8(static_cast<unsigned>(hr)));
        return false;
    }

    IDispatch* app = nullptr;
    hr = unk->QueryInterface(IID_IDispatch, reinterpret_cast<void**>(&app));
    unk->Release();
    if (FAILED(hr) || !app) {
        LogLine(L"[probe] QueryInterface(IDispatch) 失败 0x" + Hex8(static_cast<unsigned>(hr)));
        return false;
    }

    m_app = app;
    LogLine(L"[probe] 已通过 ROT 挂上 PowerPoint.Application");
    return true;
}

// ROT 走不通时退回 NativeOM：拿放映窗口的可访问对象，再从里面摸到 Application
void PptProbe::Attach(HWND hint)
{
    Detach();
    s_failLog = 0;

    if (AttachRot()) return;

    HWND cands[4] = {};
    int n = 0;
    if (hint)  cands[n++] = hint;
    if (hint) {
        HWND owner = ::GetWindow(hint, GW_OWNER);
        if (owner) cands[n++] = owner;
    }
    HWND frame = FindTopWindowByClass(L"PPTFrameClass");
    if (frame) cands[n++] = frame;

    for (int i = 0; i < n; ++i) {
        HWND w = cands[i];
        if (!w) continue;

        IDispatch* d = nullptr;
        HRESULT hr = ::AccessibleObjectFromWindow(w, static_cast<DWORD>(OBJID_NATIVEOM),
                                                   IID_IDispatch, reinterpret_cast<void**>(&d));
        if (FAILED(hr) || !d) {
            LogLine(L"[probe] NativeOM 失败 hwnd=" + std::to_wstring(reinterpret_cast<UINT_PTR>(w)) +
                    L" hr=0x" + Hex8(static_cast<unsigned>(hr)));
            continue;
        }

        const std::wstring tn = TypeNameOf(d);
        LogLine(L"[probe] NativeOM 成功，对象类型=" + tn);

        IDispatch* app = nullptr;
        if (tn == L"Application") {
            app = d;                        // 拿到的直接就是 Application，接管所有权
        } else if (GetDisp(d, L"Application", &app)) {
            d->Release();
        } else {
            d->Release();
            continue;
        }

        if (app) {
            m_app = app;
            m_frame = w;
            LogLine(L"[probe] 已挂上 PowerPoint.Application");
            return;
        }
    }

    LogLine(L"[probe] 所有候选窗口都挂不上 NativeOM");
}

// 读当前页码与 SlideID。任何一层取不到就记一条限流日志，不影响下一轮重试。
void PptProbe::ReadPage()
{
    if (!m_app) return;

    IDispatch* pres = nullptr;
    IDispatch* ssw = nullptr;
    IDispatch* view = nullptr;
    int pos = 0;        // CurrentShowPosition 原值；结束黑屏时可能 = 总页数+1
    int sid = 0;
    int sidx = 0;       // Slide.SlideIndex，文稿中的真实页序
    int slideCount = 0;  // Slides.Count
    bool ok = false;

    if (GetDisp(m_app, L"ActivePresentation", &pres) && pres) {
        if (m_s.presName.empty()) {
            // 优先 FullName：未保存的文稿 Name 会返回首张幻灯片标题（"第 1 页"），
            // 拿来当落盘标识会把不同文稿的笔迹混进一个文件
            std::wstring nm;
            if (GetStr(pres, L"FullName", &nm) && !nm.empty()) {
                m_s.presName = nm;
                LogLine(L"[probe] 演示文稿=" + nm);
            } else if (GetStr(pres, L"Name", &nm) && !nm.empty()) {
                m_s.presName = nm;
                LogLine(L"[probe] 演示文稿(Name)=" + nm);
            }
        }

        // 总页数：用来识别结束黑屏那个 Count+1 的“幻影页码”
        IDispatch* slides = nullptr;
        if (GetDisp(pres, L"Slides", &slides) && slides) {
            if (GetInt(slides, L"Count", &slideCount)) m_s.slideCount = slideCount;
            slides->Release();
        }

        if (GetDisp(pres, L"SlideShowWindow", &ssw) && ssw) {
            if (GetDisp(ssw, L"View", &view) && view) {
                VARTYPE vt = VT_EMPTY;
                const bool posOk = GetInt(view, L"CurrentShowPosition", &pos, &vt);
                if (posOk) m_s.showPos = pos;
                else if (s_failLog < 6) {
                    LogLine(L"[probe] CurrentShowPosition 读取失败 vt=" + std::to_wstring(vt));
                    ++s_failLog;
                }

                IDispatch* slide = nullptr;
                if (GetDisp(view, L"Slide", &slide) && slide) {
                    if (GetInt(slide, L"SlideID", &sid)) m_s.slideId = sid;
                    // 结束黑屏时 View.Slide 仍返回最后一张幻灯片，所以 SlideIndex 比
                    // CurrentShowPosition（此时为 Count+1）更适合作为真实页码
                    GetInt(slide, L"SlideIndex", &sidx);
                    slide->Release();
                }

                // 结束黑屏：位置达到 Count+1；从黑屏翻回末页时 pos 回到 Count，自动解除
                if (slideCount > 0 && posOk && pos >= slideCount + 1) m_s.atEnd = true;
                else if (posOk && slideCount > 0 && pos <= slideCount) m_s.atEnd = false;

                // 归一化页码：优先 SlideIndex；取不到再用 ShowPosition，并把 Count+1 夹回末页
                int canonical = 0;
                if (sidx > 0) {
                    canonical = sidx;
                } else if (posOk && pos > 0) {
                    canonical = (slideCount > 0 && pos > slideCount) ? slideCount : pos;
                }
                if (canonical > 0) {
                    m_s.page = canonical;
                    ok = true;
                }

                // 动画/分步状态：同一页内每点一次鼠标 click 递增，回放才能还原“讲到第几个动画”
                int click = 0, clickCount = 0;
                HRESULT hrClick = S_OK, hrCount = S_OK;
                if (CallInt0(view, L"GetClickIndex", &click, &hrClick)) {
                    m_s.click = click;
                } else if (s_clickLog < 4) {
                    LogLine(L"[probe] GetClickIndex 失败 hr=0x" + Hex8(static_cast<unsigned>(hrClick)));
                    ++s_clickLog;
                }
                if (CallInt0(view, L"GetClickCount", &clickCount, &hrCount)) {
                    m_s.clickCount = clickCount;
                } else if (s_clickLog < 8) {
                    LogLine(L"[probe] GetClickCount 失败 hr=0x" + Hex8(static_cast<unsigned>(hrCount)));
                    ++s_clickLog;
                }
                view->Release();
            } else if (s_failLog < 3) {
                LogLine(L"[probe] SlideShowWindow 上取不到 View");
                ++s_failLog;
            }
            ssw->Release();
        } else if (s_failLog < 3) {
            LogLine(L"[probe] ActivePresentation 上取不到 SlideShowWindow");
            ++s_failLog;
        }
        pres->Release();
    } else if (s_failLog < 3) {
        LogLine(L"[probe] 取不到 ActivePresentation");
        ++s_failLog;
    }

    if (ok) {
        s_failLog = 0;
        m_s.status = L"放映中：第 " + std::to_wstring(m_s.page) +
                     L" 页 / SlideID=" + std::to_wstring(m_s.slideId);
        if (m_s.atEnd) m_s.status += L"（放映结束黑屏）";

        if (m_s.page != s_lastPage) {
            s_lastPage = m_s.page;
            std::wstring line = L"[probe] 当前页=" + std::to_wstring(m_s.page) +
                                L"  SlideID=" + std::to_wstring(m_s.slideId);
            if (pos != m_s.page) line += L"  ShowPos=" + std::to_wstring(pos);
            if (m_s.atEnd) line += L"  [结束黑屏]";
            LogLine(line);
        }
    }
}

void PptProbe::Poll()
{
    // 主定时器 250ms 一拍；连续 3 拍（约 0.75s）找不到放映窗才认定真退出。
    // 结束黑屏切窗、Alt-Tab、分辨率切换或 COM 瞬断时 screenClass 可能短暂消失，
    // 若立刻清零页码/SlideID 并 Detach，浮层会提前隐藏存盘，再翻页时笔迹就接不上。
    constexpr int kExitConfirmTicks = 3;

    HWND h = FindTopWindowByClass(L"screenClass");
    m_s.screenHwnd = h;

    if (h) {
        m_missingTicks = 0;
        m_s.inShow = true;

        RECT rc{};
        if (::GetWindowRect(h, &rc)) m_s.screenRect = rc;

        if (!s_wasShow) {
            LogLine(L"[probe] 检测到 screenClass，进入放映");
            s_wasShow = true;
            if (!m_app) Attach(h);          // 刚进放映立刻挂一次
        } else if (!m_app) {
            // 挂不上就每 5 拍（约 1.25s）重试一次，别把日志刷满
            static int s_tick = 0;
            if (++s_tick % 5 == 0) Attach(h);
        }
        ReadPage();
        return;
    }

    // 本来就没在放映：维持轻量空闲态
    if (!s_wasShow) {
        m_s.inShow = false;
        return;
    }

    ++m_missingTicks;
    // 用户主动点了“退出放映”时不必再等防抖，一拍缺失即确认，让浮层尽快收起
    const int needTicks = m_fastExit ? 1 : kExitConfirmTicks;
    if (m_missingTicks < needTicks) {
        // 退出防抖窗口内：仍按放映中处理，保留最后有效页码/SlideID/文稿名/COM，
        // 浮层与当前页笔迹不拆，等下一拍 screenClass 回来即可无缝继续跟随。
        m_s.inShow = true;
        return;
    }

    LogLine(L"[probe] screenClass 持续消失，确认退出放映");
    s_wasShow = false;
    m_missingTicks = 0;
    m_fastExit = false;
    s_lastPage = -1;
    if (m_app) Detach();
    m_s.page = 0;
    m_s.showPos = 0;
    m_s.slideCount = 0;
    m_s.atEnd = false;
    m_s.slideId = 0;
    m_s.click = 0;
    m_s.clickCount = 0;
    m_s.presName.clear();
    m_s.screenHwnd = nullptr;
    m_s.inShow = false;
    m_s.status = L"未在放映（等待 screenClass…）";
}

// ---------------------------------------------------------------- 放映控制

IDispatch* PptProbe::ActiveView()
{
    if (!m_app) return nullptr;

    IDispatch* pres = nullptr;
    IDispatch* ssw = nullptr;
    IDispatch* view = nullptr;

    if (!GetDisp(m_app, L"ActivePresentation", &pres) || !pres) return nullptr;
    if (GetDisp(pres, L"SlideShowWindow", &ssw) && ssw) {
        GetDisp(ssw, L"View", &view);   // 引用所有权转移给调用方
        ssw->Release();
    }
    pres->Release();
    return view;
}

bool PptProbe::NextSlide()
{
    IDispatch* view = ActiveView();
    bool ok = false;
    if (view) {
        ok = CallMethod0(view, L"Next");
        view->Release();
    }
    if (!ok) SendKeyTap(VK_RIGHT);   // 兜底：方向键右键同样是下一页/下一动画
    return ok;
}

bool PptProbe::PrevSlide()
{
    IDispatch* view = ActiveView();
    bool ok = false;
    if (view) {
        ok = CallMethod0(view, L"Previous");
        view->Release();
    }
    if (!ok) SendKeyTap(VK_LEFT);
    return ok;
}

bool PptProbe::GotoSlideIndex(int index)
{
    if (index <= 0) return false;
    IDispatch* view = ActiveView();
    bool ok = false;
    if (view) {
        ok = CallMethodI4(view, L"GotoSlide", index);
        view->Release();
    }
    if (!ok)
        LogLine(L"[probe] GotoSlide(" + std::to_wstring(index) + L") COM 调用失败");
    return ok;
}

bool PptProbe::ExitShow()
{
    // 无论 COM 是否成功都进入快速退出确认，避免浮层在已退出的桌面上多停留
    m_fastExit = true;

    IDispatch* view = ActiveView();
    bool ok = false;
    if (view) {
        ok = CallMethod0(view, L"Exit");
        view->Release();
    }
    if (!ok) SendKeyTap(VK_ESCAPE);   // 兜底：Esc 退出全屏放映
    LogLine(L"[probe] 用户请求退出放映");
    return ok;
}

int PptProbe::SlideIndexForId(long long slideId)
{
    if (!m_app || slideId == 0) return 0;

    IDispatch* pres = nullptr;
    if (!GetDisp(m_app, L"ActivePresentation", &pres) || !pres) return 0;

    int result = 0;
    IDispatch* slides = nullptr;
    if (GetDisp(pres, L"Slides", &slides) && slides) {
        int count = 0;
        GetInt(slides, L"Count", &count);
        for (int i = 1; i <= count && result == 0; ++i) {
            IDispatch* sl = nullptr;
            if (!GetItem(slides, i, &sl) || !sl) continue;

            int sid = 0;
            if (GetInt(sl, L"SlideID", &sid) && static_cast<long long>(sid) == slideId) {
                int idx = 0;
                if (GetInt(sl, L"SlideIndex", &idx) && idx > 0) result = idx;
                else result = i;   // 取不到 SlideIndex 时用集合序兜底
            }
            sl->Release();
        }
        slides->Release();
    }

    pres->Release();
    return result;
}

int PptProbe::ExportAllSlidePngs(const std::wstring& dir, int targetWidth)
{
    if (!m_app || targetWidth <= 0 || dir.empty()) return 0;

    IDispatch* pres = nullptr;
    if (!GetDisp(m_app, L"ActivePresentation", &pres) || !pres) return 0;

    // 按文稿 PageSetup 的宽高比换算高度，避免 4:3 文稿被硬压成 16:9
    double ratio = 16.0 / 9.0;
    IDispatch* setup = nullptr;
    if (GetDisp(pres, L"PageSetup", &setup) && setup) {
        int sw = 0, sh = 0;
        if (GetInt(setup, L"SlideWidth", &sw) &&
            GetInt(setup, L"SlideHeight", &sh) && sw > 0 && sh > 0)
            ratio = static_cast<double>(sw) / static_cast<double>(sh);
        setup->Release();
    }
    const int targetHeight = std::max(1, static_cast<int>(std::lround(targetWidth / ratio)));

    int total = 0;
    IDispatch* slides = nullptr;
    if (GetDisp(pres, L"Slides", &slides) && slides) {
        GetInt(slides, L"Count", &total);

        int ok = 0;
        for (int i = 1; i <= total; ++i) {
            IDispatch* sl = nullptr;
            if (!GetItem(slides, i, &sl) || !sl) continue;

            const std::wstring path = dir + L"\\slide_" + std::to_wstring(i) + L".png";
            if (CallSlideExport(sl, path, targetWidth, targetHeight)) ++ok;
            sl->Release();
        }

        LogLine(L"[probe] 导出幻灯片缩略图 " + std::to_wstring(ok) + L"/" +
                std::to_wstring(total) + L" 到 " + dir);
        slides->Release();
        if (ok == 0) total = 0;   // 一页都没导出成功，整体按失败处理
    }

    pres->Release();
    return total;
}
