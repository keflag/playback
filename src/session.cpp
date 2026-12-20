// session.cpp —— PBS1 会话格式读写与 notes 目录扫描
//
// 文件布局（小端、显式字段、无结构体内存填充）：
//   char[4] "PBS1" | int32 ver=1
//   header:  len16 utf8 sessionId | len16 presName | len16 presFull
//            int64 wallStart | int32 screenW | int32 screenH | float32 durationMs
//   int32 eventCount
//     event: float32 t | int32 kind | int32 page | int64 slideId | int32 click | int32 frame
//   int32 strokeCount
//     stroke: 与 ink.cpp 的 INK1 单笔布局完全一致：
//       int32 mode | float r,g,b,a,base,t0,tEnd | int32 n
//       sample: float x,y,p,w,t
#include "session.h"

#include <windows.h>

#include <algorithm>
#include <cstdint>
#include <cstdio>
#include <cstring>
#include <cwchar>
#include <string>

namespace {

const char kMagic[4] = { 'P', 'B', 'S', '1' };
const std::int32_t kVer = 1;

template <class T> bool WVal(FILE* f, const T& v)
{
    return std::fwrite(&v, sizeof(T), 1, f) == 1;
}
template <class T> bool RVal(FILE* f, T& v)
{
    return std::fread(&v, sizeof(T), 1, f) == 1;
}

std::string ToUtf8(const std::wstring& w)
{
    if (w.empty()) return {};
    int n = WideCharToMultiByte(CP_UTF8, 0, w.c_str(), static_cast<int>(w.size()),
                                nullptr, 0, nullptr, nullptr);
    std::string s(static_cast<size_t>(n), '\0');
    if (n > 0)
        WideCharToMultiByte(CP_UTF8, 0, w.c_str(), static_cast<int>(w.size()),
                            s.data(), n, nullptr, nullptr);
    return s;
}

std::wstring FromUtf8(const std::string& s)
{
    if (s.empty()) return {};
    int n = MultiByteToWideChar(CP_UTF8, 0, s.data(), static_cast<int>(s.size()),
                                nullptr, 0);
    std::wstring w(static_cast<size_t>(n), L'\0');
    if (n > 0)
        MultiByteToWideChar(CP_UTF8, 0, s.data(), static_cast<int>(s.size()),
                            w.data(), n);
    return w;
}

bool WStr(FILE* f, const std::wstring& w)
{
    const std::string u = ToUtf8(w);
    const std::uint16_t n = static_cast<std::uint16_t>(std::min<size_t>(u.size(), 65535));
    return WVal(f, n) && (n == 0 || std::fwrite(u.data(), 1, n, f) == n);
}

bool RStr(FILE* f, std::wstring& w)
{
    std::uint16_t n = 0;
    if (!RVal(f, n)) return false;
    std::string u(n, '\0');
    if (n > 0 && std::fread(u.data(), 1, n, f) != n) return false;
    w = FromUtf8(u);
    return true;
}

// 与 ink.cpp 的单笔序列化保持一致
bool WriteStroke(FILE* f, const Stroke& s)
{
    const std::int32_t mode = static_cast<std::int32_t>(s.mode);
    if (!WVal(f, mode)) return false;
    if (!WVal(f, s.color.r) || !WVal(f, s.color.g) ||
        !WVal(f, s.color.b) || !WVal(f, s.color.a)) return false;
    if (!WVal(f, s.base) || !WVal(f, s.t0) || !WVal(f, s.tEnd)) return false;
    const std::int32_t n = static_cast<std::int32_t>(s.pts.size());
    if (!WVal(f, n)) return false;
    for (const Sample& p : s.pts) {
        if (!WVal(f, p.x) || !WVal(f, p.y) || !WVal(f, p.p) ||
            !WVal(f, p.w) || !WVal(f, p.t)) return false;
    }
    return true;
}

bool ReadStroke(FILE* f, Stroke& s)
{
    std::int32_t mode = 0;
    if (!RVal(f, mode)) return false;
    if (!RVal(f, s.color.r) || !RVal(f, s.color.g) ||
        !RVal(f, s.color.b) || !RVal(f, s.color.a)) return false;
    if (!RVal(f, s.base) || !RVal(f, s.t0) || !RVal(f, s.tEnd)) return false;
    // 与 ink.cpp 同一套取值：3=橡皮擦原样保留；0=硬笔，其余（含历史 1/2）按软笔
    if (mode == static_cast<std::int32_t>(PenMode::Eraser))
        s.mode = PenMode::Eraser;
    else
        s.mode = (mode == 0) ? PenMode::Hard : PenMode::Pseudo;

    std::int32_t n = 0;
    if (!RVal(f, n) || n < 0 || n > 200000) return false;
    s.pts.resize(static_cast<size_t>(n));
    for (Sample& p : s.pts) {
        if (!RVal(f, p.x) || !RVal(f, p.y) || !RVal(f, p.p) ||
            !RVal(f, p.w) || !RVal(f, p.t)) return false;
    }
    s.geo = nullptr;
    s.geoDirty = true;
    return true;
}

bool WriteHeader(FILE* f, const sess::Header& h)
{
    return WStr(f, h.sessionId) && WStr(f, h.presName) && WStr(f, h.presFull) &&
           WVal(f, h.wallStart) && WVal(f, h.screenW) && WVal(f, h.screenH) &&
           WVal(f, h.durationMs);
}

bool ReadHeader(FILE* f, sess::Header& h)
{
    return RStr(f, h.sessionId) && RStr(f, h.presName) && RStr(f, h.presFull) &&
           RVal(f, h.wallStart) && RVal(f, h.screenW) && RVal(f, h.screenH) &&
           RVal(f, h.durationMs);
}

bool WriteEvent(FILE* f, const sess::Event& e)
{
    const std::int32_t kind = e.kind, page = e.page, click = e.click, frame = e.frame;
    return WVal(f, e.t) && WVal(f, kind) && WVal(f, page) &&
           WVal(f, e.slideId) && WVal(f, click) && WVal(f, frame);
}

bool ReadEvent(FILE* f, sess::Event& e)
{
    std::int32_t kind = 0, page = 0, click = 0, frame = -1;
    if (!RVal(f, e.t) || !RVal(f, kind) || !RVal(f, page) ||
        !RVal(f, e.slideId) || !RVal(f, click) || !RVal(f, frame)) return false;
    e.kind = kind;
    e.page = page;
    e.click = click;
    e.frame = frame;
    return true;
}

} // namespace

namespace sess {

std::wstring NewSessionId()
{
    SYSTEMTIME st{};
    GetLocalTime(&st);
    wchar_t buf[32];
    swprintf_s(buf, L"%04d%02d%02d_%02d%02d%02d",
               st.wYear, st.wMonth, st.wDay, st.wHour, st.wMinute, st.wSecond);
    return buf;
}

std::int64_t NowUnixSeconds()
{
    FILETIME ft{};
    GetSystemTimeAsFileTime(&ft);
    ULARGE_INTEGER u{};
    u.LowPart = ft.dwLowDateTime;
    u.HighPart = ft.dwHighDateTime;
    return static_cast<std::int64_t>((u.QuadPart - 116444736000000000ULL) / 10000000ULL);
}

// ---------------------------------------------------------------- Recorder

void Recorder::Start(const std::wstring& sessionId,
                     const std::wstring& presName,
                     const std::wstring& presFull,
                     int screenW, int screenH, double nowMs)
{
    m_active = true;
    m_startMs = nowMs;
    m_frameSeq = 0;
    m_lastPage = -1;
    m_lastSlide = -1;
    m_lastClick = -1;
    m_data = Session{};
    m_data.h.sessionId = sessionId;
    m_data.h.presName = presName;
    m_data.h.presFull = presFull;
    m_data.h.wallStart = NowUnixSeconds();
    m_data.h.screenW = screenW;
    m_data.h.screenH = screenH;
}

bool Recorder::OnState(int page, long long slideId, int click, double nowMs)
{
    if (!m_active || page <= 0) return false;
    if (page == m_lastPage && slideId == m_lastSlide && click == m_lastClick)
        return false;

    m_lastPage = page;
    m_lastSlide = slideId;
    m_lastClick = click;

    Event e;
    e.t = static_cast<float>(std::max(0.0, nowMs - m_startMs));
    e.kind = 1;
    e.page = page;
    e.slideId = slideId;
    e.click = click;
    m_data.events.push_back(e);
    return true;
}

void Recorder::AddFrame(int page, long long slideId, int click, int frame, double nowMs)
{
    if (!m_active) return;
    Event e;
    e.t = static_cast<float>(std::max(0.0, nowMs - m_startMs));
    e.kind = 2;
    e.page = page;
    e.slideId = slideId;
    e.click = click;
    e.frame = frame;
    m_data.events.push_back(e);
}

void Recorder::AddStroke(const Stroke& s)
{
    if (!m_active) return;
    Stroke c = s;
    // Stroke.t0/tEnd 原本是进程零点的毫秒，换算成会话相对时间
    c.t0 = s.t0 - static_cast<float>(m_startMs);
    c.tEnd = s.tEnd - static_cast<float>(m_startMs);
    m_data.strokes.push_back(std::move(c));
}

bool Recorder::Finish(const std::wstring& dir, double nowMs)
{
    if (!m_active) return false;
    m_active = false;
    m_data.h.durationMs = static_cast<float>(std::max(0.0, nowMs - m_startMs));
    const bool ok = SaveSession(dir + L"\\session.pb", m_data);
    return ok;
}

// ---------------------------------------------------------------- 读写

bool SaveSession(const std::wstring& path, const Session& s)
{
    FILE* f = nullptr;
    if (_wfopen_s(&f, path.c_str(), L"wb") != 0 || !f) return false;

    bool ok = std::fwrite(kMagic, 1, 4, f) == 4 && WVal(f, kVer);
    ok = ok && WriteHeader(f, s.h);

    const std::int32_t ec = static_cast<std::int32_t>(s.events.size());
    ok = ok && WVal(f, ec);
    for (const Event& e : s.events) ok = ok && WriteEvent(f, e);

    const std::int32_t sc = static_cast<std::int32_t>(s.strokes.size());
    ok = ok && WVal(f, sc);
    for (const Stroke& st : s.strokes) ok = ok && WriteStroke(f, st);

    std::fclose(f);
    return ok;
}

// full=true 读全部笔迹；false 只读到 strokeCount（选择器列表用）
static bool ReadFile(const std::wstring& path, sess::Session* full, sess::Summary* sum)
{
    FILE* f = nullptr;
    if (_wfopen_s(&f, path.c_str(), L"rb") != 0 || !f) return false;

    char magic[4] = {};
    std::int32_t ver = 0;
    if (std::fread(magic, 1, 4, f) != 4 ||
        std::memcmp(magic, kMagic, 4) != 0 ||
        !RVal(f, ver) || ver != kVer) {
        std::fclose(f);
        return false;
    }

    sess::Header h;
    if (!ReadHeader(f, h)) { std::fclose(f); return false; }

    std::int32_t ec = 0;
    if (!RVal(f, ec) || ec < 0 || ec > 2000000) { std::fclose(f); return false; }

    std::vector<sess::Event> events;
    events.resize(static_cast<size_t>(ec));
    int frameCount = 0;
    for (Event& e : events) {
        if (!ReadEvent(f, e)) { std::fclose(f); return false; }
        if (e.kind == 2 && e.frame > 0) ++frameCount;
    }

    std::int32_t sc = 0;
    if (!RVal(f, sc) || sc < 0 || sc > 2000000) { std::fclose(f); return false; }

    if (sum) {
        sum->h = h;
        sum->eventCount = ec;
        sum->strokeCount = sc;
        sum->frameCount = frameCount;
    }

    if (full) {
        full->h = h;
        full->events = std::move(events);
        full->strokes.clear();
        full->strokes.reserve(static_cast<size_t>(sc));
        for (std::int32_t i = 0; i < sc; ++i) {
            Stroke s;
            if (!ReadStroke(f, s)) { std::fclose(f); return false; }
            full->strokes.push_back(std::move(s));
        }
    }

    std::fclose(f);
    return true;
}

bool LoadSession(const std::wstring& path, Session& out)
{
    out = Session{};
    if (!ReadFile(path, &out, nullptr)) return false;
    const size_t slash = path.find_last_of(L"\\/");
    out.dir = (slash == std::wstring::npos) ? L"." : path.substr(0, slash);
    return true;
}

bool ReadSummary(const std::wstring& pbPath, Summary& out)
{
    out = Summary{};
    return ReadFile(pbPath, nullptr, &out);
}

std::vector<Summary> ListSessions(const std::wstring& notesDir)
{
    std::vector<Summary> out;

    WIN32_FIND_DATAW presFd{};
    HANDLE hp = FindFirstFileW((notesDir + L"\\*").c_str(), &presFd);
    if (hp == INVALID_HANDLE_VALUE) return out;

    do {
        if (!(presFd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY)) continue;
        if (std::wcscmp(presFd.cFileName, L".") == 0 ||
            std::wcscmp(presFd.cFileName, L"..") == 0) continue;

        const std::wstring presDir = notesDir + L"\\" + presFd.cFileName;
        const std::wstring sessWild = presDir + L"\\sessions\\*";

        WIN32_FIND_DATAW sessFd{};
        HANDLE hs = FindFirstFileW(sessWild.c_str(), &sessFd);
        if (hs == INVALID_HANDLE_VALUE) continue;

        do {
            if (!(sessFd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY)) continue;
            if (std::wcscmp(sessFd.cFileName, L".") == 0 ||
                std::wcscmp(sessFd.cFileName, L"..") == 0) continue;

            const std::wstring sdir = presDir + L"\\sessions\\" + sessFd.cFileName;
            const std::wstring pb = sdir + L"\\session.pb";
            if (GetFileAttributesW(pb.c_str()) == INVALID_FILE_ATTRIBUTES) continue;

            Summary sum;
            if (ReadSummary(pb, sum)) {
                sum.dir = sdir;
                out.push_back(std::move(sum));
            }
        } while (FindNextFileW(hs, &sessFd));
        FindClose(hs);
    } while (FindNextFileW(hp, &presFd));
    FindClose(hp);

    std::sort(out.begin(), out.end(),
              [](const Summary& a, const Summary& b) {
                  return a.h.wallStart > b.h.wallStart;   // 最新的在前
              });
    return out;
}

} // namespace sess
