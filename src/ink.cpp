#include "ink.h"

#include <algorithm>
#include <cmath>
#include <cstdio>
#include <cstring>

// ---------------------------------------------------------------- 文档

PageInk& InkBook::Page(long long key) { return m_pages[key]; }

void InkBook::Clear(long long key)
{
    auto it = m_pages.find(key);
    if (it != m_pages.end()) it->second.strokes.clear();
}

bool InkBook::Empty(long long key)
{
    auto it = m_pages.find(key);
    return it == m_pages.end() || it->second.strokes.empty();
}

size_t InkBook::Count(long long key)
{
    auto it = m_pages.find(key);
    return it == m_pages.end() ? 0 : it->second.strokes.size();
}

// ---------------------------------------------------------------- 存储
//
// 文件布局（小端，无对齐填充，每个字段都显式写出）：
//   char[4] "INK1" | int32 ver=1 | int32 pageCount
//   page:   int64 key | int32 strokeCount
//           stroke: int32 mode | float r,g,b,a | float base | float t0 | float tEnd | int32 n
//                   sample: float x,y,p,w,t

static const char kMagic[4] = { 'I', 'N', 'K', '1' };
static const int  kVer = 1;

template <typename T>
static bool W(FILE* f, const T& v) { return fwrite(&v, sizeof(T), 1, f) == 1; }

template <typename T>
static bool R(FILE* f, T& v) { return fread(&v, sizeof(T), 1, f) == 1; }

bool InkBook::Save(const std::wstring& path) const
{
    FILE* f = nullptr;
    if (_wfopen_s(&f, path.c_str(), L"wb") != 0 || !f) return false;

    fwrite(kMagic, 1, 4, f);
    W(f, kVer);

    // 页数只统计有笔迹的页，空页不占文件体积
    int pc = 0;
    for (const auto& kv : m_pages)
        if (!kv.second.strokes.empty()) ++pc;
    W(f, pc);

    for (const auto& kv : m_pages) {
        const long long key = kv.first;
        const auto& strokes = kv.second.strokes;
        if (strokes.empty()) continue;
        W(f, key);
        const int sc = static_cast<int>(strokes.size());
        W(f, sc);

        for (const auto& s : strokes) {
            const int mode = static_cast<int>(s.mode);
            W(f, mode);
            W(f, s.color.r); W(f, s.color.g); W(f, s.color.b); W(f, s.color.a);
            W(f, s.base); W(f, s.t0); W(f, s.tEnd);
            const int n = static_cast<int>(s.pts.size());
            W(f, n);
            for (const auto& p : s.pts) {
                W(f, p.x); W(f, p.y); W(f, p.p); W(f, p.w); W(f, p.t);
            }
        }
    }

    fclose(f);
    return true;
}

bool InkBook::Load(const std::wstring& path)
{
    FILE* f = nullptr;
    if (_wfopen_s(&f, path.c_str(), L"rb") != 0 || !f) return false;

    char magic[4] = {};
    int ver = 0, pc = 0;
    if (fread(magic, 1, 4, f) != 4 || memcmp(magic, kMagic, 4) != 0 ||
        !R(f, ver) || !R(f, pc) || ver != kVer) {
        fclose(f);
        return false;
    }

    // 任何一处读错就整体放弃，半截数据比没有数据更糟
    for (int i = 0; i < pc; ++i) {
        long long key = 0;
        int sc = 0;
        if (!R(f, key) || !R(f, sc)) { fclose(f); return false; }

        PageInk& page = m_pages[key];
        for (int j = 0; j < sc; ++j) {
            Stroke s;
            int mode = 0;
            if (!R(f, mode) || !R(f, s.color.r) || !R(f, s.color.g) ||
                !R(f, s.color.b) || !R(f, s.color.a) ||
                !R(f, s.base) || !R(f, s.t0) || !R(f, s.tEnd)) { fclose(f); return false; }
            // 老文件把 1/2 当压力档存过，现在 1、2 一律按软笔读，只有 0 是硬笔
            s.mode = (mode == 0) ? PenMode::Hard : PenMode::Pseudo;

            int n = 0;
            if (!R(f, n) || n < 0 || n > 100000) { fclose(f); return false; }
            s.pts.resize(static_cast<size_t>(n));
            for (int k = 0; k < n; ++k) {
                Sample& p = s.pts[k];
                if (!R(f, p.x) || !R(f, p.y) || !R(f, p.p) || !R(f, p.w) || !R(f, p.t)) {
                    fclose(f);
                    return false;
                }
            }
            page.strokes.push_back(std::move(s));
        }
    }

    fclose(f);
    return true;
}
