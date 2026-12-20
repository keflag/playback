#include "ink.h"

#include <algorithm>
#include <cmath>
#include <cstdio>
#include <cstring>

// ---------------------------------------------------------------- 文档

PageInk& InkBook::Page(long long key) { return m_pages[key]; }

void InkBook::AddStroke(long long key, Stroke s)
{
    PageInk& pg = m_pages[key];
    pg.strokes.push_back(std::move(s));

    // 新动作废掉整条 redo 分支（跨页全局一致），和常见编辑器一致
    m_redo.clear();
    m_undo.push_back(GAction{ key, EditAction{ false, {} } });
}

void InkBook::Clear(long long key)
{
    auto it = m_pages.find(key);
    if (it == m_pages.end() || it->second.strokes.empty()) return;

    GAction ga;
    ga.key = key;
    ga.act.clear = true;
    ga.act.strokes = std::move(it->second.strokes);   // 被清的笔由撤销动作持有，不销毁
    m_undo.push_back(std::move(ga));
    m_redo.clear();
}

bool InkBook::CanUndo() const { return !m_undo.empty(); }
bool InkBook::CanRedo() const { return !m_redo.empty(); }

long long InkBook::PeekUndoKey() const { return m_undo.empty() ? 0 : m_undo.back().key; }
long long InkBook::PeekRedoKey() const { return m_redo.empty() ? 0 : m_redo.back().key; }

long long InkBook::Undo()
{
    if (m_undo.empty()) return 0;

    GAction ga = std::move(m_undo.back());
    m_undo.pop_back();

    auto it = m_pages.find(ga.key);
    if (it == m_pages.end()) { m_redo.push_back(std::move(ga)); return 0; }
    PageInk& pg = it->second;

    if (ga.act.clear) {
        // 清页撤销：整批还原（清页之后新写的笔一定已先被全局 LIFO 撤销）
        pg.strokes = std::move(ga.act.strokes);
    } else {
        if (pg.strokes.empty()) { m_redo.push_back(std::move(ga)); return 0; }
        ga.act.strokes.push_back(std::move(pg.strokes.back()));
        pg.strokes.pop_back();
    }

    const long long key = ga.key;
    m_redo.push_back(std::move(ga));
    return key;
}

long long InkBook::Redo()
{
    if (m_redo.empty()) return 0;

    GAction ga = std::move(m_redo.back());
    m_redo.pop_back();

    auto it = m_pages.find(ga.key);
    if (it == m_pages.end()) { m_undo.push_back(std::move(ga)); return 0; }
    PageInk& pg = it->second;

    if (ga.act.clear) {
        // 重做清页：把当前整批笔收回动作持有，再清空文档
        ga.act.strokes = std::move(pg.strokes);
        pg.strokes.clear();
    } else {
        if (ga.act.strokes.empty()) { m_undo.push_back(std::move(ga)); return 0; }
        pg.strokes.push_back(std::move(ga.act.strokes.back()));
        ga.act.strokes.pop_back();
    }

    const long long key = ga.key;
    m_undo.push_back(std::move(ga));
    return key;
}

void InkBook::SeedBaseline(long long preferredKey)
{
    // 载入的磁盘基线没有（也不应反序列化）旧动作栈：按当前实际 strokes 重建一份
    // 干净的“逐笔新增”历史。这样上次留下的笔迹在本次放映里也能撤销，同时不会复活
    // 历史遗留的清页动作（#17 的整页误清）——清页结果已经体现在现存 strokes 里。
    m_undo.clear();
    m_redo.clear();

    std::vector<long long> keys;
    keys.reserve(m_pages.size());
    for (const auto& kv : m_pages)
        if (!kv.second.strokes.empty()) keys.push_back(kv.first);
    std::sort(keys.begin(), keys.end());

    // 打开时所在页排到最后（= 栈顶），进放映后最先撤到的就是眼前这一页
    if (preferredKey != 0) {
        auto p = std::find(keys.begin(), keys.end(), preferredKey);
        if (p != keys.end()) {
            keys.erase(p);
            keys.push_back(preferredKey);
        }
    }

    // 每页内部严格按存储顺序压栈；全局跨页的真实先后在重启后无持久化，按 key 排序兜底
    for (long long k : keys) {
        const size_t n = m_pages[k].strokes.size();
        for (size_t i = 0; i < n; ++i)
            m_undo.push_back(GAction{ k, EditAction{ false, {} } });
    }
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

void InkBook::ClearAll()
{
    m_pages.clear();
    m_undo.clear();
    m_redo.clear();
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

    // Load 语义是“用磁盘本替换当前文档”：先整体清空，绝不向已有页追加，
    // 否则重复载入会叠加笔迹，且旧撤销栈会和新载入的笔画错位配对。
    m_pages.clear();
    m_undo.clear();
    m_redo.clear();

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
            // 橡皮擦是新取值 3，原样保留；老文件把 1/2 当压力档存过，1、2 一律按软笔读，
            // 只有 0 是硬笔，其余未知值也安全回退成软笔。
            if (mode == static_cast<int>(PenMode::Eraser))
                s.mode = PenMode::Eraser;
            else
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
