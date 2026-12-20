// store.cpp —— 路径、目录创建与旧数据迁移
#include "store.h"

#include <windows.h>
#include <shellapi.h>

#include <cstdint>

#pragma comment(lib, "shell32.lib")

namespace store {

std::wstring ExeDir()
{
    wchar_t buf[MAX_PATH] = {};
    const DWORD n = GetModuleFileNameW(nullptr, buf, MAX_PATH);
    std::wstring p(buf, n);
    const size_t pos = p.find_last_of(L"\\/");
    if (pos == std::wstring::npos) return L".";
    return p.substr(0, pos);
}

bool EnsureDir(const std::wstring& path)
{
    if (path.empty()) return false;

    std::wstring p = path;
    for (wchar_t& c : p) if (c == L'/') c = L'\\';

    DWORD attr = GetFileAttributesW(p.c_str());
    if (attr != INVALID_FILE_ATTRIBUTES && (attr & FILE_ATTRIBUTE_DIRECTORY)) return true;

    // 从 "X:\" 之后逐级创建；已存在 / 无权限的层级会报错，忽略后看最终结果
    for (size_t i = 3; i < p.size(); ++i) {
        if (p[i] == L'\\') {
            const std::wstring prefix = p.substr(0, i);
            if (!prefix.empty()) CreateDirectoryW(prefix.c_str(), nullptr);
        }
    }
    CreateDirectoryW(p.c_str(), nullptr);

    attr = GetFileAttributesW(p.c_str());
    return attr != INVALID_FILE_ATTRIBUTES && (attr & FILE_ATTRIBUTE_DIRECTORY);
}

std::wstring StemOf(const std::wstring& pathOrName)
{
    std::wstring s = pathOrName;
    const size_t slash = s.find_last_of(L"\\/");
    if (slash != std::wstring::npos) s = s.substr(slash + 1);
    const size_t dot = s.find_last_of(L'.');
    if (dot != std::wstring::npos && dot > 0) s = s.substr(0, dot);
    return s;
}

std::wstring SafeName(std::wstring s)
{
    for (wchar_t& c : s) {
        if (c == L'\\' || c == L'/' || c == L':' || c == L'*' || c == L'?' ||
            c == L'"' || c == L'<' || c == L'>' || c == L'|')
            c = L'_';
    }
    while (!s.empty() && (s.back() == L' ' || s.back() == L'.')) s.pop_back();
    if (s.empty()) s = L"untitled";
    // 给深层 sessions\frames 路径留足 MAX_PATH 余量
    if (s.size() > 60) s.resize(60);
    return s;
}

std::wstring NotesDir()
{
    const std::wstring d = ExeDir() + L"\\notes";
    EnsureDir(d);
    return d;
}

std::wstring PresDir(const std::wstring& presName)
{
    const std::wstring dir = NotesDir() + L"\\" + SafeName(StemOf(presName));
    EnsureDir(dir);
    return dir;
}

std::wstring BookPath(const std::wstring& presName)
{
    return PresDir(presName) + L"\\book.ink";
}

std::wstring SessionDir(const std::wstring& presName, const std::wstring& sessionId)
{
    const std::wstring d = PresDir(presName) + L"\\sessions\\" + SafeName(sessionId);
    EnsureDir(d + L"\\frames");
    return d;
}

static std::wstring LocalAppData()
{
    wchar_t buf[MAX_PATH] = {};
    const DWORD n = GetEnvironmentVariableW(L"LOCALAPPDATA", buf, MAX_PATH);
    if (n > 0 && n < MAX_PATH) return buf;
    return {};
}

static std::uintmax_t FileSize(const std::wstring& p)
{
    WIN32_FILE_ATTRIBUTE_DATA d{};
    if (!GetFileAttributesExW(p.c_str(), GetFileExInfoStandard, &d)) return 0;
    LARGE_INTEGER li;
    li.HighPart = d.nFileSizeHigh;
    li.LowPart = d.nFileSizeLow;
    return static_cast<std::uintmax_t>(li.QuadPart);
}

void MigrateOldNotes()
{
    const std::wstring base = LocalAppData();
    if (base.empty()) return;

    const wchar_t* kOldDirs[] = { L"PptInk", L"playback" };
    for (const wchar_t* oldName : kOldDirs) {
        const std::wstring oldDir = base + L"\\" + oldName;
        DWORD attr = GetFileAttributesW(oldDir.c_str());
        if (attr == INVALID_FILE_ATTRIBUTES || !(attr & FILE_ATTRIBUTE_DIRECTORY)) continue;

        WIN32_FIND_DATAW fd{};
        HANDLE h = FindFirstFileW((oldDir + L"\\*.ink").c_str(), &fd);
        if (h == INVALID_HANDLE_VALUE) continue;

        do {
            if (fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) continue;

            const std::wstring fileName = fd.cFileName;
            const std::wstring stem = SafeName(StemOf(fileName));
            const std::wstring targetDir = NotesDir() + L"\\" + stem;
            EnsureDir(targetDir);
            const std::wstring targetBook = targetDir + L"\\book.ink";
            const std::wstring src = oldDir + L"\\" + fileName;

            if (GetFileAttributesW(targetBook.c_str()) == INVALID_FILE_ATTRIBUTES) {
                MoveFileExW(src.c_str(), targetBook.c_str(), MOVEFILE_COPY_ALLOWED);
            } else if (FileSize(src) != FileSize(targetBook)) {
                // 目标已存在且大小不同：不覆盖，旧目录名作为后缀另存，保证不丢数据
                const std::wstring extra = targetDir + L"\\book-from-" + oldName + L".ink";
                MoveFileExW(src.c_str(), extra.c_str(), MOVEFILE_COPY_ALLOWED);
            } else {
                // 完全同名同大小，视为重复副本，直接删掉旧文件
                DeleteFileW(src.c_str());
            }
        } while (FindNextFileW(h, &fd));

        FindClose(h);
        RemoveDirectoryW(oldDir.c_str());   // 空了才删，非空保留
    }
}

void OpenInExplorer(const std::wstring& dir)
{
    const std::wstring d = dir.empty() ? NotesDir() : dir;
    EnsureDir(d);
    ShellExecuteW(nullptr, L"open", d.c_str(), nullptr, nullptr, SW_SHOWNORMAL);
}

} // namespace store
