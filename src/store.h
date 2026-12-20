// store.h —— 笔记存储布局与路径
//
// 所有笔记都放在 exe 所在目录下的 notes 子目录里（便携：拷贝整个文件夹即可带走）：
//
//   <exe目录>/notes/
//       <文稿名>/
//           book.ink                     该文稿的持久笔迹本（INK1，跨上课累积）
//           sessions/
//               <YYYYMMDD_HHMMSS>/       一次上课一个会话目录
//                   session.pb           时间轴 + 当次笔迹
//                   frames/f000001.jpg    关键帧（PPT 翻页 / 动画步骤后的画面）
//
// 旧版本把笔记放在 %LOCALAPPDATA%/PptInk 或 .../playback，启动时无损迁移进新布局。
#pragma once

#include <string>

namespace store {

// exe 所在目录（结尾无反斜杠）
std::wstring ExeDir();

// <exe目录>\notes（确保存在）
std::wstring NotesDir();

// 递归创建目录，已存在也算成功
bool EnsureDir(const std::wstring& path);

// 从“文件名 / 完整路径”里取出不含目录、不含扩展名的词干
std::wstring StemOf(const std::wstring& pathOrName);

// 替换文件/目录名里不能出现的字符，并截断到合理长度
std::wstring SafeName(std::wstring s);

// 某文稿对应的根目录 notes\<文稿名>（确保存在）
std::wstring PresDir(const std::wstring& presName);

// 持久笔迹本路径 notes\<文稿名>\book.ink（会建好父目录）
std::wstring BookPath(const std::wstring& presName);

// 一次上课的会话目录 notes\<文稿名>\sessions\<sessionId>（确保存在）
std::wstring SessionDir(const std::wstring& presName, const std::wstring& sessionId);

// 启动时把旧 %LOCALAPPDATA%/PptInk、.../playback 下的 *.ink 迁移进 notes 目录
void MigrateOldNotes();

// 用资源管理器打开目录
void OpenInExplorer(const std::wstring& dir);

} // namespace store
