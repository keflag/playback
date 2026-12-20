// session.h —— 一次上课的回放数据（时间轴 + 当次笔迹 + 关键帧索引）
//
// 会话目录：notes/<文稿>/sessions/<YYYYMMDD_HHMMSS>/
//   session.pb           本模块读写的二进制（PBS1）
//   frames/f000001.png   关键帧图片（旧会话可能是 .jpg，播放器两者都认），frame 从 1 开始
//
// 时间统一用“相对会话开始的毫秒”（float），笔迹 Stroke.t0/tEnd 在入会话时
// 已从进程零点换算成会话相对值；Sample.t 仍是相对起笔的毫秒，不变。
#pragma once

#include "ink.h"

#include <cstdint>
#include <string>
#include <vector>

namespace sess {

// 时间轴事件。kind=1 幻灯片/动画步骤状态；kind=2 关键帧（frame 有效）
struct Event
{
    float       t = 0.f;
    int         kind = 0;
    int         page = 0;
    long long   slideId = 0;
    int         click = 0;
    int         frame = -1;
};

struct Header
{
    std::wstring sessionId;
    std::wstring presName;   // 文稿词干（展示用）
    std::wstring presFull;   // 放映时读到的 FullName，可能为空
    std::int64_t wallStart = 0;   // Unix 秒
    int          screenW = 0;
    int          screenH = 0;
    float        durationMs = 0.f;
};

struct Session
{
    Header                h;
    std::vector<Event>    events;
    std::vector<Stroke>   strokes;
    std::wstring          dir;      // 读取时填充：会话目录
};

struct Summary
{
    std::wstring dir;
    Header       h;
    int          eventCount = 0;
    int          strokeCount = 0;
    int          frameCount = 0;
};

std::wstring NewSessionId();                 // 本地时间 YYYYMMDD_HHMMSS
std::int64_t NowUnixSeconds();

// 录制器：main 的 250ms 探测节拍喂状态，变化时产生事件；截图由外部完成后回填帧号
class Recorder
{
public:
    void Start(const std::wstring& sessionId,
               const std::wstring& presName,
               const std::wstring& presFull,
               int screenW, int screenH, double nowMs);

    bool active() const { return m_active; }
    const Header& header() const { return m_data.h; }

    // 喂入最新放映状态；页码/SlideID/动画步骤任一变化就追加状态事件，返回是否变化
    bool OnState(int page, long long slideId, int click, double nowMs);

    int  AllocFrameIndex() { return ++m_frameSeq; }
    void AddFrame(int page, long long slideId, int click, int frame, double nowMs);

    // 抬笔时调用：内部把 Stroke 的进程级 t0/tEnd 换算成会话相对时间后存档
    void AddStroke(const Stroke& s);

    bool Finish(const std::wstring& dir, double nowMs);

private:
    bool    m_active = false;
    double  m_startMs = 0.0;
    int     m_frameSeq = 0;
    int     m_lastPage = -1;
    long long m_lastSlide = -1;
    int     m_lastClick = -1;
    Session m_data;
};

// 完整读写（播放器用 LoadSession 取笔迹）
bool SaveSession(const std::wstring& path, const Session& s);
bool LoadSession(const std::wstring& path, Session& out);

// 只读头部与计数（选择器列表用，跳过笔迹体）
bool ReadSummary(const std::wstring& pbPath, Summary& out);

// 扫描 notes/<文稿>/sessions/*/session.pb，按开始时间倒序返回
std::vector<Summary> ListSessions(const std::wstring& notesDir);

} // namespace sess
