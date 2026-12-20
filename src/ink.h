// ink.h —— 笔迹数据层
//
// 一条笔 = 一串采样点（位置、压力、线宽、相对起笔的毫秒数）。
// 这里只管数据和落盘；渲染几何由 main.cpp 按需构建并缓存。
// 落盘是自有二进制格式：不引第三方库，也不用解析 JSON。
#pragma once

#define NOMINMAX

#include <windows.h>
#include <d2d1_3.h>
#include <wrl/client.h>

#include <string>
#include <unordered_map>
#include <vector>

// 笔型只有两档，观感都按鸿合白板实现：
//   Pseudo —— 软笔：等宽主体 + 抬笔收锋；
//   Hard   —— 硬笔：圆头严格等宽。
// 刻意不接真实压力：鼠标和电容屏给不出可信压力，各家压感笔的量纲也不统一，
// 接进来只会退化成"全都一样粗"。
// 3 = 橡皮擦：沿轨迹局部擦除已有墨迹（几何布尔减），不是整笔对象删除。
// 刻意不用 2：极老版本曾把 mode=2 当压力档存过，读取侧把未知旧值统一按软笔处理。
enum class PenMode { Hard = 0, Pseudo = 1, Eraser = 3 };

struct Sample
{
    float x = 0, y = 0;   // 相对浮层窗口左上角的像素坐标
    float p = 1;          // 归一化压力 0..1（不参与线宽计算，仅留档）
    float w = 4;          // 落点时的标称线宽
    float t = 0;          // 相对起笔时刻的毫秒数
};

struct Stroke
{
    PenMode      mode = PenMode::Pseudo;
    D2D1_COLOR_F color{ 0, 0, 0, 1 };
    float        base = 6.f;   // 标称宽度（滑块值），即笔画主体宽度
    float        t0 = 0;       // 起笔时刻，会话毫秒
    float        tEnd = 0;     // 抬笔时刻，会话毫秒
    long long    pageKey = 0;  // 起笔时所在页 key（仅运行期，不写进 .ink）；防止书写中途翻页错页
    std::vector<Sample> pts;

    Microsoft::WRL::ComPtr<ID2D1PathGeometry> geo;   // 抬笔后缓存的轮廓
    bool geoDirty = true;
};

// 一次可撤销的编辑动作（只存在于内存，不写进 .ink）：
//   clear=false —— 抬笔新增的一笔，撤销时把该页末笔收进 strokes；
//   clear=true  —— 清页，strokes 持有被清掉的整批笔，撤销时整批还回。
struct EditAction
{
    bool clear = false;
    std::vector<Stroke> strokes;
};

// 全局动作：带上所属页 key。撤销/重做跨所有页按严格全局时间序排成一条栈，
// 这样才能支持“最近一步在别的页”时的跨页撤销/重做。
struct GAction
{
    long long key = 0;
    EditAction act;
};

struct PageInk
{
    std::vector<Stroke> strokes;
};

class InkBook
{
public:
    // key 优先取 SlideID（跨重排稳定），读不到时上层退回页码
    PageInk& Page(long long key);

    void AddStroke(long long key, Stroke s);  // 抬笔并入：清空全局 redo，压入新增动作
    void Clear(long long key);                // 可撤销的清页（整批移入全局栈）

    // 全局跨页撤销/重做。返回本次动作所属页 key；没有可做的动作返回 0。
    // 严格全局 LIFO：调用方应先用 Peek*Key 看目标页，跨页时弹框询问，确认后再 Undo/Redo。
    long long Undo();
    long long Redo();
    long long PeekUndoKey() const;
    long long PeekRedoKey() const;
    bool CanUndo() const;
    bool CanRedo() const;

    // 从当前各页 strokes 重建一份“逐笔新增”基线历史（通常在 Load 之后调用），
    // 让上次留下/载入的笔迹也能撤销。preferredKey 所在页排到栈顶（打开时所见页优先）。
    void SeedBaseline(long long preferredKey = 0);

    bool Empty(long long key);
    size_t Count(long long key);

    bool Save(const std::wstring& path) const;
    bool Load(const std::wstring& path);
    void ClearAll();

private:
    std::unordered_map<long long, PageInk> m_pages;
    std::vector<GAction> m_undo;   // 栈顶 = 全局最近一次动作
    std::vector<GAction> m_redo;
};
