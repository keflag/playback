// freehand.h —— 笔迹轮廓算法（因果流线化 + 左右轮廓 + 圆端帽）
//
// 宽度模型照搬鸿合白板软笔的观感，参数来自真机截图逐方向实测：
//   * 扁头笔尖：竖画最粗（= 滑块值），横画约 0.7 倍，斜画按椭圆过渡；与速度、压力无关；
//   * 收锋只在快速挑笔时出现：抬笔前几个落点走得快，末尾才线性收到一半；
//     慢慢收笔则几乎没有收锋，末端圆钝；
//   * 硬笔圆头等宽，既无方向变化也无收锋。
// 以上全部由"当前点自己的切线与点距"因果决定，所以书写中和抬笔后形状一致。
#pragma once

#include "ink.h"

#include <d2d1_3.h>
#include <wrl/client.h>

struct FhOptions
{
    float size       = 4.f;    // 标称直径（滑块值）= 竖画宽度
    float smoothing  = 0.50f;  // 轮廓点最小间距系数，越大边缘越柔
    float streamline = 0.35f;  // 保留字段，当前未使用（流线化已改为 One Euro 滤波，见 freehand.cpp）
    float nibThin    = 0.f;    // 扁头笔尖的横竖宽度比；0 = 圆头等宽
    float tailTaper  = 0.f;    // 快速挑笔时的最大收锋长度 px；0 = 不收锋
};

// 参数统一从这里出：书写中、回放半截、抬笔完成三态用的是同一组值，
// 同一点集必然得到同一几何，抬笔不会改变任何像素。
inline FhOptions MakeInkOptions(float baseDiameter, bool hardPen)
{
    FhOptions o;
    o.size       = baseDiameter;
    // 流线化 = One Euro 滤波（慢速重滤除抖、快速轻滤不拖尾），参数在 freehand.cpp
    o.streamline = 0.35f;
    if (!hardPen) {
        o.nibThin   = 0.66f;    // 鸿合实测：横 6 / 竖 8 / 斜 7（竖画 = 滑块值）
        o.tailTaper = 160.f;   // 挑得最快时的收锋长度；慢速收笔趋近 0，见 freehand.cpp
    }
    return o;
}

// 返回可直接填充的闭合轮廓；点数不足返回 nullptr（单点由调用方画圆点）
Microsoft::WRL::ComPtr<ID2D1PathGeometry> BuildFreehand(
    ID2D1Factory1* f, const Sample* p, size_t n, const FhOptions& opt);

// 橡皮擦走廊：把中心线按 width（直径）做圆头加宽，得到可用于布尔减的闭合几何。
// 单点也返回一个近圆形擦头。
Microsoft::WRL::ComPtr<ID2D1PathGeometry> BuildEraserGeometry(
    ID2D1Factory1* f, const Sample* p, size_t n, float width);

// 两个几何做并集/差集，返回新几何；a 或 b 为空时直接返回另一个（AddRef）。
Microsoft::WRL::ComPtr<ID2D1Geometry> CombineGeom(
    ID2D1Factory1* f, ID2D1Geometry* a, ID2D1Geometry* b, D2D1_COMBINE_MODE mode);
