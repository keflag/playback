// freehand.cpp —— 把采样点变成可填充的笔迹轮廓
//
// 骨架来自 perfect-freehand（https://github.com/steveruizok/perfect-freehand ，MIT），
// 宽度模型整体换成鸿合白板那套（见 freehand.h），原库按速度/压力改宽度的部分已删除。
//
// 流程：采样点 →（流线化）→ 带切线、弧长的中心线 →（左右偏移）→ 闭合多边形 → 填充。

#include "freehand.h"

#include <algorithm>
#include <cmath>
#include <vector>

using Microsoft::WRL::ComPtr;

namespace {

// 二维向量的小工具，够用即可，不引第三方数学库
struct V2 { float x = 0, y = 0; };

static V2   vadd(V2 a, V2 b) { return { a.x + b.x, a.y + b.y }; }
static V2   vsub(V2 a, V2 b) { return { a.x - b.x, a.y - b.y }; }
static V2   vmul(V2 a, float k) { return { a.x * k, a.y * k }; }
static float vdot(V2 a, V2 b) { return a.x * b.x + a.y * b.y; }
static float vlen(V2 a) { return sqrtf(a.x * a.x + a.y * a.y); }
static float vdist2(V2 a, V2 b) { const float dx = a.x - b.x, dy = a.y - b.y; return dx * dx + dy * dy; }
static V2   vuni(V2 a) { const float l = vlen(a); return l > 1e-9f ? vmul(a, 1.f / l) : V2{ 1, 0 }; }
static V2   vper(V2 a) { return { a.y, -a.x }; }                 // 顺时针 90°
static V2   vneg(V2 a) { return { -a.x, -a.y }; }
static V2   vlrp(V2 a, V2 b, float t) { return vadd(a, vmul(vsub(b, a), t)); }

static V2 vrotAround(V2 p, V2 c, float r)
{
    const float s = sinf(r), co = cosf(r);
    const float px = p.x - c.x, py = p.y - c.y;
    return { px * co - py * s + c.x, px * s + py * co + c.y };
}

// 中心线上的一个调整点
struct StrokePoint
{
    V2    point;
    V2    vector{ 1, 0 };   // 指回上一点的单位向量，即该点的切线
    float runningLength = 0.f;
    float rawStep = 0.f;    // 与上一个原始落点的距离，用来反映这一段的运笔速度
    float t = 0.f;          // 采样时间戳 ms（按位置在原始落点之间插值）
};

constexpr float FIXED_PI = 3.14159265358979323846f + 0.0001f;   // 加个小数避免 2π 恰好闭合时退化
constexpr int   START_CAP_SEGMENTS = 13;
constexpr int   END_CAP_SEGMENTS = 29;
constexpr int   CORNER_CAP_SEGMENTS = 13;
constexpr float END_NOISE_THRESHOLD = 3.f;   // 抬笔前最后 3px 内的抖动点丢掉
constexpr float MIN_RADIUS = 0.01f;
constexpr float TAIL_END_K = 0.5f;           // 收锋末端系数（鸿合 path_width 末点就是 0.5）
// 收锋长度只由抬笔前的落点间距（书写速度）决定：≤3px（放慢收笔）不收锋，≥18px（快速挑笔）收满，
// 中间线性过渡。速度按时间做因果平滑，见 GetOutline。
constexpr float TAIL_SLOW_STEP = 3.f;
constexpr float TAIL_FAST_STEP = 18.f;
constexpr int   TIP_SMOOTH_POINTS = 60;     // 往前回看最多这么多点
constexpr float TIP_SMOOTH_TAU    = 40.f;   // 时间常数 ms

// ---- 第一步：流线化，得到带弧长和切线的中心线 -------------------------------
// 每个调整点只依赖上一个调整点，并且不回改已定的中心线，
// 所以书写过程中笔尖附近不会跳疙瘩。

// 中心线 = 穿过落点的样条曲线，而不是"拖在手指后面的滤波结果"。
//
// 为什么不用滤波：拐角处手自然会减速，而速度自适应滤波在慢速时平滑最重，
// 尖角一定被拖成弧线，视觉上就像笔迹没跟上手指。
// 业界做法（Graphics Gems 的 Schneider 曲线拟合，GitHub 上的 fit-curve 即其实现）
// 是让曲线穿过采样点、在尖角处断开。这里用它的轻量等价形式：
//   1. 对原始落点做一次 3 点对称微平滑（0.25/0.5/0.25），压掉整数像素的台阶；
//   2. 检测尖角：某点前后各 3 个点的方向夹角 > 60° 就当作拐点；
//   3. 每相邻两点之间用三次 Hermite 曲线连接：普通点的切线取 Catmull-Rom 方向（平滑），
//      拐点和首末点的切线取本段方向（尖锐、不拖尾）。
// 曲线严格穿过每个落点，所以没有"跟在手指后面"的滞后；
// 唯一的因果性妥协是：最后一段的切线用单侧方向，等下一个点到来后这一段才最终定型，
// 变化范围只在实际笔尖后 1~2 个采样点（约 3px）之内，抬笔前后一致。
constexpr int   CORNER_WINDOW = 3;      // 检测拐点时前后各看几个点
constexpr float CORNER_COS    = 0.5f;   // 夹角余弦阈值：cos60°
constexpr float SPLINE_STEP   = 1.5f;   // 样条重采样间距 px

static std::vector<StrokePoint> GetStrokePoints(const Sample* p, size_t n, float size, float)
{
    std::vector<StrokePoint> out;
    if (n == 0) return out;

    std::vector<V2> raw;
    std::vector<float> ts;
    raw.reserve(n + 4);
    ts.reserve(n + 4);
    for (size_t i = 0; i < n; ++i) { raw.push_back({ p[i].x, p[i].y }); ts.push_back(p[i].t); }

    // 只有两个点时中间补几个点，否则收锋段会露成虚线
    if (raw.size() == 2) {
        const V2 last = raw[1];
        const float t1 = ts[1];
        raw.pop_back(); ts.pop_back();
        for (int i = 1; i < 5; ++i) {
            raw.push_back(vlrp(raw[0], last, i / 4.f));
            ts.push_back(vlrp({ ts[0], 0 }, { t1, 0 }, i / 4.f).x);
        }
    }
    // 单点补一个 1px 外的点兜底（正常情况下调用方直接画圆点）
    if (raw.size() == 1) { raw.push_back(vadd(raw[0], { 1.f, 1.f })); ts.push_back(ts[0] + 8.f); }

    const size_t N = raw.size();

    // ---- 1. 3 点对称微平滑：压掉整数像素台阶，但不拖尾（只用到下一个点） ----
    std::vector<V2> q(N);
    for (size_t i = 0; i < N; ++i) {
        if (i == 0 || i + 1 >= N) { q[i] = raw[i]; continue; }
        q[i] = vadd(vadd(vmul(raw[i - 1], 0.25f), vmul(raw[i], 0.5f)), vmul(raw[i + 1], 0.25f));
    }

    // ---- 2. 拐点标记 ----
    std::vector<char> corner(N, 0);
    for (size_t i = CORNER_WINDOW; i + CORNER_WINDOW < N; ++i) {
        const V2 din  = vsub(q[i], q[i - CORNER_WINDOW]);
        const V2 dout = vsub(q[i + CORNER_WINDOW], q[i]);
        if (vlen(din) < 1.f || vlen(dout) < 1.f) continue;
        if (vdot(vuni(din), vuni(dout)) < CORNER_COS) corner[i] = 1;
    }

    // ---- 3. 逐段 Hermite 样条，重采样成约 1.5px 一个点 ----
    auto tangentAt = [&](size_t i, const V2& segDir) -> V2 {
        // 拐点 / 首末点：切线就是本段方向（长度取段长的一半，Hermite 用的标准量纲）
        if (corner[i] || i == 0 || i + 1 >= N) return vmul(segDir, 0.5f);
        // 紧挨拐点的点：切线只用拐角这一侧的方向，否则曲线会在拐角后被甩出一个小凸刺
        if (i > 0 && corner[i - 1]) return vmul(vsub(q[i + 1], q[i]), 0.5f);
        if (i + 1 < N && corner[i + 1]) return vmul(vsub(q[i], q[i - 1]), 0.5f);
        // 普通点：Catmull-Rom 方向
        return vmul(vsub(q[i + 1], q[i - 1]), 0.5f);
    };

    StrokePoint first;
    first.point = q[0];
    first.vector = { 1, 1 };
    first.rawStep = 0.f;
    first.t = ts[0];
    out.push_back(first);

    bool  hasReachedMinLength = false;
    float runningLength = 0.f;
    StrokePoint prev = out[0];

    for (size_t i = 0; i + 1 < N; ++i) {
        const V2 seg = vsub(q[i + 1], q[i]);
        const float segLen = vlen(seg);
        if (segLen < 1e-4f) continue;
        const V2 m0 = tangentAt(i, seg);
        const V2 m1 = tangentAt(i + 1, seg);
        const int steps = std::max(1, (int)(segLen / SPLINE_STEP));
        for (int k = 1; k <= steps; ++k) {
            const float t = (float)k / steps;
            const float t2 = t * t, t3 = t2 * t;
            // Hermite 基函数
            const float h00 = 2.f * t3 - 3.f * t2 + 1.f;
            const float h10 = t3 - 2.f * t2 + t;
            const float h01 = -2.f * t3 + 3.f * t2;
            const float h11 = t3 - t2;
            V2 point = vadd(vadd(vmul(q[i], h00), vmul(m0, h10)),
                            vadd(vmul(q[i + 1], h01), vmul(m1, h11)));
            if (point.x == prev.point.x && point.y == prev.point.y) continue;

            runningLength += vlen(vsub(point, prev.point));

            // 起笔阶段先攒够一个笔宽的位移，滤掉落笔那一下的抖动
            if (i + 1 < N - 1 && !hasReachedMinLength) {
                if (runningLength < size) continue;
                hasReachedMinLength = true;
            }

            StrokePoint sp;
            sp.point = point;
            sp.vector = vuni(vsub(prev.point, point));
            sp.runningLength = runningLength;
            // 收锋用"原始落点间距"判断挑笔速度：取这一段对应的原始步长，按重采样数分摊
            sp.rawStep = (i > 0 ? vlen(vsub(raw[i], raw[i - 1])) : segLen);   // 这一段对应的原始落点间距（收锋用）
            sp.t = ts[i] + (ts[i + 1] - ts[i]) * t;
            out.push_back(sp);
            prev = sp;
        }
    }

    if (out.size() >= 2) out[0].vector = out[1].vector;
    return out;
}

struct Outline
{
    std::vector<V2> poly;                          // 笔画的闭合轮廓
    std::vector<std::pair<V2, float>> discs;      // 急转角需要补的圆片（圆心, 半径）
};

// ---- 第二步：沿中心线向两侧偏移，生成轮廓与端帽 ------------------------------

static Outline GetOutline(const std::vector<StrokePoint>& pts, const FhOptions& opt)
{
    std::vector<V2> leftPts, rightPts;
    std::vector<std::pair<V2, float>> cornerDiscs;
    if (pts.size() < 2 || opt.size <= 0.f) return {};

    const float totalLength = pts.back().runningLength;
    const float bodyRadius = opt.size * 0.5f;
    // 轮廓点抽稀间距：不超过 2px。间距大了，小幅度拐弯处会退化成折线、露出棱角
    const float minDistance2 = std::clamp(opt.size * opt.smoothing * 0.5f, 1.f, 2.f)
                             * std::clamp(opt.size * opt.smoothing * 0.5f, 1.f, 2.f);

    // 收锋长度：看抬笔前的落点间距（书写速度）。
    // 慢慢收笔 ≈ 0（末端圆钝），快速挑笔才拉出细锋，最多吃掉六成笔长。
    //
    // 速度必须沿时间做因果平滑，不能只看最后三下：快速运笔时笔尖是细的，一拐弯手会减速，
    // 若收锋长度瞬间归零，刚才那一段细尾巴会"啪"地变粗，拐过去再加速又变细——这就是
    // 拐角处闪烁、错位的来源。按时间平滑后尾巴粗细连续过渡；递推只依赖已到达的点，所以抬笔后不变。
    float tailLen = 0.f;
    if (opt.tailTaper > 0.f && pts.size() >= 3) {
        const size_t n = pts.size();
        const size_t start = n > TIP_SMOOTH_POINTS ? n - TIP_SMOOTH_POINTS : 0;
        float tipStep = pts[start].rawStep;
        for (size_t k = start + 1; k < n; ++k) {
            const float dt = std::clamp(pts[k].t - pts[k - 1].t, 1.f, 100.f);
            tipStep += (pts[k].rawStep - tipStep) * (1.f - std::exp(-dt / TIP_SMOOTH_TAU));
        }
        const float u = std::clamp((tipStep - TAIL_SLOW_STEP) / (TAIL_FAST_STEP - TAIL_SLOW_STEP), 0.f, 1.f);
        tailLen = std::min(opt.tailTaper * u, totalLength * 0.6f);
    }

    // 某个中心点的半径：扁头按运笔方向，末尾按收锋
    auto radiusAt = [&](const StrokePoint& sp) {
        float r = bodyRadius;
        if (opt.nibThin > 0.f) {
            const float vl = vlen(sp.vector);
            if (vl > 1e-6f) {
                const float vy = sp.vector.y / vl, vx = sp.vector.x / vl;
                r *= std::sqrt(vy * vy + opt.nibThin * opt.nibThin * vx * vx);
            }
        }
        if (tailLen > 0.f) {
            const float remaining = totalLength - sp.runningLength;
            if (remaining < tailLen)
                r *= 1.f - (1.f - TAIL_END_K) * (1.f - remaining / tailLen);
        }
        return r;
    };

    // 带抽稀的左右轮廓写入（首点无条件写入）
    V2 prevLeft = pts[0].point, prevRight = pts[0].point;
    auto pushLeft = [&](V2 p, bool force = false) {
        if (force || vdist2(prevLeft, p) > minDistance2) { leftPts.push_back(p); prevLeft = p; }
    };
    auto pushRight = [&](V2 p, bool force = false) {
        if (force || vdist2(prevRight, p) > minDistance2) { rightPts.push_back(p); prevRight = p; }
    };

    float radius = radiusAt(pts[0]);        // 循环结束后 = 末端半径，终点帽用
    float blendRadius = radius;             // 渐变中的半径
    V2 prevNormal = vper(pts[0].vector);    // 上一点右侧轮廓的单位法线
    float prevRadius = radius;               // 上一点的半径（补弧用）

    // 点到线段 ab 的距离平方，用来判断拐角外侧
    auto distToSeg2 = [](V2 p, V2 a, V2 b) {
        const V2 ab = vsub(b, a);
        const float l2 = vdot(ab, ab);
        float t = l2 > 1e-9f ? vdot(vsub(p, a), ab) / l2 : 0.f;
        t = std::clamp(t, 0.f, 1.f);
        return vdist2(p, vadd(a, vmul(ab, t)));
    };

    for (size_t i = 0; i < pts.size(); ++i) {
        const StrokePoint& cur = pts[i];
        const bool isLast = (i == pts.size() - 1);

        // 末尾几个点留给端帽，直接跳过（末点本身除外）
        if (!isLast && totalLength - cur.runningLength < END_NOISE_THRESHOLD) continue;

        radius = radiusAt(cur);

        // 扁头宽度随运笔方向渐变：尖角处方向在 1~2 个点内翻转，宽度若瞬间从 0.66 倍跳到 1 倍，
        // 拐角外侧会露出一小截台阶（看起来像刺）。让半径沿弧长用半个笔宽的长度过渡；
        // 只看已经走过的点，书写中与抬笔后一致，中心线本身不受影响。
        if (i > 0) {
            const float stepLen = vlen(vsub(cur.point, pts[i - 1].point));
            radius = blendRadius += (radius - blendRadius) * std::min(1.f, stepLen / std::max(opt.size * 0.5f, 1.f));
        }

        if (i == 0 || isLast) {
            // 首末点没有"另一侧的转折"要处理，直接按自己的切线偏移
            const V2 off = vmul(vper(cur.vector), radius);
            pushLeft(vsub(cur.point, off), true);
            pushRight(vadd(cur.point, off), true);
            prevNormal = vper(cur.vector);
            prevRadius = radius;
            if (isLast) break;
            continue;
        }

        // ---- 拐角：标准的圆角连接 ----
        // dIn / dOut 都是单位向量，都指向"来的方向"；夹角即这一点转过的角度
        const V2 dIn  = cur.vector;
        const V2 dOut = pts[i + 1].vector;
        const V2 bis  = vuni(vadd(dIn, dOut));           // 夹角平分线
        // 内侧斜接点最多伸到 1.3 倍半径，防止尖刺
        const float cosHalf = std::max(vdot(bis, dIn), 0.77f);
        const V2 miter = vmul(vper(bis), radius / cosHalf);
        const V2 left  = vsub(cur.point, miter);
        const V2 right = vadd(cur.point, miter);

        const float turn = acosf(std::clamp(vdot(dIn, dOut), -1.f, 1.f));
        if (turn < 0.25f) {
            // 几乎直行：两侧直接用斜接点，不用补弧
            pushLeft(left);
            pushRight(right);
            prevNormal = vper(dOut);
            continue;
        }

        // 转弯时哪一侧在外侧：比较"下一段法线偏移点"到上一段中心线的距离，
        // 外侧那个比半径远，内侧那个比半径近（所以必须拿上一段来比，拿下一段两边一样远）
        const V2 nextNormal = vper(dOut);
        V2 v0 = vmul(prevNormal, prevRadius);           // 上一点在某一侧的偏移向量
        V2 v1 = vmul(nextNormal, radius);               // 下一段同侧的偏移向量
        const V2 segA = pts[i - 1].point, segB = cur.point;
        auto outsideScore = [&](V2 v) { return distToSeg2(vadd(cur.point, v), segA, segB); };
        const bool rightIsOuter = outsideScore(v1) >= outsideScore(vmul(v1, -1.f));

        // 外侧：从"上一点偏移"扫到"下一段偏移"补一段圆弧（点数随转角增加），外侧就是圆润的
        // 内侧：直接落到斜接点
        V2 a0 = rightIsOuter ? v0 : vmul(v0, -1.f);
        V2 a1 = rightIsOuter ? v1 : vmul(v1, -1.f);
        const float sweep = acosf(std::clamp(vdot(vuni(a0), vuni(a1)), -1.f, 1.f));
        const float cross = a0.x * a1.y - a0.y * a1.x;
        const int steps = std::max(2, (int)(sweep / 0.25f));
        for (int k = 1; k <= steps; ++k) {
            const V2 q = vadd(cur.point, vrotAround(a0, { 0, 0 }, (cross >= 0.f ? sweep : -sweep) * k / steps));
            if (rightIsOuter) pushRight(q); else pushLeft(q);
        }
        // 内侧：直接落到斜接点。但急弯处相邻两个内侧斜接点会互相"穿过去"形成来回折线，
        // 折线围出的小环填充时会变成针尖大的白点；只有沿行进方向向前的内侧点才写入，
        // 跳过的部分由弦连接，弦在笔画内部，看不出来
        if (rightIsOuter) {
            if (vdot(vsub(left, prevLeft), vneg(dOut)) >= 0.f) pushLeft(left);
        } else {
            if (vdot(vsub(right, prevRight), vneg(dOut)) >= 0.f) pushRight(right);
        }

        // 接近原路折返的极端转角仍补一个圆片兜底
        if (turn > 2.f) cornerDiscs.push_back({ cur.point, radius });

        prevNormal = nextNormal;
        prevRadius = radius;
    }

    // ---- 端帽：左轮廓 → 终点圆帽 → 右轮廓（反向）→ 起点圆帽，围成一条闭合多边形 ----
    std::vector<V2> outline;
    outline.reserve(leftPts.size() + rightPts.size() + 64);

    for (const auto& q : leftPts) outline.push_back(q);

    const V2 firstPoint = pts.front().point;
    const V2 lastPoint = pts.back().point;
    const float endRadius = std::max(radius, MIN_RADIUS);

    if (!rightPts.empty()) {
        // 终点帽，半径 = 收锋之后的末端半径
        const V2 direction = vper(vneg(pts.back().vector));
        const V2 start = vadd(lastPoint, vmul(direction, endRadius));
        const float step = 1.f / END_CAP_SEGMENTS;
        for (int k = 1; k < END_CAP_SEGMENTS; ++k)
            outline.push_back(vrotAround(start, lastPoint, FIXED_PI * 3.f * step * k));
    }

    for (size_t i = rightPts.size(); i-- > 0;) outline.push_back(rightPts[i]);

    if (!rightPts.empty()) {
        // 起点帽永远是满宽圆头（鸿合 path_width 首点恒为 1，起笔不收锋）
        const V2 right0 = rightPts[0];
        const float step = 1.f / START_CAP_SEGMENTS;
        for (int k = 1; k <= START_CAP_SEGMENTS; ++k)
            outline.push_back(vrotAround(right0, firstPoint, FIXED_PI * step * k));
    }

    return { std::move(outline), std::move(cornerDiscs) };
}

} // namespace

ComPtr<ID2D1PathGeometry> BuildFreehand(ID2D1Factory1* f, const Sample* p, size_t n, const FhOptions& opt)
{
    if (!f || !p || n < 2) return nullptr;

    std::vector<StrokePoint> sp = GetStrokePoints(p, n, opt.size, opt.streamline);
    if (sp.size() < 2) return nullptr;

    Outline o = GetOutline(sp, opt);
    if (o.poly.size() < 3) return nullptr;

    ComPtr<ID2D1PathGeometry> geo;
    if (FAILED(f->CreatePathGeometry(&geo))) return nullptr;

    ComPtr<ID2D1GeometrySink> sink;
    if (FAILED(geo->Open(&sink))) return nullptr;

    // 用 WINDING 填充：轮廓自交（连笔、绕圈）时不会出现空洞
    sink->SetFillMode(D2D1_FILL_MODE_WINDING);
    sink->BeginFigure(D2D1::Point2F(o.poly[0].x, o.poly[0].y), D2D1_FIGURE_BEGIN_FILLED);
    for (size_t i = 1; i < o.poly.size(); ++i)
        sink->AddLine(D2D1::Point2F(o.poly[i].x, o.poly[i].y));
    sink->EndFigure(D2D1_FIGURE_END_CLOSED);

    // 急转角补圆片：和主轮廓同向绕一圈，盖住内侧自交留下的小洞
    for (const auto& [c, r] : o.discs) {
        const float step = FIXED_PI * 2.f / CORNER_CAP_SEGMENTS;
        V2 p0 = vadd(c, V2{ r, 0 });
        sink->BeginFigure(D2D1::Point2F(p0.x, p0.y), D2D1_FIGURE_BEGIN_FILLED);
        for (int k = 1; k < CORNER_CAP_SEGMENTS; ++k) {
            // 与主轮廓同向（逆时针）：否则按环绕数会被当成洞挖掉
            const V2 q = vrotAround(p0, c, step * k);
            sink->AddLine(D2D1::Point2F(q.x, q.y));
        }
        sink->EndFigure(D2D1_FIGURE_END_CLOSED);
    }
    sink->Close();
    return geo;
}

ComPtr<ID2D1PathGeometry> BuildEraserGeometry(
    ID2D1Factory1* f, const Sample* p, size_t n, float width)
{
    if (!f || !p || n == 0 || width <= 0.f) return nullptr;

    // 先建一条开放中心线，再 Widen 成圆头宽走廊；擦除边缘因此是圆润的普通橡皮手感
    ComPtr<ID2D1PathGeometry> line;
    if (FAILED(f->CreatePathGeometry(&line))) return nullptr;
    ComPtr<ID2D1GeometrySink> sink;
    if (FAILED(line->Open(&sink))) return nullptr;

    sink->BeginFigure(D2D1::Point2F(p[0].x, p[0].y), D2D1_FIGURE_BEGIN_FILLED);
    if (n == 1) {
        // 零长度线段在 Widen 下可能退化为空，补一个极小偏移，靠圆头端帽形成近圆擦头
        sink->AddLine(D2D1::Point2F(p[0].x + 0.01f, p[0].y));
    } else {
        for (size_t i = 1; i < n; ++i)
            sink->AddLine(D2D1::Point2F(p[i].x, p[i].y));
    }
    sink->EndFigure(D2D1_FIGURE_END_OPEN);
    sink->Close();

    D2D1_STROKE_STYLE_PROPERTIES sp = D2D1::StrokeStyleProperties(
        D2D1_CAP_STYLE_ROUND, D2D1_CAP_STYLE_ROUND, D2D1_CAP_STYLE_ROUND,
        D2D1_LINE_JOIN_ROUND, 1.f, D2D1_DASH_STYLE_SOLID, 0.f);
    ComPtr<ID2D1StrokeStyle> style;
    f->CreateStrokeStyle(sp, nullptr, 0, &style);   // 失败传 nullptr 也有默认端帽兜底

    ComPtr<ID2D1PathGeometry> wide;
    if (FAILED(f->CreatePathGeometry(&wide))) return nullptr;
    ComPtr<ID2D1GeometrySink> ws;
    if (FAILED(wide->Open(&ws))) return nullptr;
    line->Widen(width, style.Get(), nullptr, ws.Get());
    ws->Close();
    return wide;
}

ComPtr<ID2D1Geometry> CombineGeom(
    ID2D1Factory1* f, ID2D1Geometry* a, ID2D1Geometry* b, D2D1_COMBINE_MODE mode)
{
    if (!a) return b;
    if (!b) return a;
    if (!f) return nullptr;

    ComPtr<ID2D1PathGeometry> out;
    if (FAILED(f->CreatePathGeometry(&out))) return nullptr;
    ComPtr<ID2D1GeometrySink> sink;
    if (FAILED(out->Open(&sink))) return nullptr;
    a->CombineWithGeometry(b, mode, nullptr, 0.f, sink.Get());
    sink->Close();
    return out;
}
