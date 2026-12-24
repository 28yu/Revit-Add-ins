using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.Revit.DB;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>ラインワークでクリックする1本のエッジ。</summary>
    internal class ClickTarget
    {
        public ElementId FloorId;
        /// <summary>クリックする位置（モデル座標）。</summary>
        public XYZ Point;
        /// <summary>同じ床の、ほかのエッジまでの距離。小さいと取り違えるので拡大してからクリックする。</summary>
        public double Clearance;
    }

    /// <summary>1回の「床だけ表示 → ズーム → ラインワーク」でまとめてクリックする分。</summary>
    internal class ClickBatch
    {
        public ElementId FloorId;
        public List<ClickTarget> Targets = new List<ClickTarget>();
        /// <summary>ズームする範囲（対角の2点、モデル座標）。</summary>
        public XYZ Corner0, Corner1;
    }

    /// <summary>
    /// 境目のエッジと、そのクリック位置を決める。
    /// ラインワークはエッジ1本の全体に掛かるため、全長が境目になっているエッジだけを対象にする
    /// （一部だけが境目のエッジをクリックすると、床の外周まで消えてしまう）。
    /// </summary>
    internal static class SeamClickPlanner
    {
        /// <summary>全長が境目とみなす、足りない長さの許容値。</summary>
        private const double EndSlack = 20 * FloorSeamFinder.Mm;
        /// <summary>ほかのエッジとの間に最低限ほしい画面上の距離。</summary>
        private const double MinPixels = 12;

        public static List<ClickTarget> FindTargets(ViewPlan view, List<FloorShape> shapes, bool includeStep, bool anyMaterial, out int partial)
        {
            partial = 0;
            var neighbors = shapes.ToDictionary(s => s, s => new List<FloorEdge>());
            foreach (var pair in FloorSeamFinder.NearPairs(shapes, FloorSeamFinder.HideTolerance))
            {
                neighbors[pair.A].AddRange(pair.B.Edges);
                neighbors[pair.B].AddRange(pair.A.Edges);
            }

            var targets = new List<ClickTarget>();
            foreach (FloorShape s in shapes)
            {
                List<FloorEdge> others = neighbors[s];
                if (others.Count == 0) continue;
                foreach (var pieces in s.Edges.GroupBy(e => e.Source))
                {
                    double total = 0, covered = 0;
                    foreach (FloorEdge e in pieces)
                    {
                        double len = e.Flat.Length;
                        total += len;
                        covered += FloorSeamFinder.FindOverlaps(e, others, FloorSeamFinder.HideTolerance, includeStep, anyMaterial)
                            .Sum(k => (k.Value - k.Key) * len);
                    }
                    if (covered <= 0) continue;
                    if (total - covered > EndSlack) { partial++; continue; }

                    ClickTarget t = ChoosePoint(view, s, pieces.ToList());
                    if (t != null) targets.Add(t);
                }
            }
            return targets;
        }

        /// <summary>ほかのエッジからなるべく離れた、トリミング領域の内側の点を選ぶ。見つからなければ null。</summary>
        private static ClickTarget ChoosePoint(ViewPlan view, FloorShape shape, List<FloorEdge> pieces)
        {
            int source = pieces[0].Source;
            var rest = shape.Edges.Where(e => e.Source != source).ToList();
            ClickTarget best = null;
            foreach (FloorEdge e in pieces)
            {
                // 真ん中に近い点から順に調べ、はっきり良くなるときだけ乗り換える
                foreach (double t in Enumerable.Range(1, 19).Select(i => i / 20.0).OrderBy(v => Math.Abs(v - 0.5)))
                {
                    XYZ p = e.Flat.Evaluate(t, true);
                    var world = new XYZ(p.X, p.Y, e.ZAt(t));
                    if (!InCrop(view, world)) continue;
                    double c = rest.Count == 0 ? 1000 : rest.Min(o => o.Flat.Distance(p));
                    if (best == null || c > best.Clearance * 1.05)
                        best = new ClickTarget { FloorId = shape.Floor.Id, Point = world, Clearance = c };
                }
            }
            return best;
        }

        private static bool InCrop(View view, XYZ p)
        {
            if (!view.CropBoxActive) return true;
            BoundingBoxXYZ b = view.CropBox;
            XYZ q = b.Transform.Inverse.OfPoint(p);
            double m = 50 * FloorSeamFinder.Mm;
            return q.X > b.Min.X + m && q.X < b.Max.X - m && q.Y > b.Min.Y + m && q.Y < b.Max.Y - m;
        }

        /// <summary>床ごとにまとめる。床全体を映すと隣のエッジと見分けにくいものは、1本ずつ拡大する。</summary>
        public static List<ClickBatch> MakeBatches(ViewPlan view, List<ClickTarget> targets, List<FloorShape> shapes, double widthPx, double heightPx)
        {
            var byId = shapes.ToDictionary(s => s.Floor.Id);
            var batches = new List<ClickBatch>();
            foreach (var g in targets.GroupBy(t => t.FloorId))
            {
                // ビューが回転していることがあるので、画面の右・上の向きで範囲を測る
                double r0 = double.MaxValue, u0 = r0, r1 = double.MinValue, u1 = r1;
                foreach (FloorEdge e in byId[g.Key].Edges)
                {
                    foreach (XYZ p in e.Flat.Tessellate())
                    {
                        double r = p.DotProduct(view.RightDirection), u = p.DotProduct(view.UpDirection);
                        r0 = Math.Min(r0, r); r1 = Math.Max(r1, r); u0 = Math.Min(u0, u); u1 = Math.Max(u1, u);
                    }
                }
                // 画面の端にある操作ボタンなどを避けるため、まわりに余白を取る
                double w = (r1 - r0) * 1.5, h = (u1 - u0) * 1.5;
                double pxPerFoot = Math.Min(widthPx / w, heightPx / h);

                var whole = new ClickBatch { FloorId = g.Key };
                SetZoom(view, whole, (r0 + r1) / 2, (u0 + u1) / 2, w / 2, h / 2);
                foreach (ClickTarget t in g)
                {
                    if (t.Clearance * pxPerFoot >= MinPixels) { whole.Targets.Add(t); continue; }
                    var single = new ClickBatch { FloorId = g.Key };
                    single.Targets.Add(t);
                    double half = Math.Max(0.3, t.Clearance * Math.Min(widthPx, heightPx) / (4 * MinPixels));
                    SetZoom(view, single, t.Point.DotProduct(view.RightDirection), t.Point.DotProduct(view.UpDirection), half, half);
                    batches.Add(single);
                }
                if (whole.Targets.Count > 0) batches.Add(whole);
            }
            return batches;
        }

        private static void SetZoom(View view, ClickBatch b, double r, double u, double halfR, double halfU)
        {
            b.Corner0 = view.RightDirection * (r - halfR) + view.UpDirection * (u - halfU);
            b.Corner1 = view.RightDirection * (r + halfR) + view.UpDirection * (u + halfU);
        }
    }
}
