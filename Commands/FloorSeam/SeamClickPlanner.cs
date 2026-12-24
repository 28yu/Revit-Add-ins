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

    /// <summary>1回の「対象の床だけ表示 → ズーム → ラインワーク」でまとめてクリックする分。</summary>
    internal class ClickBatch
    {
        /// <summary>この回に表示する床。</summary>
        public List<ElementId> FloorIds;
        public List<ClickTarget> Targets;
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
        /// <summary>これより離れている床は、一緒に表示しても取り違えないとみなす。</summary>
        private const double GroupGap = 300 * FloorSeamFinder.Mm;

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

        /// <summary>一緒に表示するほかの床の線も含めた、いちばん近い線までの距離。</summary>
        private static double ClearanceIn(List<FloorShape> floors, ClickTarget t)
        {
            var p = new XYZ(t.Point.X, t.Point.Y, 0);
            double best = t.Clearance;
            foreach (FloorShape s in floors)
            {
                if (s.Floor.Id == t.FloorId) continue;
                if (p.X < s.Box.Min.X - best || p.X > s.Box.Max.X + best || p.Y < s.Box.Min.Y - best || p.Y > s.Box.Max.Y + best) continue;
                foreach (FloorEdge e in s.Edges) best = Math.Min(best, e.Flat.Distance(p));
            }
            return best;
        }

        /// <summary>
        /// クリックをまとめる。隣り合う・重なる床は同じ位置にエッジがあるので別の回に分け、離れた床は一緒に表示して一度に済ませる。
        /// </summary>
        public static List<ClickBatch> MakeBatches(ViewPlan view, List<ClickTarget> targets, List<FloorShape> shapes, double widthPx, double heightPx)
        {
            var ids = new HashSet<ElementId>(targets.Select(t => t.FloorId));
            var used = shapes.Where(s => ids.Contains(s.Floor.Id)).ToList();
            var index = used.Select((s, i) => (s, i)).ToDictionary(x => x.s, x => x.i);
            int[] color = ClickGrouping.Color(used.Count,
                FloorSeamFinder.NearPairs(used, GroupGap).Select(p => (index[p.A], index[p.B])));

            var batches = new List<ClickBatch>();
            for (int c = 0; c <= color.Max(); c++)
            {
                var floors = used.Where((s, i) => color[i] == c).ToList();
                var floorIds = floors.Select(s => s.Floor.Id).ToList();
                var own = new HashSet<ElementId>(floorIds);
                var items = targets.Where(t => own.Contains(t.FloorId)).ToList();
                foreach (var z in ClickGrouping.Split(
                    items.Select(t => t.Point.DotProduct(view.RightDirection)).ToList(),
                    items.Select(t => t.Point.DotProduct(view.UpDirection)).ToList(),
                    items.Select(t => ClearanceIn(floors, t)).ToList(),
                    widthPx, heightPx, MinPixels))
                {
                    batches.Add(new ClickBatch
                    {
                        FloorIds = floorIds,
                        Targets = z.Items.Select(i => items[i]).ToList(),
                        Corner0 = view.RightDirection * z.Range.R0 + view.UpDirection * z.Range.U0,
                        Corner1 = view.RightDirection * z.Range.R1 + view.UpDirection * z.Range.U1,
                    });
                }
            }
            return batches;
        }
    }
}
