using System;
using System.Collections.Generic;
using Autodesk.Revit.DB;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>隣り合う床・重なっている床の結合と、その解除。</summary>
    internal static class FloorJoinService
    {
        internal class Result
        {
            public int Done, Already, Failed;
        }

        /// <summary>結合できる床の組（すでに結合済みの組は already に数えるだけ）。</summary>
        public static List<(ElementId A, ElementId B)> FindPairs(Document doc, List<FloorShape> shapes, bool anyMaterial, out int already)
        {
            already = 0;
            var pairs = new List<(ElementId, ElementId)>();
            foreach (var (a, b) in FloorSeamFinder.NearPairs(shapes, FloorSeamFinder.JoinTolerance))
            {
                // 高さが少しも重ならない床（上下に積まれただけの床を含む）は対象外
                double dz = Math.Min(a.Box.Max.Z, b.Box.Max.Z) - Math.Max(a.Box.Min.Z, b.Box.Min.Z);
                if (dz < FloorSeamFinder.Mm) continue;

                bool joined = JoinGeometryUtils.AreElementsJoined(doc, a.Floor, b.Floor);
                if (!joined && !Touches(a, b, anyMaterial)) continue;
                if (joined) already++;
                else pairs.Add((a.Floor.Id, b.Floor.Id));
            }
            return pairs;
        }

        private static bool Touches(FloorShape a, FloorShape b, bool anyMaterial)
        {
            foreach (FloorEdge e in a.Edges)
            {
                if (FloorSeamFinder.FindOverlaps(e, b.Edges, FloorSeamFinder.JoinTolerance, true, anyMaterial, null).Count > 0)
                    return true;
            }
            return (anyMaterial || a.MainMaterialId == b.MainMaterialId) && Overlaps(a, b);
        }

        private static bool Overlaps(FloorShape a, FloorShape b)
        {
            foreach (Solid s in a.Solids)
            {
                foreach (Solid t in b.Solids)
                {
                    try
                    {
                        Solid r = BooleanOperationsUtils.ExecuteBooleanOperation(s, t, BooleanOperationsType.Intersect);
                        if (r != null && r.Volume > 1e-4) return true;
                    }
                    catch (Exception ex) { DiagLog.Write($"FloorSeam: 重なりを判定できません（{a.Floor.Id} / {b.Floor.Id}）: {ex.Message}"); }
                }
            }
            return false;
        }

        public static Result Join(Document doc, List<(ElementId A, ElementId B)> pairs)
        {
            var r = new Result();
            foreach (var (a, b) in pairs)
            {
                try
                {
                    JoinGeometryUtils.JoinGeometry(doc, doc.GetElement(a), doc.GetElement(b));
                    r.Done++;
                }
                catch (Exception ex)
                {
                    r.Failed++;
                    DiagLog.Write($"FloorSeam: 結合できません（{a} / {b}）: {ex.Message}");
                }
            }
            return r;
        }

        /// <summary>範囲内の床どうしの結合（手動で結合したものを含む）を解除する。</summary>
        public static Result Unjoin(Document doc, List<Floor> floors)
        {
            var r = new Result();
            var scope = new HashSet<ElementId>();
            foreach (Floor f in floors) scope.Add(f.Id);
            foreach (Floor f in floors)
            {
                foreach (ElementId other in JoinGeometryUtils.GetJoinedElements(doc, f))
                {
                    if (!scope.Contains(other) || f.Id.LongValue() > other.LongValue()) continue;
                    try
                    {
                        JoinGeometryUtils.UnjoinGeometry(doc, f, doc.GetElement(other));
                        r.Done++;
                    }
                    catch (Exception ex)
                    {
                        r.Failed++;
                        DiagLog.Write($"FloorSeam: 結合を解除できません（{f.Id} / {other}）: {ex.Message}");
                    }
                }
            }
            return r;
        }
    }
}
