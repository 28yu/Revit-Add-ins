using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.Revit.DB;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>
    /// 平面図で、床の境目が壁・柱・上に載った床などに隠れているかを調べる。
    /// 隠れている所に白い線を描くと、手前にある壁などの表示まで消してしまうため。
    /// </summary>
    internal class SeamOcclusion
    {
        private class Blocker
        {
            public Element Element;
            public Transform LinkTransform;   // リンク内の要素だけ
            public XYZ Min, Max;
            private List<KeyValuePair<Solid, BoundingBoxXYZ>> _solids;

            public List<KeyValuePair<Solid, BoundingBoxXYZ>> GetSolids(View view)
            {
                if (_solids != null) return _solids;
                _solids = new List<KeyValuePair<Solid, BoundingBoxXYZ>>();
                try
                {
                    // ビューを指定すると、そのビューで実際に見えている形だけが返る（ファミリの平面表現など）
                    var opt = LinkTransform == null
                        ? new Options { View = view }
                        : new Options { DetailLevel = ViewDetailLevel.Fine };
                    foreach (Solid s in FloorSeamFinder.Solids(Element.get_Geometry(opt)))
                    {
                        Solid w = LinkTransform == null ? s : SolidUtils.CreateTransformed(s, LinkTransform);
                        BoundingBoxXYZ b = w.GetBoundingBox();
                        WorldBox(b, b.Transform, out XYZ min, out XYZ max);
                        _solids.Add(new KeyValuePair<Solid, BoundingBoxXYZ>(w, new BoundingBoxXYZ { Min = min, Max = max }));
                    }
                }
                catch (Exception ex) { DiagLog.Write($"FloorSeam: 要素 {Element.Id} の形状を読めません: {ex.Message}"); }
                return _solids;
            }
        }

        private static readonly BuiltInCategory[] LinkCategories =
        {
            BuiltInCategory.OST_Walls, BuiltInCategory.OST_Columns, BuiltInCategory.OST_StructuralColumns,
            BuiltInCategory.OST_Floors, BuiltInCategory.OST_CurtainWallPanels, BuiltInCategory.OST_CurtainWallMullions,
            BuiltInCategory.OST_Stairs, BuiltInCategory.OST_GenericModel, BuiltInCategory.OST_StructuralFraming,
            BuiltInCategory.OST_Doors, BuiltInCategory.OST_Windows,
        };

        private readonly View _view;
        private readonly double _cutZ;
        private readonly double _halfWidth;
        private readonly List<Blocker> _blockers = new List<Blocker>();

        /// <param name="halfWidth">白い線の太さの半分（モデル上の寸法）。この幅の中に壁などがあれば隠れているとみなす。</param>
        public SeamOcclusion(Document doc, View view, double cutZ, double halfWidth, List<FloorShape> floors)
        {
            _view = view;
            _cutZ = cutZ;
            _halfWidth = halfWidth;
            if (floors.Count == 0) return;

            double x0 = floors.Min(f => f.Box.Min.X), y0 = floors.Min(f => f.Box.Min.Y);
            double x1 = floors.Max(f => f.Box.Max.X), y1 = floors.Max(f => f.Box.Max.Y);
            double z0 = floors.Min(f => f.Box.Min.Z);

            void Add(Element e, Transform tr)
            {
                BoundingBoxXYZ b = e.get_BoundingBox(null);
                if (b == null) return;
                WorldBox(b, tr ?? Transform.Identity, out XYZ min, out XYZ max);
                if (max.Z <= z0 || min.Z >= cutZ) return;
                if (max.X < x0 || min.X > x1 || max.Y < y0 || min.Y > y1) return;
                _blockers.Add(new Blocker { Element = e, LinkTransform = tr, Min = min, Max = max });
            }

            foreach (Element e in new FilteredElementCollector(doc, view.Id).WhereElementIsNotElementType())
            {
                if (e is RevitLinkInstance link)
                {
                    try { AddLink(link, view, Add); }
                    catch (Exception ex) { DiagLog.Write($"FloorSeam: リンク {link.Id} を読めません: {ex.Message}"); }
                    continue;
                }
                if (e is ImportInstance || e is SpatialElement || e.ViewSpecific) continue;
                if (e.Category == null || e.Category.CategoryType != CategoryType.Model) continue;
                Add(e, null);
            }
        }

        private static void AddLink(RevitLinkInstance link, View view, Action<Element, Transform> add)
        {
            Document ld = link.GetLinkDocument();
            if (ld == null) return;
            var cats = LinkCategories.Where(c =>
            {
                try { return !view.GetCategoryHidden(new ElementId(c)); } catch { return true; }
            }).ToList();
            if (cats.Count == 0) return;
            Transform tr = link.GetTotalTransform();
            foreach (Element e in new FilteredElementCollector(ld).WhereElementIsNotElementType()
                         .WherePasses(new ElementMulticategoryFilter(cats)))
                add(e, tr);
        }

        /// <summary>輪郭の近くにある要素だけに絞り、点が見えるかを調べる関数を返す。</summary>
        public Func<XYZ, XYZ, bool> TesterFor(FloorEdge edge, ElementId a, ElementId b)
        {
            double w = _halfWidth;
            double zMin = Math.Min(edge.Z0, edge.Z1);
            var near = _blockers.Where(k =>
                k.Max.X >= edge.MinX - w && k.Min.X <= edge.MaxX + w &&
                k.Max.Y >= edge.MinY - w && k.Min.Y <= edge.MaxY + w &&
                k.Max.Z > zMin + 2 * FloorSeamFinder.Mm &&
                (k.LinkTransform != null || (k.Element.Id != a && k.Element.Id != b))).ToList();
            if (near.Count == 0) return null;

            return (p, side) => !IsCovered(near, p)
                && !IsCovered(near, p + side * w) && !IsCovered(near, p - side * w);
        }

        private bool IsCovered(List<Blocker> near, XYZ p)
        {
            double z0 = p.Z + 2 * FloorSeamFinder.Mm;
            if (_cutZ - z0 < 1 * FloorSeamFinder.Mm) return false;
            Line ray = null;
            foreach (Blocker k in near)
            {
                if (!InBox(k.Min, k.Max, p, z0)) continue;
                foreach (var s in k.GetSolids(_view))
                {
                    if (!InBox(s.Value.Min, s.Value.Max, p, z0)) continue;
                    if (ray == null)
                        ray = Line.CreateBound(new XYZ(p.X, p.Y, z0), new XYZ(p.X, p.Y, Math.Max(_cutZ, z0 + 1 * FloorSeamFinder.Mm)));
                    try
                    {
                        var r = s.Key.IntersectWithCurve(ray, new SolidCurveIntersectionOptions());
                        if (r != null && r.SegmentCount > 0) return true;
                    }
                    catch { return true; }   // 判定できない所は、描かない（ほかの表示を消さない）側に倒す
                }
            }
            return false;
        }

        private bool InBox(XYZ min, XYZ max, XYZ p, double z0) =>
            p.X >= min.X && p.X <= max.X && p.Y >= min.Y && p.Y <= max.Y && max.Z > z0 && min.Z < _cutZ;

        private static void WorldBox(BoundingBoxXYZ b, Transform tr, out XYZ min, out XYZ max)
        {
            double x0 = double.MaxValue, y0 = x0, z0 = x0, x1 = double.MinValue, y1 = x1, z1 = x1;
            for (int i = 0; i < 8; i++)
            {
                XYZ p = tr.OfPoint(new XYZ(
                    (i & 1) == 0 ? b.Min.X : b.Max.X, (i & 2) == 0 ? b.Min.Y : b.Max.Y, (i & 4) == 0 ? b.Min.Z : b.Max.Z));
                x0 = Math.Min(x0, p.X); y0 = Math.Min(y0, p.Y); z0 = Math.Min(z0, p.Z);
                x1 = Math.Max(x1, p.X); y1 = Math.Max(y1, p.Y); z1 = Math.Max(z1, p.Z);
            }
            min = new XYZ(x0, y0, z0); max = new XYZ(x1, y1, z1);
        }
    }
}
