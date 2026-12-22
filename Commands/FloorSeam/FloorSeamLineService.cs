using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.Revit.DB;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>
    /// 平面ビューで、隣り合う床の境目に白い詳細線を重ねて線を見えなくする／その白い線を削除する。
    /// （エッジを直接「非表示」にするラインワークは API が無いため）
    /// </summary>
    internal static class FloorSeamLineService
    {
        /// <summary>
        /// 白い線の線種名。再実行・元に戻すときの検索キーなので多言語化しない。
        /// ※「非表示」を含めないこと。含めると「印刷しない注釈」の対象になり、印刷時に白い線が隠れて境目が見えてしまう。
        /// </summary>
        public const string LineStyleName = "28T_床境目消し";

        /// <summary>白い線の太さの半分とみなす、紙の上の寸法。</summary>
        private const double PaperHalfWidth = 0.2 * FloorSeamFinder.Mm;

        public static bool IsSupported(View view) =>
            view is ViewPlan vp && !vp.IsTemplate && vp.ViewDirection.Z > 0.99
            && (vp.ViewType == ViewType.FloorPlan || vp.ViewType == ViewType.EngineeringPlan || vp.ViewType == ViewType.AreaPlan);

        /// <summary>境目を探す（モデルは変更しない）。</summary>
        public static List<Seam> FindSeams(Document doc, ViewPlan view, List<FloorShape> shapes, bool includeStep, bool anyMaterial)
        {
            double cutZ = GetCutElevation(doc, view);
            var targets = shapes.Where(s => s.Box.Min.Z < cutZ).ToList();
            double half = PaperHalfWidth * Math.Max(1, view.Scale);
            var occlusion = new SeamOcclusion(doc, view, cutZ, half, targets);

            var seams = new List<Seam>();
            foreach (var pair in FloorSeamFinder.NearPairs(targets, FloorSeamFinder.HideTolerance))
            {
                foreach (FloorEdge a in pair.A.Edges)
                {
                    if (!pair.B.Edges.Any(b => a.BoxNear(b, FloorSeamFinder.HideTolerance))) continue;
                    var visible = occlusion.TesterFor(a, pair.A.Floor.Id, pair.B.Floor.Id);
                    foreach (var k in FloorSeamFinder.FindOverlaps(a, pair.B.Edges, FloorSeamFinder.HideTolerance,
                                 includeStep, anyMaterial, visible))
                        seams.Add(FloorSeamFinder.CreateSeam(a.Flat, k.Key, k.Value));
                }
            }
            return TrimEnds(seams, half);
        }

        /// <summary>
        /// 線の端を少し縮める。端の先に床の外周や壁の線があるとき、白い線がその線を欠けさせないため。
        /// ほかの境目につながる端（十字・T字）は、点が残らないようそのままにする。
        /// </summary>
        private static List<Seam> TrimEnds(List<Seam> seams, double half)
        {
            double tol = 2 * FloorSeamFinder.HideTolerance;
            bool Connected(Seam self, XYZ p) => seams.Any(o => o != self
                && p.X >= o.MinX - tol && p.X <= o.MaxX + tol && p.Y >= o.MinY - tol && p.Y <= o.MaxY + tol
                && o.Curve.Distance(p) <= tol);

            var result = new List<Seam>();
            foreach (Seam s in seams)
            {
                double len = s.Curve.Length;
                double t0 = Connected(s, s.Curve.GetEndPoint(0)) ? 0 : half / len;
                double t1 = Connected(s, s.Curve.GetEndPoint(1)) ? 1 : 1 - half / len;
                if ((t1 - t0) * len < FloorSeamFinder.MinSeamLength) continue;
                result.Add(FloorSeamFinder.CreateSeam(s.Curve, t0, t1));
            }
            return result;
        }

        /// <summary>白い線を描く。描けた本数を返す。</summary>
        public static int Draw(Document doc, ViewPlan view, List<Seam> seams)
        {
            if (seams.Count == 0) return 0;
            Category cat = EnsureStyle(doc);
            doc.Regenerate();
            GraphicsStyle style = cat.GetGraphicsStyle(GraphicsStyleType.Projection);

            // カテゴリの上書きなどに左右されないよう、色・太さは線ごとに指定する
            var ogs = new OverrideGraphicSettings()
                .SetProjectionLineColor(new Color(255, 255, 255))
                .SetProjectionLinePatternId(LinePatternElement.GetSolidPatternId())
                .SetProjectionLineWeight(GetLineWeight(doc, view));

            double z = view.GenLevel?.ProjectElevation ?? view.Origin.Z;
            Transform up = Transform.CreateTranslation(new XYZ(0, 0, z));
            int count = 0;
            foreach (Seam s in seams)
            {
                if (s.Curve.Length <= doc.Application.ShortCurveTolerance) continue;
                try
                {
                    DetailCurve dc = doc.Create.NewDetailCurve(view, s.Curve.CreateTransformed(up));
                    dc.LineStyle = style;
                    view.SetElementOverrides(dc.Id, ogs);
                    count++;
                }
                catch (Exception ex) { DiagLog.Write($"FloorSeam: 線を描けませんでした: {ex.Message}"); }
            }
            return count;
        }

        /// <summary>このビューにある、このツールが描いた線。floors を渡すと、その床の輪郭の上にある線だけ。</summary>
        public static List<ElementId> FindLines(Document doc, ViewPlan view, List<FloorShape> floors)
        {
            Category cat = FindStyle(doc);
            if (cat == null) return new List<ElementId>();

            // 従属ビューでは、詳細線の持ち主が親ビューになることがある
            var owners = new List<ElementId> { view.Id };
            ElementId primary = view.GetPrimaryViewId();
            if (primary != ElementId.InvalidElementId) owners.Add(primary);

            var result = new List<ElementId>();
            foreach (ElementId owner in owners)
            {
                foreach (CurveElement ce in new FilteredElementCollector(doc).OwnedByView(owner)
                             .OfClass(typeof(CurveElement)).Cast<CurveElement>())
                {
                    if ((ce.LineStyle as GraphicsStyle)?.GraphicsStyleCategory?.Id != cat.Id) continue;
                    if (floors != null && !IsOnFloorEdge(ce.GeometryCurve, floors)) continue;
                    result.Add(ce.Id);
                }
            }
            return result;
        }

        private static bool IsOnFloorEdge(Curve c, List<FloorShape> floors)
        {
            XYZ m = c.Evaluate(0.5, true);
            var p = new XYZ(m.X, m.Y, 0);
            double tol = 2 * FloorSeamFinder.HideTolerance;
            return floors.Any(f => f.Edges.Any(e =>
                p.X >= e.MinX - tol && p.X <= e.MaxX + tol && p.Y >= e.MinY - tol && p.Y <= e.MaxY + tol
                && e.Flat.Distance(p) <= tol));
        }

        private static double GetCutElevation(Document doc, ViewPlan view)
        {
            PlanViewRange range = view.GetViewRange();
            double offset = range.GetOffset(PlanViewPlane.CutPlane);
            var level = doc.GetElement(range.GetLevelId(PlanViewPlane.CutPlane)) as Level ?? view.GenLevel;
            return (level?.ProjectElevation ?? 0) + offset;
        }

        private static int GetLineWeight(Document doc, View view)
        {
            int w = -1;
            var id = new ElementId(BuiltInCategory.OST_Floors);
            try { w = view.GetCategoryOverrides(id).ProjectionLineWeight; } catch { }
            if (w < 1) w = Category.GetCategory(doc, id)?.GetLineWeight(GraphicsStyleType.Projection) ?? 1;
            return Math.Max(1, Math.Min(16, w + 2));   // 床の線がはみ出さないよう少し太くする
        }

        private static Category FindStyle(Document doc)
        {
            CategoryNameMap map = doc.Settings.Categories.get_Item(BuiltInCategory.OST_Lines).SubCategories;
            return map.Contains(LineStyleName) ? map.get_Item(LineStyleName) : null;
        }

        private static Category EnsureStyle(Document doc)
        {
            Category cat = FindStyle(doc);
            if (cat != null) return cat;
            Categories cats = doc.Settings.Categories;
            cat = cats.NewSubcategory(cats.get_Item(BuiltInCategory.OST_Lines), LineStyleName);
            cat.LineColor = new Color(255, 255, 255);
            cat.SetLineWeight(3, GraphicsStyleType.Projection);
            return cat;
        }
    }
}
