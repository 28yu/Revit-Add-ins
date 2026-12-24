using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.Revit.DB;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>
    /// 以前の方式（境目に白い詳細線を重ねる）で描いた線を探す。今はラインワークで消すので、残っている線の片付けにだけ使う。
    /// </summary>
    internal static class FloorSeamLineService
    {
        /// <summary>
        /// 白い線の線種名。片付けるときの検索キーなので多言語化しない。
        /// ※「非表示」を含めないこと。含めると「印刷しない注釈」の対象になり、印刷時に白い線が隠れて境目が見えてしまう。
        /// </summary>
        public const string LineStyleName = "28T_床境目消し";

        public static bool IsSupported(View view) =>
            view is ViewPlan vp && !vp.IsTemplate && vp.ViewDirection.Z > 0.99
            && (vp.ViewType == ViewType.FloorPlan || vp.ViewType == ViewType.EngineeringPlan || vp.ViewType == ViewType.AreaPlan);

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

        private static Category FindStyle(Document doc)
        {
            CategoryNameMap map = doc.Settings.Categories.get_Item(BuiltInCategory.OST_Lines).SubCategories;
            return map.Contains(LineStyleName) ? map.get_Item(LineStyleName) : null;
        }
    }
}
