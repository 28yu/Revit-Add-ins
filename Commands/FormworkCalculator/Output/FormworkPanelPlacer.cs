using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.Revit.DB;
using Autodesk.Revit.DB.Structure;
using Tools28.Commands.FormworkCalculator.Engine;

namespace Tools28.Commands.FormworkCalculator.Output
{
    /// <summary>
    /// 長方形の型枠を「型枠パネル」ファミリで配置する。
    /// 鉛直な長方形 → 鉛直パネル、水平な長方形 → 水平パネル。
    /// 斜めの面・L字・穴あき・曲面は対象外 (呼び出し側が DirectShape で作る)。
    /// </summary>
    internal class FormworkPanelPlacer
    {
        private readonly Document _doc;
        private readonly FamilySymbol _vertical;
        private readonly FamilySymbol _horizontal;
        private readonly List<Level> _levels;

        private const double AxisTol = 1e-3;
        private const double MinSize = 0.01; // ≈ 3mm

        internal int PlacedCount { get; private set; }

        // パネルにできなかった型枠の理由別の個数 (完了メッセージ・ログで原因を示すため)
        internal int SkippedInclined { get; private set; }   // 斜めの面
        internal int SkippedNotRect { get; private set; }    // 長方形でない (L字・切り欠き・穴あき等)
        internal int SkippedRotated { get; private set; }    // 長方形だが辺が水平/鉛直に沿っていない
        internal int SkippedOther { get; private set; }      // 小さすぎる・配置失敗など
        internal int SkippedCurved { get; set; }             // 曲面 (呼び出し側で数える)

        private FormworkPanelPlacer(Document doc, FamilySymbol v, FamilySymbol h, List<Level> levels)
        {
            _doc = doc; _vertical = v; _horizontal = h; _levels = levels;
        }

        /// <summary>パネルファミリが読み込まれていれば配置役を返す (無ければ null)。</summary>
        internal static FormworkPanelPlacer TryCreate(Document doc)
        {
            try
            {
                var v = FormworkPanelFamily.FindSymbol(doc, true);
                var h = FormworkPanelFamily.FindSymbol(doc, false);
                if (v == null && h == null) return null;
                if (v != null && !v.IsActive) v.Activate();
                if (h != null && !h.IsActive) h.Activate();
                var levels = new FilteredElementCollector(doc)
                    .OfClass(typeof(Level)).Cast<Level>()
                    .OrderBy(l => l.Elevation).ToList();
                if (levels.Count == 0) return null;
                return new FormworkPanelPlacer(doc, v, h, levels);
            }
            catch (Exception ex)
            {
                FormworkDebugLog.Log($"  [Panel] TryCreate EX: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 型枠の薄板 (piece) が長方形ならパネルを配置して返す。長方形でなければ null。
        /// faceNormal は元の面の外向き法線、facePoint は元の面上の点。
        /// </summary>
        internal FamilyInstance TryPlace(Solid piece, XYZ faceNormal, XYZ facePoint)
        {
            if (piece == null || faceNormal == null || facePoint == null) return null;
            XYZ n = faceNormal.Normalize();
            bool vertical = Math.Abs(n.Z) < AxisTol;
            bool horizontal = Math.Abs(Math.Abs(n.Z) - 1) < AxisTol;
            if (!vertical && !horizontal) { SkippedInclined++; return null; }
            FamilySymbol symbol = vertical ? _vertical : _horizontal;
            if (symbol == null) { SkippedOther++; return null; }

            List<XYZ> corners = GetRectangleCorners(piece, n);
            if (corners == null) { SkippedNotRect++; return null; }

            // 元の面の平面上に投影する (薄板は面から外側/内側に厚みを持つため)
            corners = corners.Select(p => p - n.Multiply((p - facePoint).DotProduct(n))).ToList();

            XYZ u, v;
            if (vertical)
            {
                // ローカル X=u, ローカル Y=n (外向き)。Z × u = n となる u
                u = n.CrossProduct(XYZ.BasisZ).Normalize();
                v = XYZ.BasisZ;
            }
            else
            {
                XYZ e = corners[1] - corners[0];
                u = new XYZ(e.X, e.Y, 0);
                if (u.GetLength() < 1e-9) { SkippedOther++; return null; }
                u = u.Normalize();
                v = XYZ.BasisZ.CrossProduct(u);
            }

            // 辺が u / v に平行か確認 (長方形の向きが合わないものは対象外)
            for (int i = 0; i < 4; i++)
            {
                XYZ e = (corners[(i + 1) % 4] - corners[i]).Normalize();
                if (Math.Abs(Math.Abs(e.DotProduct(u)) - 1) > AxisTol &&
                    Math.Abs(Math.Abs(e.DotProduct(v)) - 1) > AxisTol) { SkippedRotated++; return null; }
            }

            double minU = corners.Min(p => p.DotProduct(u)), maxU = corners.Max(p => p.DotProduct(u));
            double minV = corners.Min(p => p.DotProduct(v)), maxV = corners.Max(p => p.DotProduct(v));
            double width = maxU - minU, second = maxV - minV;
            if (width < MinSize || second < MinSize) { SkippedOther++; return null; }

            XYZ p0 = corners[0];
            XYZ origin = p0 + u.Multiply(minU - p0.DotProduct(u)) + v.Multiply(minV - p0.DotProduct(v));
            double z = origin.Z;
            // 下向きの面 (梁底・スラブ下面) は厚みを下側に出す
            if (horizontal && n.Z < 0) z -= FormworkPanelFamily.Thickness;

            try
            {
                Level level = PickLevel(z);
                var inst = _doc.Create.NewFamilyInstance(
                    new XYZ(origin.X, origin.Y, level.Elevation), symbol, level, StructuralType.NonStructural);
                if (inst == null) { SkippedOther++; return null; }

                SetOffsetFromLevel(inst, z - level.Elevation);
                SetLength(inst, FormworkPanelFamily.ParamWidth, width);
                SetLength(inst, vertical ? FormworkPanelFamily.ParamHeight : FormworkPanelFamily.ParamDepth, second);

                double angle = Math.Atan2(u.Y, u.X);
                if (Math.Abs(angle) > 1e-9)
                {
                    var axis = Line.CreateBound(
                        new XYZ(origin.X, origin.Y, level.Elevation),
                        new XYZ(origin.X, origin.Y, level.Elevation + 1));
                    ElementTransformUtils.RotateElement(_doc, inst.Id, axis, angle);
                }
                PlacedCount++;
                return inst;
            }
            catch (Exception ex)
            {
                FormworkDebugLog.Log($"  [Panel] place EX: {ex.Message}");
                SkippedOther++;
                return null;
            }
        }

        private Level PickLevel(double z)
        {
            Level best = _levels[0];
            foreach (var l in _levels)
            {
                if (l.Elevation <= z + 1e-6) best = l;
                else break;
            }
            return best;
        }

        /// <summary>
        /// 薄板の、法線が ±n の平面から長方形の 4 頂点を取り出す。
        /// 穴が無く、4 本の直線でできた長方形でなければ null。
        /// </summary>
        private static List<XYZ> GetRectangleCorners(Solid piece, XYZ n)
        {
            foreach (Face f in piece.Faces)
            {
                if (!(f is PlanarFace pf)) continue;
                if (Math.Abs(Math.Abs(pf.FaceNormal.DotProduct(n)) - 1) > AxisTol) continue;

                var loops = pf.GetEdgesAsCurveLoops();
                if (loops == null || loops.Count != 1) return null;
                var pts = new List<XYZ>();
                foreach (Curve c in loops[0])
                {
                    if (!(c is Line)) return null;
                    pts.Add(c.GetEndPoint(0));
                }
                // 同一直線上に分かれた辺 (途中の頂点) を取り除く
                pts = RemoveCollinear(pts);
                if (pts.Count != 4) return null;
                for (int i = 0; i < 4; i++)
                {
                    XYZ a = (pts[(i + 1) % 4] - pts[i]).Normalize();
                    XYZ b = (pts[(i + 2) % 4] - pts[(i + 1) % 4]).Normalize();
                    if (Math.Abs(a.DotProduct(b)) > AxisTol) return null;
                }
                return pts;
            }
            return null;
        }

        private static List<XYZ> RemoveCollinear(List<XYZ> pts)
        {
            var result = new List<XYZ>();
            int count = pts.Count;
            for (int i = 0; i < count; i++)
            {
                XYZ prev = pts[(i - 1 + count) % count], cur = pts[i], next = pts[(i + 1) % count];
                XYZ a = cur - prev, b = next - cur;
                if (a.GetLength() < 1e-9) continue;
                if (b.GetLength() < 1e-9) { result.Add(cur); continue; }
                if (a.Normalize().CrossProduct(b.Normalize()).GetLength() < 1e-6) continue;
                result.Add(cur);
            }
            return result;
        }

        private static void SetLength(Element e, string name, double value)
        {
            var p = e.LookupParameter(name);
            if (p != null && !p.IsReadOnly) p.Set(value);
        }

        /// <summary>「レベルからの高さ (オフセット)」を設定する。Revit の版で名前が違うため両方試す。</summary>
        internal static void SetOffsetFromLevel(Element e, double offset)
        {
            foreach (var bip in new[]
            {
                BuiltInParameter.INSTANCE_ELEVATION_PARAM,
                BuiltInParameter.INSTANCE_FREE_HOST_OFFSET_PARAM,
            })
            {
                try
                {
                    var p = e.get_Parameter(bip);
                    if (p != null && !p.IsReadOnly && p.Set(offset)) return;
                }
                catch { }
            }
        }
    }
}
