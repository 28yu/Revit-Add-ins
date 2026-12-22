using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.Revit.DB;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>床の上面の輪郭の1本。平面図で見える線を調べるため、高さ 0 の平面に落として持つ。</summary>
    internal class FloorEdge
    {
        public Curve Flat;
        public double Z0, Z1;
        /// <summary>進行方向の左側が床の内側なら +1、右側なら -1。</summary>
        public int InnerSide;
        public ElementId MaterialId;
        public double MinX, MinY, MaxX, MaxY;

        public double ZAt(double t) => Z0 + (Z1 - Z0) * t;

        /// <summary>その位置での、床の内側へ向かう向き（長さ1）。</summary>
        public XYZ InnerDir(double t)
        {
            XYZ d = Flat.ComputeDerivatives(t, true).BasisX.Normalize();
            return new XYZ(-d.Y * InnerSide, d.X * InnerSide, 0);
        }

        public bool BoxNear(FloorEdge o, double tol) =>
            MinX <= o.MaxX + tol && o.MinX <= MaxX + tol && MinY <= o.MaxY + tol && o.MinY <= MaxY + tol;
    }

    /// <summary>床1枚分の形状。</summary>
    internal class FloorShape
    {
        public Floor Floor;
        public BoundingBoxXYZ Box;
        public List<Solid> Solids = new List<Solid>();
        public List<FloorEdge> Edges = new List<FloorEdge>();
        /// <summary>いちばん大きい上面のマテリアル。</summary>
        public ElementId MainMaterialId = ElementId.InvalidElementId;
    }

    /// <summary>隣り合う床の境目の1区間。Curve は高さ 0 の平面上。</summary>
    internal class Seam
    {
        public Curve Curve;
        public double MinX, MinY, MaxX, MaxY;
    }

    /// <summary>床の輪郭を取り出し、隣り合う床の境目を探す。</summary>
    internal static class FloorSeamFinder
    {
        internal const double Mm = 1 / 304.8;
        /// <summary>境目とみなす、輪郭どうしの距離（平面図の線を消すとき）。</summary>
        internal const double HideTolerance = 3 * Mm;
        /// <summary>境目とみなす、輪郭どうしの距離（結合するとき。離れていると結合できないため厳しくする）。</summary>
        internal const double JoinTolerance = 0.5 * Mm;
        internal const double SameLevelTolerance = 1 * Mm;
        internal const double SampleStep = 50 * Mm;
        internal const double MinSeamLength = 10 * Mm;

        public static List<FloorShape> ReadShapes(IEnumerable<Floor> floors)
        {
            var list = new List<FloorShape>();
            foreach (Floor f in floors)
            {
                try
                {
                    var s = ReadShape(f);
                    if (s != null) list.Add(s);
                }
                catch (Exception ex) { DiagLog.Write($"FloorSeam: 床 {f.Id} の形状を読めません: {ex.Message}"); }
            }
            return list;
        }

        /// <summary>外形の箱が触れている床の組。</summary>
        public static IEnumerable<(FloorShape A, FloorShape B)> NearPairs(List<FloorShape> shapes, double tol)
        {
            var order = shapes.OrderBy(s => s.Box.Min.X).ToList();
            for (int i = 0; i < order.Count; i++)
            {
                for (int j = i + 1; j < order.Count; j++)
                {
                    if (order[j].Box.Min.X > order[i].Box.Max.X + tol) break;
                    if (order[j].Box.Min.Y > order[i].Box.Max.Y + tol) continue;
                    if (order[i].Box.Min.Y > order[j].Box.Max.Y + tol) continue;
                    yield return (order[i], order[j]);
                }
            }
        }

        /// <summary>
        /// 輪郭 a のうち、輪郭群 others と「床が反対側どうしで」重なる区間を返す。
        /// 上下に積まれた床の外周（同じ側どうし）は境目ではないので含めない。
        /// </summary>
        /// <param name="visibleAt">その位置（x, y, 上側の高さ）が条件を満たすか。null なら調べない。</param>
        public static List<KeyValuePair<double, double>> FindOverlaps(FloorEdge a, IList<FloorEdge> others,
            double tol, bool includeStep, bool anyMaterial, Func<XYZ, XYZ, bool> visibleAt)
        {
            var near = others.Where(b => a.BoxNear(b, tol)
                && (anyMaterial || a.MaterialId == b.MaterialId)).ToList();
            if (near.Count == 0) return new List<KeyValuePair<double, double>>();

            double len = a.Flat.Length;
            bool Test(double t)
            {
                XYZ p = a.Flat.Evaluate(t, true);
                XYZ ia = a.InnerDir(t);
                double za = a.ZAt(t);
                foreach (var b in near)
                {
                    IntersectionResult r = b.Flat.Project(p);
                    if (r == null || r.Distance > tol) continue;
                    double tb = b.Flat.ComputeNormalizedParameter(r.Parameter);
                    tb = Math.Max(0, Math.Min(1, tb));
                    if (ia.DotProduct(b.InnerDir(tb)) > -0.99) continue;   // 平行で、床が反対側にあるものだけ
                    double zb = b.ZAt(tb);
                    if (!includeStep && Math.Abs(za - zb) > SameLevelTolerance) continue;
                    if (visibleAt == null || visibleAt(new XYZ(p.X, p.Y, Math.Max(za, zb)), ia)) return true;
                }
                return false;
            }

            return IntervalFinder.Find(Test, len, SampleStep)
                .Where(k => (k.Value - k.Key) * len >= MinSeamLength).ToList();
        }

        public static Seam CreateSeam(Curve flat, double t0, double t1)
        {
            Curve c = flat.Clone();
            if (t0 > 0 || t1 < 1) c.MakeBound(flat.ComputeRawParameter(t0), flat.ComputeRawParameter(t1));
            var s = new Seam { Curve = c };
            SetBox(c, out s.MinX, out s.MinY, out s.MaxX, out s.MaxY);
            return s;
        }

        private static FloorShape ReadShape(Floor floor)
        {
            BoundingBoxXYZ box = floor.get_BoundingBox(null);
            GeometryElement ge = floor.get_Geometry(new Options { DetailLevel = ViewDetailLevel.Fine });
            if (box == null || ge == null) return null;

            var shape = new FloorShape { Floor = floor, Box = box };
            shape.Solids.AddRange(Solids(ge));
            double maxArea = 0;
            foreach (Solid solid in shape.Solids)
            {
                foreach (Face face in solid.Faces)
                {
                    if (!IsTop(face)) continue;
                    if (face.Area > maxArea) { maxArea = face.Area; shape.MainMaterialId = face.MaterialElementId; }
                    foreach (EdgeArray loop in face.EdgeLoops)
                    {
                        foreach (Edge edge in loop)
                        {
                            // 同じ床の中の折れ線（上面どうしの境）は輪郭ではない
                            Face f0 = edge.GetFace(0), f1 = edge.GetFace(1);
                            if (f0 != null && f1 != null && IsTop(f0) && IsTop(f1)) continue;
                            AddEdges(shape.Edges, edge.AsCurve(), face);
                        }
                    }
                }
            }
            return shape;
        }

        private static bool IsTop(Face face)
        {
            if (face is PlanarFace pf) return pf.FaceNormal.Z > 0.01;
            BoundingBoxUV b = face.GetBoundingBox();
            return face.ComputeNormal((b.Min + b.Max) / 2).Z > 0.01;
        }

        private static void AddEdges(List<FloorEdge> edges, Curve curve, Face face)
        {
            if (curve == null) return;
            if (curve is Arc arc && arc.IsBound && Math.Abs(Math.Abs(arc.Normal.Z) - 1) < 1e-6)
            {
                double z = arc.GetEndPoint(0).Z;
                Curve flat = arc.CreateTransformed(Transform.CreateTranslation(new XYZ(0, 0, -z)));
                AddEdge(edges, flat, z, z, face);
                return;
            }
            // 直線はそのまま、だ円・スプラインなどは短い直線に分けて扱う
            IList<XYZ> pts = curve is Line
                ? new List<XYZ> { curve.GetEndPoint(0), curve.GetEndPoint(1) }
                : curve.Tessellate();
            for (int i = 1; i < pts.Count; i++)
            {
                XYZ p = new XYZ(pts[i - 1].X, pts[i - 1].Y, 0), q = new XYZ(pts[i].X, pts[i].Y, 0);
                if (p.DistanceTo(q) < 1 * Mm) continue;
                AddEdge(edges, Line.CreateBound(p, q), pts[i - 1].Z, pts[i].Z, face);
            }
        }

        private static void AddEdge(List<FloorEdge> edges, Curve flat, double z0, double z1, Face face)
        {
            var e = new FloorEdge { Flat = flat, Z0 = z0, Z1 = z1, MaterialId = face.MaterialElementId, InnerSide = 1 };
            XYZ mid = flat.Evaluate(0.5, true);
            XYZ left = e.InnerDir(0.5) * (2 * Mm);
            var c = new XYZ(mid.X, mid.Y, e.ZAt(0.5));
            bool l = face.Project(c + left) != null, r = face.Project(c - left) != null;
            if (l == r) return;   // 内側がどちらか分からない（極端に細い部分など）
            e.InnerSide = l ? 1 : -1;
            SetBox(flat, out e.MinX, out e.MinY, out e.MaxX, out e.MaxY);
            edges.Add(e);
        }

        private static void SetBox(Curve c, out double x0, out double y0, out double x1, out double y1)
        {
            IList<XYZ> pts = c.Tessellate();
            // 円弧は折れ線の外側へふくらむので少し広げる
            double pad = c is Line ? 0 : 20 * Mm;
            x0 = pts.Min(p => p.X) - pad; y0 = pts.Min(p => p.Y) - pad;
            x1 = pts.Max(p => p.X) + pad; y1 = pts.Max(p => p.Y) + pad;
        }

        internal static IEnumerable<Solid> Solids(GeometryElement ge)
        {
            if (ge == null) yield break;
            foreach (GeometryObject o in ge)
            {
                if (o is Solid s) { if (s.Faces.Size > 0 && s.Volume > 1e-9) yield return s; }
                else if (o is GeometryInstance gi)
                    foreach (Solid t in Solids(gi.GetInstanceGeometry())) yield return t;
            }
        }
    }
}
