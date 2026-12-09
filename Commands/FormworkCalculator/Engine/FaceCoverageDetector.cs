using System;
using System.Collections.Generic;
using Autodesk.Revit.DB;
using Tools28.Commands.FormworkCalculator.Models;

namespace Tools28.Commands.FormworkCalculator.Engine
{
    /// <summary>
    /// マスの面・曲面が「一部だけ」ほかの要素 (床など) に覆われているとき、その割合を求める。
    ///
    /// ContactFaceDetector の部分接触は「平らな面どうしが向かい合う」場合しか正しく扱えない。
    /// マスの曲面に床が取り付く箇所では接触が見つからず、覆われた部分にも型枠ができていた。
    /// また部分接触の表示処理は面を平らな板として作るため、R の型枠が片側だけ真っすぐになっていた。
    ///
    /// ここでは面の上の点を格子状に取り、各点のすぐ外側がほかの要素の中かを調べる。
    ///  - 覆われた割合 → 型枠面積から差し引く (FaceInfo.CoveredFraction)
    ///  - 覆っている要素のソリッド → 表示用の型枠の形から差し引く (FaceInfo.CoveringSolids)
    ///  - 95% 以上覆われていれば面全体を型枠不要 (接触控除) にする
    /// </summary>
    internal static class FaceCoverageDetector
    {
        private const int Grid = 8;                  // 9×9 = 最大 81 点
        private const double OffsetFeet = 0.0164;    // ≈ 5mm 外側の点で調べる
        private const double InsideTolFeet = 0.005;  // ≈ 1.5mm
        private const double BBMarginFeet = 0.05;

        internal static void Run(List<ContactFaceDetector.ElementFacesContext> contexts)
        {
            if (contexts == null || contexts.Count < 2) return;
            int facesCovered = 0, facesDemoted = 0;

            foreach (var ca in contexts)
            {
                if (ca?.Faces == null) continue;
                bool isMass = ca.Category == CategoryGroup.Mass;

                // 近くの要素だけを候補にする
                var near = new List<ContactFaceDetector.ElementFacesContext>();
                foreach (var cb in contexts)
                {
                    if (cb == null || cb.ElementId == ca.ElementId) continue;
                    if (cb.Solids == null || cb.Solids.Count == 0 || cb.BB == null || ca.BB == null) continue;
                    if (Overlap(ca.BB, cb.BB, BBMarginFeet)) near.Add(cb);
                }
                if (near.Count == 0) continue;

                foreach (var fi in ca.Faces)
                {
                    if (fi?.Face == null || fi.FaceType != FaceType.FormworkRequired) continue;
                    // 対象: マスの面すべてと、ほかの要素の曲面 (平らな面どうしは従来の部分接触で扱う)
                    if (!isMass && fi.Face is PlanarFace) continue;

                    int tested = 0, covered = 0;
                    var hitIds = new HashSet<int>();
                    BoundingBoxUV bb;
                    try { bb = fi.Face.GetBoundingBox(); } catch { continue; }
                    for (int i = 0; i <= Grid; i++)
                    {
                        for (int j = 0; j <= Grid; j++)
                        {
                            double u = bb.Min.U + (bb.Max.U - bb.Min.U) * (0.03 + 0.94 * i / Grid);
                            double v = bb.Min.V + (bb.Max.V - bb.Min.V) * (0.03 + 0.94 * j / Grid);
                            var uv = new UV(u, v);
                            XYZ p, n;
                            try
                            {
                                if (!fi.Face.IsInside(uv)) continue;
                                p = fi.Face.Evaluate(uv);
                                n = fi.Face.ComputeNormal(uv)?.Normalize() ?? fi.Normal;
                            }
                            catch { continue; }
                            if (p == null || n == null) continue;
                            tested++;
                            XYZ q = p + n.Multiply(OffsetFeet);
                            foreach (var cb in near)
                            {
                                if (!InBox(q, cb.BB, BBMarginFeet)) continue;
                                if (BuriedFaceDetector.IsPointInsideAnySolid(q, cb.Solids, InsideTolFeet))
                                {
                                    covered++;
                                    hitIds.Add(cb.ElementId);
                                    break;
                                }
                            }
                        }
                    }
                    if (tested == 0 || covered == 0) continue;

                    double frac = (double)covered / tested;
                    if (frac >= 0.95)
                    {
                        fi.FaceType = FaceType.DeductedContact;
                        facesDemoted++;
                    }
                    else
                    {
                        fi.CoveredFraction = frac;
                        var solids = new List<Solid>();
                        foreach (var cb in near)
                            if (hitIds.Contains(cb.ElementId)) solids.AddRange(cb.Solids);
                        fi.CoveringSolids = solids;
                        // 部分接触 (平らな面の前提) は使わない。二重に差し引かないため
                        fi.PartialContacts.Clear();
                        facesCovered++;
                    }

                    if (FormworkDebugLog.Enabled)
                        FormworkDebugLog.Log(
                            $"  [Coverage] E{ca.ElementId} face kind={fi.Face.GetType().Name} " +
                            $"area={fi.Area * 0.092903:F3}m² covered={covered}/{tested} ({frac:P0}) " +
                            $"by E{string.Join(",E", hitIds)}" +
                            (frac >= 0.95 ? " → 型枠不要" : " → 覆われた分を差し引く"));
                }
            }

            FormworkDebugLog.Log(
                $"[Coverage] partly covered faces={facesCovered} fully covered (demoted)={facesDemoted}");
        }

        private static bool Overlap(BoundingBoxXYZ a, BoundingBoxXYZ b, double m)
        {
            return a.Min.X <= b.Max.X + m && a.Max.X >= b.Min.X - m
                && a.Min.Y <= b.Max.Y + m && a.Max.Y >= b.Min.Y - m
                && a.Min.Z <= b.Max.Z + m && a.Max.Z >= b.Min.Z - m;
        }

        private static bool InBox(XYZ p, BoundingBoxXYZ b, double m)
        {
            return p.X >= b.Min.X - m && p.X <= b.Max.X + m
                && p.Y >= b.Min.Y - m && p.Y <= b.Max.Y + m
                && p.Z >= b.Min.Z - m && p.Z <= b.Max.Z + m;
        }
    }
}
