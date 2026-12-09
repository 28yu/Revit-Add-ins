using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Autodesk.Revit.DB;
using Tools28.Commands.GenericModelMerge.Services;

namespace Tools28.Commands.FormworkCalculator.Engine
{
    /// <summary>
    /// 手で寸法を変えられる「型枠パネル」ファミリ (鉛直用・水平用の 2 種) を
    /// 一般モデルのテンプレートから自動で作り、プロジェクトに読み込む。
    ///
    ///   鉛直パネル: 幅 (ローカル X) × 高さ (Z)。厚さはローカル +Y 方向 (=型枠面の外向き)
    ///   水平パネル: 幅 (ローカル X) × 奥行 (ローカル Y)。厚さは +Z 方向
    ///
    /// どちらもレベル基準の非ホストファミリなので、プロパティで
    /// 「レベル」「レベルからの高さ (オフセット)」「幅」「高さ/奥行」を変えられる。
    ///
    /// ファミリ名・パラメータ名は再実行時に既存要素を探すキーになるため多言語化しない
    /// (CLAUDE.md の文字列分類 C)。
    ///
    /// 手順は 2 段階 (FamilyBuilder と同じ理由で、保存はトランザクションの外で行う):
    ///   PrepareFiles  : トランザクションの外で .rfa を作って保存
    ///   LoadPrepared  : プロジェクトのトランザクション内で読み込む
    /// </summary>
    internal static class FormworkPanelFamily
    {
        public const string VerticalFamilyName = "28T_型枠パネル_鉛直";
        public const string HorizontalFamilyName = "28T_型枠パネル_水平";

        public const string ParamWidth = "28T_型枠_幅";
        public const string ParamHeight = "28T_型枠_高さ";   // 鉛直パネル
        public const string ParamDepth = "28T_型枠_奥行";    // 水平パネル

        /// <summary>パネルの厚さ (約 15mm。DirectShape の薄板と同じ)。</summary>
        public const double Thickness = 0.05;

        private const double InitialSize = 3.2808399; // 1m

        /// <summary>
        /// 直近のファミリ作成で失敗した理由 (成功・作成不要なら空)。完了メッセージに出す。
        /// </summary>
        internal static string LastFailure { get; private set; } = string.Empty;

        /// <summary>失敗の理由を記録し、ログにも出す。戻り値は常に false (return Fail(...) で使う)。</summary>
        private static bool Fail(string reason)
        {
            if (string.IsNullOrEmpty(LastFailure)) LastFailure = reason;
            FormworkDebugLog.Log($"  [PanelFamily] FAIL: {reason}");
            return false;
        }

        /// <summary>
        /// 未読込のパネルファミリの .rfa を作って保存する。トランザクションの外で呼ぶこと。
        /// 戻り値: 読み込みが必要な .rfa のパス (既に読み込み済みなら空)。
        /// </summary>
        internal static List<string> PrepareFiles(
            Document doc, Autodesk.Revit.ApplicationServices.Application app)
        {
            var paths = new List<string>();
            LastFailure = string.Empty;
            if (doc == null || doc.IsFamilyDocument) return paths;

            string template = null;
            foreach (bool vertical in new[] { true, false })
            {
                string name = vertical ? VerticalFamilyName : HorizontalFamilyName;
                if (FindFamily(doc, name) != null) continue;

                if (template == null)
                {
                    template = FamilyBuilder.FindGenericModelTemplate(app);
                    if (template == null)
                    {
                        Fail("family template (Generic Model .rft) not found");
                        return paths;
                    }
                }

                string path = BuildFamilyFile(app, template, name, vertical);
                if (path != null) paths.Add(path);
            }
            return paths;
        }

        /// <summary>PrepareFiles で作った .rfa を読み込む。トランザクション内で呼ぶこと。</summary>
        internal static void LoadPrepared(Document doc, IEnumerable<string> paths)
        {
            foreach (var path in paths)
            {
                try
                {
                    Family fam;
                    bool ok = doc.LoadFamily(path, new OverwriteLoadOptions(), out fam);
                    FormworkDebugLog.Log($"  [PanelFamily] load '{Path.GetFileName(path)}' ok={ok}");
                    if (!ok && FindFamily(doc, Path.GetFileNameWithoutExtension(path)) == null)
                        Fail($"could not load '{Path.GetFileName(path)}'");
                }
                catch (Exception ex)
                {
                    Fail($"load '{Path.GetFileName(path)}': {ex.Message}");
                }
            }
        }

        internal static Family FindFamily(Document doc, string name)
        {
            return new FilteredElementCollector(doc)
                .OfClass(typeof(Family))
                .Cast<Family>()
                .FirstOrDefault(f => f.Name == name);
        }

        /// <summary>読み込み済みのパネルファミリのタイプ (無ければ null)。</summary>
        internal static FamilySymbol FindSymbol(Document doc, bool vertical)
        {
            var fam = FindFamily(doc, vertical ? VerticalFamilyName : HorizontalFamilyName);
            if (fam == null) return null;
            var id = fam.GetFamilySymbolIds().FirstOrDefault();
            return id == null ? null : doc.GetElement(id) as FamilySymbol;
        }

        /// <summary>要素が型枠パネルファミリのインスタンスか。</summary>
        internal static bool IsPanel(Element e, out bool vertical)
        {
            vertical = false;
            var fi = e as FamilyInstance;
            string fam = fi?.Symbol?.FamilyName;
            if (fam == VerticalFamilyName) { vertical = true; return true; }
            return fam == HorizontalFamilyName;
        }

        // ─────────────────────────────────────────────────────────────
        // ファミリ文書の作成
        // ─────────────────────────────────────────────────────────────

        private static string BuildFamilyFile(
            Autodesk.Revit.ApplicationServices.Application app,
            string templatePath, string familyName, bool vertical)
        {
            Document fam = null;
            try
            {
                fam = app.NewFamilyDocument(templatePath);
                if (fam == null) { Fail("NewFamilyDocument returned null"); return null; }

                var failures = new FamilyFailurePreprocessor();
                using (var t = new Transaction(fam, "Tools28 FormworkPanel"))
                {
                    t.Start();
                    var fho = t.GetFailureHandlingOptions();
                    fho.SetFailuresPreprocessor(failures);
                    fho.SetClearAfterRollback(true);
                    t.SetFailureHandlingOptions(fho);

                    if (!BuildGeometry(fam, vertical))
                    {
                        t.RollBack();
                        return null;
                    }
                    if (t.Commit() != TransactionStatus.Committed)
                    {
                        Fail($"{familyName}: rolled back ({failures.JoinErrors()})");
                        return null;
                    }
                }

                string dir = Path.Combine(Path.GetTempPath(), "Tools28", "Formwork");
                Directory.CreateDirectory(dir);
                string path = Path.Combine(dir, familyName + ".rfa");
                fam.SaveAs(path, new SaveAsOptions { OverwriteExistingFile = true });
                FormworkDebugLog.Log($"  [PanelFamily] saved '{path}'");
                return path;
            }
            catch (Exception ex)
            {
                Fail($"{familyName}: {ex.Message}");
                return null;
            }
            finally
            {
                if (fam != null) { try { fam.Close(false); } catch { } }
            }
        }

        /// <summary>
        /// 押し出し 1 つでパネルを作り、寸法をファミリパラメータに連動させる。
        ///   ローカル X (幅)      : x=0 の基準面に左端、x=幅 の参照面に右端を拘束し、寸法にラベル
        ///   鉛直の高さ (Z)       : 押し出しの終端をパラメータに連動
        ///   水平の奥行 (ローカル Y): y=0 の基準面に手前、y=奥行 の参照面に奥を拘束し、寸法にラベル
        /// 最後に寸法を変えて形が追従するかを確かめ、追従しなければ失敗とする
        /// (失敗したら呼び出し側は従来の DirectShape で型枠を作る)。
        /// </summary>
        private static bool BuildGeometry(Document fam, bool vertical)
        {
            // カテゴリは型枠 DirectShape と同じにする (フィルタ・集計表・パラメータを共通化)
            try
            {
                var cat = Category.GetCategory(fam, FormworkParameterManager.FormworkCategory);
                if (cat != null) fam.OwnerFamily.FamilyCategory = cat;
            }
            catch (Exception ex)
            {
                FormworkDebugLog.Log($"  [PanelFamily] set category EX: {ex.Message}");
            }

            ViewPlan plan = new FilteredElementCollector(fam)
                .OfClass(typeof(ViewPlan)).Cast<ViewPlan>()
                .FirstOrDefault(v => !v.IsTemplate);
            if (plan == null) return Fail("plan view not found in family template");

            FamilyManager fm = fam.FamilyManager;
            if (fm.CurrentType == null) fm.NewType("標準");

            FamilyParameter pWidth = AddLengthParam(fm, ParamWidth);
            FamilyParameter pSecond = AddLengthParam(fm, vertical ? ParamHeight : ParamDepth);
            if (pWidth == null || pSecond == null) return Fail("could not add family parameters");
            fm.Set(pWidth, InitialSize);
            fm.Set(pSecond, InitialSize);

            double w = InitialSize;
            double d = vertical ? Thickness : InitialSize;
            double h = vertical ? InitialSize : Thickness;

            var profile = new CurveArrArray();
            var loop = new CurveArray();
            XYZ p0 = new XYZ(0, 0, 0), p1 = new XYZ(w, 0, 0), p2 = new XYZ(w, d, 0), p3 = new XYZ(0, d, 0);
            loop.Append(Line.CreateBound(p0, p1));
            loop.Append(Line.CreateBound(p1, p2));
            loop.Append(Line.CreateBound(p2, p3));
            loop.Append(Line.CreateBound(p3, p0));
            profile.Append(loop);

            SketchPlane sp = SketchPlane.Create(fam, Plane.CreateByNormalAndOrigin(XYZ.BasisZ, XYZ.Zero));
            Extrusion ext = fam.FamilyCreate.NewExtrusion(true, profile, sp, h);
            if (ext == null) return Fail("could not create extrusion");
            fam.Regenerate();

            if (vertical)
            {
                var endParam = ext.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM);
                if (endParam == null) return Fail("extrusion end parameter not found");
                fm.AssociateElementParameterToFamilyParameter(endParam, pSecond);
            }

            // 幅 (X)
            if (!ConstrainAxis(fam, plan, ext, XYZ.BasisX, w, pWidth)) return false;
            // 奥行 (Y) は水平パネルのみ
            if (!vertical && !ConstrainAxis(fam, plan, ext, XYZ.BasisY, d, pSecond)) return false;

            fam.Regenerate();

            // 動作確認: 寸法を 2 倍にして形が追従するか
            if (!Flexes(fam, ext, fm, pWidth, XYZ.BasisX, w)) return false;
            if (!Flexes(fam, ext, fm, pSecond, vertical ? XYZ.BasisZ : XYZ.BasisY, InitialSize)) return false;
            return true;
        }

        /// <summary>
        /// axis 方向の 2 つの面を基準面 (原点) と新しい参照面 (原点から size) に拘束し、
        /// 2 つの参照面の間の寸法に param のラベルを付ける。
        /// </summary>
        private static bool ConstrainAxis(
            Document fam, ViewPlan plan, Extrusion ext, XYZ axis, double size, FamilyParameter param)
        {
            try
            {
                XYZ side = axis.IsAlmostEqualTo(XYZ.BasisX) ? XYZ.BasisY : XYZ.BasisX;

                ReferencePlane origin = FindOriginPlane(fam, axis);
                if (origin == null)
                {
                    origin = fam.FamilyCreate.NewReferencePlane(
                        side.Multiply(-2), side.Multiply(2), XYZ.BasisZ, plan);
                    try { origin.Pinned = true; } catch { }
                }

                XYZ at = axis.Multiply(size);
                ReferencePlane end = fam.FamilyCreate.NewReferencePlane(
                    at - side.Multiply(2), at + side.Multiply(2), XYZ.BasisZ, plan);
                fam.Regenerate();

                Reference farFace = FindFaceReference(ext, axis);
                Reference nearFace = FindFaceReference(ext, axis.Negate());
                if (farFace == null || nearFace == null)
                    return Fail($"face reference not found (axis={axis})");

                fam.FamilyCreate.NewAlignment(plan, end.GetReference(), farFace);
                try { fam.FamilyCreate.NewAlignment(plan, origin.GetReference(), nearFace); }
                catch (Exception ex) { FormworkDebugLog.Log($"  [PanelFamily] near align EX: {ex.Message}"); }

                var refs = new ReferenceArray();
                refs.Append(origin.GetReference());
                refs.Append(end.GetReference());
                XYZ offset = side.Multiply(-1.5);
                Line dimLine = Line.CreateBound(offset, at + offset);
                Dimension dim = fam.FamilyCreate.NewLinearDimension(plan, dimLine, refs);
                if (dim == null) return Fail("could not create dimension");
                dim.FamilyLabel = param;
                return true;
            }
            catch (Exception ex)
            {
                return Fail($"constraint (axis={axis}): {ex.Message}");
            }
        }

        /// <summary>テンプレートにある「中心 (左/右)」「中心 (前/後)」の参照面 (原点を通る面)。</summary>
        private static ReferencePlane FindOriginPlane(Document fam, XYZ axis)
        {
            foreach (ReferencePlane rp in new FilteredElementCollector(fam)
                .OfClass(typeof(ReferencePlane)).Cast<ReferencePlane>())
            {
                try
                {
                    XYZ n = rp.Normal;
                    if (Math.Abs(Math.Abs(n.DotProduct(axis)) - 1) > 1e-6) continue;
                    if (Math.Abs(rp.BubbleEnd.DotProduct(axis)) > 1e-6) continue;
                    return rp;
                }
                catch { }
            }
            return null;
        }

        private static Reference FindFaceReference(Extrusion ext, XYZ normal)
        {
            var opt = new Options { ComputeReferences = true, IncludeNonVisibleObjects = true };
            var geom = ext.get_Geometry(opt);
            if (geom == null) return null;
            foreach (GeometryObject go in geom)
            {
                if (!(go is Solid s)) continue;
                foreach (Face f in s.Faces)
                {
                    if (f is PlanarFace pf && pf.FaceNormal.IsAlmostEqualTo(normal) && pf.Reference != null)
                        return pf.Reference;
                }
            }
            return null;
        }

        private static bool Flexes(
            Document fam, Extrusion ext, FamilyManager fm, FamilyParameter p, XYZ axis, double baseSize)
        {
            try
            {
                fm.Set(p, baseSize * 2);
                fam.Regenerate();
                double size = Extent(ext, axis);
                fm.Set(p, baseSize);
                fam.Regenerate();
                bool ok = Math.Abs(size - baseSize * 2) < 1e-4;
                if (!ok)
                    return Fail($"shape does not follow '{p.Definition.Name}' " +
                        $"(expected={baseSize * 2:F3} actual={size:F3})");
                return true;
            }
            catch (Exception ex)
            {
                return Fail($"flex test: {ex.Message}");
            }
        }

        private static double Extent(Extrusion ext, XYZ axis)
        {
            double min = double.MaxValue, max = double.MinValue;
            var geom = ext.get_Geometry(new Options());
            foreach (GeometryObject go in geom)
            {
                if (!(go is Solid s)) continue;
                foreach (Edge e in s.Edges)
                {
                    foreach (XYZ p in e.Tessellate())
                    {
                        double v = p.DotProduct(axis);
                        if (v < min) min = v;
                        if (v > max) max = v;
                    }
                }
            }
            return max > min ? max - min : 0;
        }

        private static FamilyParameter AddLengthParam(FamilyManager fm, string name)
        {
            try
            {
                var existing = fm.get_Parameter(name);
                if (existing != null) return existing;
#if REVIT2021
                return fm.AddParameter(name, BuiltInParameterGroup.PG_GEOMETRY, ParameterType.Length, true);
#else
                return fm.AddParameter(name, GroupTypeId.Geometry, SpecTypeId.Length, true);
#endif
            }
            catch (Exception ex)
            {
                Fail($"AddParameter '{name}': {ex.Message}");
                return null;
            }
        }

        private class OverwriteLoadOptions : IFamilyLoadOptions
        {
            public bool OnFamilyFound(bool familyInUse, out bool overwriteParameterValues)
            {
                overwriteParameterValues = false;
                return true;
            }

            public bool OnSharedFamilyFound(Family sharedFamily, bool familyInUse,
                out FamilySource source, out bool overwriteParameterValues)
            {
                source = FamilySource.Family;
                overwriteParameterValues = false;
                return true;
            }
        }
    }
}
