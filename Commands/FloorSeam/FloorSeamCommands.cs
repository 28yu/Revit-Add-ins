using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using Autodesk.Revit.UI.Selection;
using Tools28.Localization;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>床の一斉結合: 隣り合う床・重なっている床をまとめて結合する／解除する。</summary>
    [Transaction(TransactionMode.Manual)]
    public class FloorJoinCommand : IExternalCommand
    {
        public Result Execute(ExternalCommandData commandData, ref string message, ElementSet elements)
        {
            string title = Loc.S("FloorJoin.Title");
            try
            {
                UIDocument uidoc = commandData.Application.ActiveUIDocument;
                Document doc = uidoc.Document;
                List<Floor> selected = FloorScope.Selected(uidoc);

                var dialog = new FloorSeamDialog(FloorSeamMode.Join, selected.Count);
                dialog.SetRevitOwnerCentered(commandData);
                if (dialog.ShowDialog() != true) return Result.Cancelled;

                List<Floor> floors = FloorScope.Resolve(uidoc, dialog.UseSelection, selected);
                if (floors == null) return Result.Cancelled;
                if (floors.Count < 2)
                {
                    TaskDialog.Show(title, Loc.S("FloorJoin.NeedTwo"));
                    return Result.Cancelled;
                }

                int already = 0;
                List<(ElementId A, ElementId B)> pairs = null;
                if (!dialog.IsUndo)
                {
                    pairs = FloorJoinService.FindPairs(doc, FloorSeamFinder.ReadShapes(floors), dialog.AnyMaterial, out already);
                    if (pairs.Count == 0)
                    {
                        TaskDialog.Show(title, Loc.S("FloorJoin.None") + Already(already));
                        return Result.Cancelled;
                    }
                }

                FloorJoinService.Result r;
                using (var t = new Transaction(doc, Loc.S(dialog.IsUndo ? "FloorJoin.TxnUndo" : "FloorJoin.Txn")))
                {
                    t.Start();
                    FloorSeamFailures.Attach(t);
                    r = dialog.IsUndo ? FloorJoinService.Unjoin(doc, floors) : FloorJoinService.Join(doc, pairs);
                    if (r.Done == 0) t.RollBack();
                    else if (!FloorSeamFailures.Commit(t, title)) return Result.Failed;
                }

                string msg = r.Done == 0 && r.Failed == 0
                    ? Loc.S("FloorJoin.NoneJoined")
                    : string.Format(Loc.S(dialog.IsUndo ? "FloorJoin.UndoDone" : "FloorJoin.Done"), r.Done) + Already(already);
                if (r.Failed > 0) msg += "\n" + string.Format(Loc.S("FloorJoin.Failed"), r.Failed);
                TaskDialog.Show(title, msg);
                return Result.Succeeded;
            }
            catch (Exception ex)
            {
                message = string.Format(Loc.S("Common.ErrorWithManual"), ex.Message);
                return Result.Failed;
            }
        }

        private static string Already(int n) => n > 0 ? "\n" + string.Format(Loc.S("FloorJoin.Already"), n) : "";
    }

    /// <summary>床の境目消し: 平面ビューで隣り合う床の境目の線を見えなくする／元に戻す。</summary>
    [Transaction(TransactionMode.Manual)]
    public class FloorSeamHideCommand : IExternalCommand
    {
        public Result Execute(ExternalCommandData commandData, ref string message, ElementSet elements)
        {
            string title = Loc.S("FloorSeam.Title");
            try
            {
                UIDocument uidoc = commandData.Application.ActiveUIDocument;
                Document doc = uidoc.Document;
                if (!FloorSeamLineService.IsSupported(doc.ActiveView))
                {
                    TaskDialog.Show(title, Loc.S("FloorSeam.NeedPlan"));
                    return Result.Cancelled;
                }
                var view = (ViewPlan)doc.ActiveView;
                List<Floor> selected = FloorScope.Selected(uidoc);

                var dialog = new FloorSeamDialog(FloorSeamMode.Hide, selected.Count);
                dialog.SetRevitOwnerCentered(commandData);
                if (dialog.ShowDialog() != true) return Result.Cancelled;

                // ビュー全体を元に戻すときは、床が残っていなくても線を消せるようにする
                List<Floor> floors = FloorScope.Resolve(uidoc, dialog.UseSelection, selected);
                if (floors == null) return Result.Cancelled;
                List<FloorShape> shapes = dialog.IsUndo && !dialog.UseSelection
                    ? new List<FloorShape>() : FloorSeamFinder.ReadShapes(floors);

                List<ElementId> old = FloorSeamLineService.FindLines(doc, view, dialog.UseSelection ? shapes : null);
                List<Seam> seams = dialog.IsUndo
                    ? new List<Seam>()
                    : FloorSeamLineService.FindSeams(doc, view, shapes, dialog.IncludeStep, dialog.AnyMaterial);

                if (old.Count == 0 && seams.Count == 0)
                {
                    TaskDialog.Show(title, Loc.S(dialog.IsUndo ? "FloorSeam.NoLines" : "FloorSeam.None"));
                    return Result.Cancelled;
                }

                int drawn;
                using (var t = new Transaction(doc, Loc.S(dialog.IsUndo ? "FloorSeam.TxnUndo" : "FloorSeam.Txn")))
                {
                    t.Start();
                    FloorSeamFailures.Attach(t);
                    if (old.Count > 0) doc.Delete(old);   // 前回の線を消してから描き直す（重ねて増やさない）
                    drawn = FloorSeamLineService.Draw(doc, view, seams);
                    if (!FloorSeamFailures.Commit(t, title)) return Result.Failed;
                }

                string msg;
                if (dialog.IsUndo) msg = string.Format(Loc.S("FloorSeam.UndoDone"), old.Count);
                else if (seams.Count == 0) msg = Loc.S("FloorSeam.None") + "\n" + string.Format(Loc.S("FloorSeam.UndoDone"), old.Count);
                else
                {
                    msg = string.Format(Loc.S("FloorSeam.Done"), drawn);
                    if (drawn < seams.Count) msg += "\n" + string.Format(Loc.S("FloorSeam.Failed"), seams.Count - drawn);
                    if (view.GetCategoryHidden(new ElementId(BuiltInCategory.OST_Lines))) msg += "\n\n" + Loc.S("FloorSeam.LinesHidden");
                }
                TaskDialog.Show(title, msg);
                return Result.Succeeded;
            }
            catch (Exception ex)
            {
                message = string.Format(Loc.S("Common.ErrorWithManual"), ex.Message);
                return Result.Failed;
            }
        }
    }

    /// <summary>対象の床（ビュー全体／選択）を集める。</summary>
    internal static class FloorScope
    {
        /// <summary>カテゴリ「床」だけ（基礎スラブは同じ Floor クラスだがカテゴリが違うので対象外）。</summary>
        internal static bool IsTarget(Element e) =>
            e is Floor && e.Category != null && e.Category.Id.IntValue() == (int)BuiltInCategory.OST_Floors;

        internal static List<Floor> Selected(UIDocument uidoc) =>
            uidoc.Selection.GetElementIds().Select(id => uidoc.Document.GetElement(id)).Where(IsTarget).Cast<Floor>().ToList();

        /// <summary>null はキャンセル。</summary>
        internal static List<Floor> Resolve(UIDocument uidoc, bool useSelection, List<Floor> selected)
        {
            Document doc = uidoc.Document;
            if (!useSelection)
                return new FilteredElementCollector(doc, doc.ActiveView.Id).OfClass(typeof(Floor))
                    .Where(IsTarget).Cast<Floor>().ToList();
            if (selected.Count > 0) return selected;
            try
            {
                return uidoc.Selection.PickObjects(ObjectType.Element, new Filter(), Loc.S("FloorSeam.PickPrompt"))
                    .Select(r => (Floor)doc.GetElement(r.ElementId)).ToList();
            }
            catch (Autodesk.Revit.Exceptions.OperationCanceledException) { return null; }
        }

        private class Filter : ISelectionFilter
        {
            public bool AllowElement(Element elem) => IsTarget(elem);
            public bool AllowReference(Reference reference, XYZ position) => false;
        }
    }

    /// <summary>「結合されていますが交差していません」などの警告で止まらないよう、警告だけ消す。</summary>
    internal class FloorSeamFailures : IFailuresPreprocessor
    {
        public static void Attach(Transaction t)
        {
            FailureHandlingOptions opt = t.GetFailureHandlingOptions();
            opt.SetFailuresPreprocessor(new FloorSeamFailures());
            t.SetFailureHandlingOptions(opt);
        }

        /// <summary>確定できたら true。できなかったときは画面で知らせる。</summary>
        public static bool Commit(Transaction t, string title)
        {
            TransactionStatus s = t.Commit();
            if (s == TransactionStatus.Committed) return true;
            TaskDialog.Show(title, string.Format(Loc.S("Common.CommitFailed"), s));
            return false;
        }

        public FailureProcessingResult PreprocessFailures(FailuresAccessor a)
        {
            foreach (FailureMessageAccessor f in a.GetFailureMessages())
            {
                if (f.GetSeverity() != FailureSeverity.Warning) continue;
                DiagLog.Write("FloorSeam: 警告 " + f.GetDescriptionText());
                a.DeleteWarning(f);
            }
            return FailureProcessingResult.Continue;
        }
    }
}
