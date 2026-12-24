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

    /// <summary>床の境目消し: 平面ビューで隣り合う床の境目の線を、ラインワークの自動操作で非表示にする／元に戻す（試作）。</summary>
    [Transaction(TransactionMode.Manual)]
    public class FloorSeamHideCommand : IExternalCommand
    {
        /// <summary>試作版で一度にクリックするエッジの上限。</summary>
        private const int TrialLimit = 10;

        /// <summary>
        /// リボンの「線種」に出る名前（Revit 本体の言語のものを先頭にする）。
        /// 日本語版でも API の Category.Name は &lt;Invisible lines&gt; と英語で返り、画面の &lt;非表示&gt; と一致しないため、画面の表記を候補で持つ。
        /// </summary>
        private static IList<string> StyleNames(Document doc, bool byCategory)
        {
            var lang = doc.Application.Language;
            int own = lang == Autodesk.Revit.ApplicationServices.LanguageType.Japanese ? 0
                : lang == Autodesk.Revit.ApplicationServices.LanguageType.Chinese_Simplified ? 2 : 1;
            var names = byCategory
                ? new List<string> { "<カテゴリ別>", "<By Category>", "<按类别>" }
                : new List<string> { "<非表示>", "<Invisible lines>", "<不可见线>" };
            string first = names[own];
            names.RemoveAt(own);
            names.Insert(0, first);
            string api = byCategory ? null : Category.GetCategory(doc, BuiltInCategory.OST_InvisibleLines)?.Name;
            if (!string.IsNullOrEmpty(api)) names.Add(api);
            return names;
        }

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
                if (LineworkClicker.IsRunning) return Result.Cancelled;
                if (view.IsTemporaryHideIsolateActive())
                {
                    TaskDialog.Show(title, Loc.S("FloorSeam.NeedNoIsolate"));
                    return Result.Cancelled;
                }
                UIView uiView = LineworkClicker.FindUiView(uidoc, view);
                RevitCommandId linework = RevitCommandId.LookupPostableCommandId(PostableCommand.Linework);
                if (uiView == null || !commandData.Application.CanPostCommand(linework))
                {
                    TaskDialog.Show(title, Loc.S("FloorSeam.CannotStart"));
                    return Result.Cancelled;
                }
                List<Floor> selected = FloorScope.Selected(uidoc);

                var dialog = new FloorSeamDialog(FloorSeamMode.Hide, selected.Count);
                dialog.SetRevitOwnerCentered(commandData);
                if (dialog.ShowDialog() != true) return Result.Cancelled;

                List<Floor> floors = FloorScope.Resolve(uidoc, dialog.UseSelection, selected);
                if (floors == null) return Result.Cancelled;
                List<FloorShape> shapes = FloorSeamFinder.ReadShapes(floors);

                // 以前の方式で描いた白い線が残っていれば片付ける
                List<ElementId> old = FloorSeamLineService.FindLines(doc, view, dialog.UseSelection ? shapes : null);
                if (old.Count > 0)
                {
                    using (var t = new Transaction(doc, Loc.S("FloorSeam.TxnUndo")))
                    {
                        t.Start();
                        doc.Delete(old);
                        if (!FloorSeamFailures.Commit(t, title)) return Result.Failed;
                    }
                }
                string footer = old.Count > 0 ? "\n\n" + string.Format(Loc.S("FloorSeam.OldRemoved"), old.Count) : "";

                List<ClickTarget> targets = SeamClickPlanner.FindTargets(view, shapes, dialog.IncludeStep, dialog.AnyMaterial, out int partial);
                if (partial > 0) footer += "\n\n" + string.Format(Loc.S("FloorSeam.Partial"), partial);
                if (targets.Count == 0)
                {
                    TaskDialog.Show(title, Loc.S("FloorSeam.None") + footer);
                    return old.Count > 0 ? Result.Succeeded : Result.Cancelled;
                }
                if (targets.Count > TrialLimit)
                {
                    footer += "\n\n" + string.Format(Loc.S("FloorSeam.TrialLimit"), TrialLimit, targets.Count - TrialLimit);
                    targets = targets.Take(TrialLimit).ToList();
                }

                var ask = new TaskDialog(title)
                {
                    MainInstruction = string.Format(Loc.S("FloorSeam.StartMain"), targets.Count),
                    MainContent = Loc.S("FloorSeam.StartBody"),
                    CommonButtons = TaskDialogCommonButtons.Ok | TaskDialogCommonButtons.Cancel,
                };
                if (ask.Show() != TaskDialogResult.Ok) return old.Count > 0 ? Result.Succeeded : Result.Cancelled;

                Rectangle rect = uiView.GetWindowRectangle();
                List<ClickBatch> batches = SeamClickPlanner.MakeBatches(view, targets, shapes, rect.Right - rect.Left, rect.Bottom - rect.Top);
                LineworkClicker.Start(commandData.Application, view, batches, StyleNames(doc, dialog.IsUndo), title,
                    dialog.IsUndo ? "FloorSeam.UndoDone" : "FloorSeam.Done", footer);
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
