using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using Tools28.Commands.FormworkCalculator.Engine;
using Tools28.Commands.FormworkCalculator.Models;
using Tools28.Commands.FormworkCalculator.Output;
using Tools28.Commands.FormworkCalculator.Views;
using Tools28.Localization;
using SaveFileDialog = System.Windows.Forms.SaveFileDialog;
using WinFormsDialogResult = System.Windows.Forms.DialogResult;
using TaskDialog = Autodesk.Revit.UI.TaskDialog;

namespace Tools28.Commands.FormworkCalculator
{
    [Transaction(TransactionMode.Manual)]
    [Regeneration(RegenerationOption.Manual)]
    public class FormworkCalculatorCommand : IExternalCommand
    {
        public Result Execute(
            ExternalCommandData commandData,
            ref string message,
            ElementSet elements)
        {
            UIApplication uiapp = commandData.Application;
            UIDocument uidoc = uiapp.ActiveUIDocument;
            Document doc = uidoc.Document;
            View activeView = doc.ActiveView;

            try
            {
                // ダイアログ表示前にプロジェクトブラウザの 3D ビュー選択を検出。
                // 検出した場合、ダイアログの「選択のビュー」を有効化・初期選択にする。
                var selectedView3Ds = CollectSelectedView3Ds(uidoc) ?? new List<View3D>();

                var dialog = new FormworkDialog(doc, defaults: null,
                    selectedViewsCount: selectedView3Ds.Count);
                dialog.SetRevitOwner(commandData);
                if (dialog.ShowDialog() != true)
                    return Result.Cancelled;

                var settings = dialog.Settings;

                // 計算範囲モードに従って対象ソースビュー群を確定する:
                //   - SelectedViews: プロジェクトブラウザ選択の 3D ビュー群
                //   - CurrentView / EntireProject: アクティブビュー (3D の場合のみ)
                List<View3D> sourceViews;
                if (settings.Scope == CalculationScope.SelectedViews)
                {
                    sourceViews = selectedView3Ds;
                }
                else
                {
                    sourceViews = new List<View3D>();
                    if (activeView is View3D v3dActive)
                        sourceViews.Add(v3dActive);
                }

                // [2] 分析ビューが選択/アクティブな場合、元のソースビューを解決する
                sourceViews = ResolveAnalysisViews(doc, sourceViews);

                if (sourceViews.Count == 0)
                {
                    TaskDialog.Show(Loc.S("Common.Warning"),
                        Loc.S("Formwork.Need3DView"));
                    return Result.Cancelled;
                }

                // [2] 更新モード判定: 対象ソースビューに対応する既存の分析3Dビューまたは
                // ビュー別集計表が見つかった場合、ユーザーに「更新 / 再作成 / キャンセル」を確認する。
                // 更新モード時: 既存の分析ビュー・集計表を再利用し、シートと合計集計表は手を付けない。
                // 再作成モード時: 従来通り全て削除・再作成する。
                bool hasExistingOutputs = false;
                foreach (var sv in sourceViews)
                {
                    if (FormworkOutputFinder.FindAnalysisView(doc, sv.Name) != null
                        || FormworkOutputFinder.FindMainSchedule(doc, sv.Name) != null)
                    {
                        hasExistingOutputs = true;
                        break;
                    }
                }

                bool updateMode = false;
                if (hasExistingOutputs)
                {
                    var td = new TaskDialog(Loc.S("Formwork.UpdateConfirm.Title"))
                    {
                        MainInstruction = Loc.S("Formwork.UpdateConfirm.MainInstruction"),
                        MainContent = Loc.S("Formwork.UpdateConfirm.Content"),
                        CommonButtons = TaskDialogCommonButtons.Cancel,
                    };
                    td.AddCommandLink(TaskDialogCommandLinkId.CommandLink1,
                        Loc.S("Formwork.UpdateConfirm.UpdateLabel"),
                        Loc.S("Formwork.UpdateConfirm.UpdateDesc"));
                    td.AddCommandLink(TaskDialogCommandLinkId.CommandLink2,
                        Loc.S("Formwork.UpdateConfirm.RecreateLabel"),
                        Loc.S("Formwork.UpdateConfirm.RecreateDesc"));
                    var tdResult = td.Show();
                    if (tdResult == TaskDialogResult.CommandLink1) updateMode = true;
                    else if (tdResult == TaskDialogResult.CommandLink2) updateMode = false;
                    else return Result.Cancelled;
                }

                if (settings.ExportToExcel)
                {
                    using (var sfd = new SaveFileDialog
                    {
                        Title = Loc.S("Formwork.SaveExcelTitle"),
                        Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                        FileName = "型枠数量集計.xlsx",
                    })
                    {
                        if (sfd.ShowDialog() != WinFormsDialogResult.OK)
                            return Result.Cancelled;
                        settings.ExcelOutputPath = sfd.FileName;
                    }
                }

                // 各ソースビューの計算結果と出力IDを保持
                // perViewResults / perViewSourceNames / perViewSources は同じインデックスで対応する。
                // (r == null でスキップした場合に sourceViews との index が崩れるバグを防ぐ)
                var perViewResults = new List<FormworkResult>();
                var perViewSourceNames = new List<string>();
                var perViewSources = new List<View3D>();
                var perViewAnalysisViewIds = new List<ElementId>();
                var perViewScheduleIds = new List<ElementId>();
                // 分析ビュー Id → そのビューで作成された DirectShape Id 群
                var perAnalysisViewShapeIds = new Dictionary<ElementId, List<ElementId>>();

                // エンジン用に正規化したスコープを使う:
                // SelectedViews モードは、ループ内で各ビューを CurrentView として処理する。
                bool isMultiViewMode = settings.Scope == CalculationScope.SelectedViews;
                FormworkResult firstResult = null;
                foreach (var sv in sourceViews)
                {
                    var engineSettings = settings;
                    if (isMultiViewMode)
                    {
                        // SelectedViews は CurrentView と同じ視点フィルタリングを使う
                        engineSettings = CloneWithScope(settings, CalculationScope.CurrentView);
                    }

                    FormworkResult r;
                    try
                    {
                        var calc = new FormworkCalcEngine(doc, engineSettings, sv);
                        r = calc.Run();
                    }
                    catch (Exception ex)
                    {
                        TaskDialog.Show(Loc.S("Common.Error"),
                            string.Format(Loc.S("Formwork.CalcFailed"), $"[{sv.Name}] {ex.Message}"));
                        return Result.Failed;
                    }
                    if (r == null) continue;
                    perViewResults.Add(r);
                    perViewSourceNames.Add(sv.Name);
                    perViewSources.Add(sv);
                    if (firstResult == null) firstResult = r;
                }

                if (firstResult == null ||
                    perViewResults.All(r => r.ProcessedElementCount == 0 && r.ExcludedResults.Count == 0))
                {
                    TaskDialog.Show(Loc.S("Common.Warning"), Loc.S("Formwork.NoElements"));
                    return Result.Cancelled;
                }

                if (settings.ExportToExcel && !string.IsNullOrEmpty(settings.ExcelOutputPath))
                {
                    try
                    {
                        // 全ソースビューの結果を集約して出力。集計表（合計）と一致する
                        // 「全ビュー作成済み型枠 DirectShape の合算」を総括表に表示する。
                        ExcelExporter.ExportMulti(settings.ExcelOutputPath, settings,
                            perViewResults, perViewSourceNames);
                    }
                    catch (Exception ex)
                    {
                        TaskDialog.Show(Loc.S("Common.Error"),
                            string.Format(Loc.S("Formwork.ExcelFailed"), ex.Message));
                    }
                }

                ElementId summaryScheduleId = null;
                ElementId sheetId = null;
                int totalShapesCreated = 0;
                int totalPanelsCreated = 0;
                bool panelFamilyReady = false;
                int notPanelInclined = 0, notPanelNotRect = 0, notPanelRotated = 0,
                    notPanelCurved = 0, notPanelOther = 0;
                // 集計表IDをシート配置用に保持
                var allMainScheduleIds = new List<ElementId>();

                if (settings.CreateSchedule || settings.Create3DView)
                {
                    using (var tParams = new Transaction(doc, Loc.S("Formwork.Txn.Params")))
                    {
                        tParams.Start();
                        try
                        {
                            FormworkParameterManager.EnsureParameters(doc, uiapp.Application);
                            tParams.Commit();
                        }
                        catch
                        {
                            tParams.RollBack();
                        }
                    }

                    // DirectShape を専用ワークセット「28Tools_型枠」に割り当てるための事前設定。
                    // 手順：① 別トランザクションでワークセットを作成してコミット（確定）
                    //       ② トランザクション外で SetActiveWorksetId を呼び出す
                    //       ③ その後のトランザクション内で DirectShape を作成 → 確定済みWSに割当
                    // SetActiveWorksetId をトランザクション内で呼ぶと、同 TX 内で作成した
                    // 「未確定」ワークセットは DirectShape の割当に反映されないことがある。
                    WorksetId savedActiveWsId = null;
                    if (doc.IsWorkshared && settings.Create3DView)
                    {
                        WorksetId formworkWsId = null;
                        using (var tWs = new Transaction(doc, Loc.S("Formwork.Txn.Workset")))
                        {
                            tWs.Start();
                            try
                            {
                                formworkWsId = FormworkVisualizer.GetOrCreateFormworkWorkset(doc);
                                tWs.Commit();
                                FormworkDebugLog.Log(
                                    $"  [CMD] 専用ワークセット確定: id={formworkWsId?.IntegerValue}");
                            }
                            catch (Exception ex)
                            {
                                tWs.RollBack();
                                FormworkDebugLog.Log($"  [CMD] ワークセット作成TX EX: {ex.Message}");
                            }
                        }

                        if (formworkWsId != null)
                        {
                            try
                            {
                                savedActiveWsId = doc.GetWorksetTable().GetActiveWorksetId();
                                doc.GetWorksetTable().SetActiveWorksetId(formworkWsId);
                                var actual = doc.GetWorksetTable().GetActiveWorksetId();
                                FormworkDebugLog.Log(
                                    $"  [CMD] アクティブWS切替(TX外): saved={savedActiveWsId.IntegerValue}" +
                                    $" → formwork={formworkWsId.IntegerValue} actual={actual.IntegerValue}");
                            }
                            catch (Exception ex)
                            {
                                FormworkDebugLog.Log($"  [CMD] アクティブWS切替 EX: {ex.Message}");
                                savedActiveWsId = null;
                            }
                        }
                    }

                    // 長方形の型枠を作る「型枠パネル」ファミリを用意する。
                    // .rfa の作成・保存はトランザクションの外でしかできないため、ここで行う。
                    // 作れなかった場合は従来どおり DirectShape だけで型枠を作る。
                    if (settings.Create3DView)
                    {
                        try
                        {
                            var panelFiles = FormworkPanelFamily.PrepareFiles(doc, uiapp.Application);
                            if (panelFiles.Count > 0)
                            {
                                using (var tFam = new Transaction(doc, Loc.S("Formwork.Txn.PanelFamily")))
                                {
                                    tFam.Start();
                                    FormworkPanelFamily.LoadPrepared(doc, panelFiles);
                                    tFam.Commit();
                                }
                            }
                        }
                        catch (Exception exFam)
                        {
                            FormworkDebugLog.Log($"  [CMD] PanelFamily EX: {exFam.Message}");
                        }
                    }

                    bool viewTxCommitted = false;
                    // 型枠の作り直しの間は「手で変えた」扱いにしない (面積の自動更新を止める)
                    FormworkPanelUpdater.Suspended = true;
                    try
                    {
                    using (var t = new Transaction(doc, Loc.S("Formwork.Txn.View")))
                    {
                        t.Start();
                        try
                        {
                            // 旧実装の一時分割フィルタ ("28T_FW_*_GM" / "28T_FW_*_Other") を削除
                            FormworkVisualizer.CleanupLegacySplitFilters(doc);

                            // 選択された各 3D ビューについて個別に処理する。
                            // ParamSourceView でタグ付けされるため、各ビューの DirectShape は分離管理可能。
                            for (int i = 0; i < perViewResults.Count; i++)
                            {
                                var r = perViewResults[i];
                                // perViewSources を使うことで sourceViews との index ずれを防ぐ
                                // (foreach 内で r==null によりスキップされた場合の不整合対策)
                                var sv = perViewSources[i];
                                var svName = perViewSourceNames[i];

                                if (settings.Create3DView)
                                {
                                    var v3d = FormworkVisualizer.CreateVisualization(doc, r, settings, sv, updateMode);
                                    if (v3d != null)
                                    {
                                        totalPanelsCreated += v3d.PanelCount;
                                        panelFamilyReady |= v3d.PanelFamilyReady;
                                        notPanelInclined += v3d.NotPanelInclined;
                                        notPanelNotRect += v3d.NotPanelNotRect;
                                        notPanelRotated += v3d.NotPanelRotated;
                                        notPanelCurved += v3d.NotPanelCurved;
                                        notPanelOther += v3d.NotPanelOther;
                                    }
                                    if (v3d?.AnalysisView != null)
                                    {
                                        perViewAnalysisViewIds.Add(v3d.AnalysisView.Id);
                                        if (v3d.CreatedShapeIds != null)
                                        {
                                            totalShapesCreated += v3d.CreatedShapeIds.Count;
                                            perAnalysisViewShapeIds[v3d.AnalysisView.Id] =
                                                new List<ElementId>(v3d.CreatedShapeIds);
                                        }
                                    }
                                }

                                if (settings.CreateSchedule)
                                {
                                    // 1ビュー1集計表: ParamSourceView でフィルタ
                                    // 名前: 「型枠数量集計 - {ビュー名}」
                                    ElementId sid = null;
                                    try
                                    {
                                        sid = ScheduleCreator.CreateSchedule(doc, r,
                                            sourceFilter: null, sourceViewFilter: svName,
                                            updateMode: updateMode);
                                    }
                                    catch (Exception schEx)
                                    {
                                        FormworkDebugLog.Log(
                                            $"  [Sched] FAILED schedule for view '{svName}': {schEx.Message}");
                                    }
                                    if (sid != null && sid != ElementId.InvalidElementId)
                                    {
                                        perViewScheduleIds.Add(sid);
                                        allMainScheduleIds.Add(sid);
                                    }
                                }
                            }

                            if (settings.CreateSchedule && !updateMode)
                            {
                                // 動的合計サマリ集計表 (全ビュー横断の合計)
                                // 更新モードでは既存の合計表をそのまま使う ([2])
                                summaryScheduleId = ScheduleCreator.CreateSummarySchedule(doc);
                            }

                            // ワークシェアで他ユーザーが借用中の要素がある等で Revit が
                            // 取り消した場合も失敗として扱う
                            var status = t.Commit();
                            viewTxCommitted = status == TransactionStatus.Committed;
                            if (!viewTxCommitted)
                            {
                                TaskDialog.Show(Loc.S("Common.Error"),
                                    string.Format(Loc.S("Formwork.ViewFailed"), status));
                            }
                        }
                        catch (Exception ex)
                        {
                            if (t.GetStatus() == TransactionStatus.Started)
                                t.RollBack();
                            TaskDialog.Show(Loc.S("Common.Error"),
                                string.Format(Loc.S("Formwork.ViewFailed"), ex.Message));
                        }
                    }
                    }
                    finally
                    {
                        FormworkPanelUpdater.Suspended = false;
                    }

                    // 取り消された場合、上で集めた ID はモデルに存在しない。
                    // 残したままだと後段で「出力あり」と判定され、既存シートを削除して
                    // 中身のないシートを作ってしまうため、すべて破棄する
                    if (!viewTxCommitted)
                    {
                        perViewAnalysisViewIds.Clear();
                        perViewScheduleIds.Clear();
                        allMainScheduleIds.Clear();
                        perAnalysisViewShapeIds.Clear();
                        summaryScheduleId = null;
                        totalShapesCreated = 0;
                        FormworkDebugLog.Log("  [CMD] ビュー作成TXが確定しなかったため出力IDを破棄（シート処理はスキップ）");
                    }

                    // DirectShape 作成後にアクティブワークセットを復元する
                    if (savedActiveWsId != null)
                    {
                        try
                        {
                            doc.GetWorksetTable().SetActiveWorksetId(savedActiveWsId);
                            FormworkDebugLog.Log(
                                $"  [CMD] アクティブWS復元: {savedActiveWsId.IntegerValue}");
                        }
                        catch (Exception ex)
                        {
                            FormworkDebugLog.Log($"  [CMD] アクティブWS復元 EX: {ex.Message}");
                        }
                    }

                    // 全ソースビューの DirectShape を、それぞれの分析ビュー以外で非表示にする。
                    // 過去実行で作成された他ビューの DirectShape (ParamSourceView でタグ済) も含めて
                    // 再ラベリングする。これにより、本実行で新規作成された分析ビューに
                    // 過去の他ビュー DirectShape が紛れ込む問題を防ぐ。
                    using (var tHide = new Transaction(doc, Loc.S("Formwork.Txn.HideOtherViews")))
                    {
                        tHide.Start();
                        try
                        {
                            FormworkVisualizer.HideAllFormworkShapesInOtherViews(doc);
                            tHide.Commit();
                        }
                        catch (Exception ex)
                        {
                            tHide.RollBack();
                            FormworkDebugLog.Log($"  [Hide] HideAllFormworkShapesInOtherViews EX: {ex.Message}");
                        }
                    }

                    // シートにはプロジェクト内に存在する全型枠分析ビュー + 全型枠集計表を配置する。
                    // これにより [2] 「特定ビューのみ再実行」時も、過去に作成した他ビューの
                    // 解析ビュー・集計表をそのまま保持しつつシートも再構成できる。
                    bool haveAnyOutput =
                        perViewAnalysisViewIds.Count > 0 ||
                        allMainScheduleIds.Count > 0 ||
                        (summaryScheduleId != null && summaryScheduleId != ElementId.InvalidElementId);
                    // 更新モードでは既存シートをそのまま保持する ([2])
                    if (settings.CreateSheet && haveAnyOutput && !updateMode)
                    {
                        // タグが無く「名前一致」だけで既存シートが見つかった場合は、
                        // ユーザーが自分で作った同名シートを削除してしまう恐れがあるため、
                        // トランザクションを始める前に確認を取る。
                        bool skipSheet = false;
                        var foundSheet = FormworkOutputFinder.FindFormworkSheet(doc, out bool sheetByNameOnly);
                        if (foundSheet != null && sheetByNameOnly)
                        {
                            var confirmSheet = new TaskDialog(Loc.S("Formwork.Sheet.ConfirmDelete.Title"))
                            {
                                MainInstruction = string.Format(
                                    Loc.S("Formwork.Sheet.ConfirmDelete.Main"),
                                    foundSheet.SheetNumber, foundSheet.Name),
                                MainContent = Loc.S("Formwork.Sheet.ConfirmDelete.Content"),
                                CommonButtons = TaskDialogCommonButtons.Yes | TaskDialogCommonButtons.No,
                                DefaultButton = TaskDialogResult.No
                            };
                            if (confirmSheet.Show() != TaskDialogResult.Yes)
                            {
                                skipSheet = true;
                                FormworkDebugLog.Log("  [Sheet] 既存シート削除をユーザーが中止 → シート出力をスキップ");
                                TaskDialog.Show(Loc.S("Formwork.Title"), Loc.S("Formwork.Sheet.Skipped"));
                            }
                        }

                        // 既存シートの削除は別トランザクションで先に行う。
                        // 同一トランザクション内でシート削除→Viewport.Create をすると
                        // Viewport.Create が null を返す既知の Revit API 問題を回避するため。
                        // 削除と作成は TransactionGroup でまとめ、新しいシートを作れなかった場合は
                        // 既存シートの削除ごと元に戻す（シートが消えたままにならないように）。
                        string savedSheetName = null, savedSheetNumber = null;
                        if (!skipSheet)
                        {
                        using (var tgSheet = new TransactionGroup(doc, Loc.S("Formwork.Txn.Sheet")))
                        {
                        tgSheet.Start();
                        using (var tDeleteSheet = new Transaction(doc, Loc.S("Formwork.Txn.DeleteSheet")))
                        {
                            tDeleteSheet.Start();
                            try
                            {
                                FormworkSheetCreator.DeleteExistingFormworkSheet(
                                    doc, out savedSheetName, out savedSheetNumber);
                                tDeleteSheet.Commit();
                            }
                            catch (Exception ex)
                            {
                                tDeleteSheet.RollBack();
                                FormworkDebugLog.Log($"  [Sheet] PreDelete EX: {ex.Message}");
                            }
                        }

                        using (var tSheet = new Transaction(doc, Loc.S("Formwork.Txn.Sheet")))
                        {
                            tSheet.Start();
                            try
                            {
                                // シートには今回実行で作成 (もしくは更新) した分析ビュー・集計表のみを配置する。
                                // 過去の実行で作成した他ソースビュー由来のものはプロジェクト内に残るが、
                                // シートには載せない (ユーザーが「選択したビューだけシートに出したい」というケースに合致)。
                                sheetId = FormworkSheetCreator.CreateOrUpdateSheet(
                                    doc, perViewAnalysisViewIds, allMainScheduleIds, summaryScheduleId,
                                    preferredName: savedSheetName, preferredNumber: savedSheetNumber);
                                if (tSheet.Commit() != TransactionStatus.Committed)
                                    sheetId = null;
                            }
                            catch (Exception ex)
                            {
                                if (tSheet.GetStatus() == TransactionStatus.Started)
                                    tSheet.RollBack();
                                sheetId = null;
                                FormworkDebugLog.Log($"  [Sheet] CreateSheet EX: {ex.Message}");
                            }
                        }

                        if (sheetId != null && sheetId != ElementId.InvalidElementId)
                        {
                            tgSheet.Assimilate();
                        }
                        else
                        {
                            tgSheet.RollBack();
                            sheetId = null;
                            FormworkDebugLog.Log("  [Sheet] シート作成に失敗したため既存シートの削除も元に戻した");
                        }
                        }   // using tgSheet
                        }   // if (!skipSheet)
                    }
                }

                // 実行後にアクティブにするビュー:
                //   - シート作成あり: シートのみを開く
                //   - シート作成なし: 3Dビュー（複数の場合は全て）を開き、最初のビューを最終アクティブに
                if (sheetId != null && sheetId != ElementId.InvalidElementId)
                {
                    try
                    {
                        var v = doc.GetElement(sheetId) as View;
                        if (v != null) uidoc.ActiveView = v;
                    }
                    catch { }
                }
                else if (perViewAnalysisViewIds.Count > 0)
                {
                    // 後ろから順に開いて最終的に先頭ビューがアクティブになるようにする
                    for (int i = perViewAnalysisViewIds.Count - 1; i >= 0; i--)
                    {
                        try
                        {
                            var v = doc.GetElement(perViewAnalysisViewIds[i]) as View;
                            if (v != null) uidoc.ActiveView = v;
                        }
                        catch { }
                    }
                }

                // 全ビューの合算で集計を表示
                int totalProcessed = perViewResults.Sum(r => r.ProcessedElementCount);
                double totalFormworkArea = perViewResults.Sum(r => r.TotalFormworkArea);
                double totalDeductedArea = perViewResults.Sum(r => r.TotalDeductedArea);
                double totalInclinedArea = perViewResults.Sum(r => r.InclinedFaceArea);

                string summary =
                    string.Format(Loc.S("Formwork.DoneMsg"),
                        totalProcessed,
                        totalFormworkArea,
                        totalDeductedArea,
                        totalInclinedArea);

                if (sourceViews.Count > 1)
                    summary = string.Format(Loc.S("Formwork.TargetViews"), sourceViews.Count,
                        string.Join(", ", perViewSourceNames)) + "\n\n" + summary;

                if (settings.ExportToExcel && !string.IsNullOrEmpty(settings.ExcelOutputPath))
                    summary += "\n\n" + string.Format(Loc.S("Formwork.ExcelAt"), settings.ExcelOutputPath);

                if (totalShapesCreated > 0)
                    summary += "\n\n" + string.Format(Loc.S("Formwork.ShapesCreated"), totalShapesCreated);

                // 型枠パネル (寸法を変えられるファミリ) の作成状況。作れなかったときは理由を出す
                if (settings.Create3DView)
                {
                    if (totalPanelsCreated > 0)
                        summary += "\n" + string.Format(Loc.S("Formwork.PanelsCreated"), totalPanelsCreated);
                    int notPanel = notPanelInclined + notPanelNotRect + notPanelRotated + notPanelCurved + notPanelOther;
                    if (panelFamilyReady && notPanel > 0)
                        summary += "\n" + string.Format(Loc.S("Formwork.NotPanelBreakdown"),
                            notPanel, notPanelInclined, notPanelNotRect, notPanelRotated, notPanelCurved, notPanelOther);
                    else if (!panelFamilyReady)
                        summary += "\n" + string.Format(Loc.S("Formwork.PanelsFailed"),
                            string.IsNullOrEmpty(FormworkPanelFamily.LastFailure)
                                ? "-" : FormworkPanelFamily.LastFailure);
                    else
                        summary += "\n" + Loc.S("Formwork.PanelsNone");
                }

                if (perViewScheduleIds.Count > 0)
                    summary += "\n" + Loc.S("Formwork.ScheduleCreated");
                if (summaryScheduleId != null)
                    summary += "\n" + Loc.S("Formwork.SummaryScheduleCreated");
                if (sheetId != null && sheetId != ElementId.InvalidElementId)
                {
                    try
                    {
                        var sh = doc.GetElement(sheetId) as ViewSheet;
                        if (sh != null)
                            summary += "\n" + string.Format(
                                Loc.S("Formwork.SheetCreated"),
                                sh.SheetNumber, sh.Name);
                    }
                    catch { }
                }

                // リンクモデル取り込み件数を表示
                if (settings.IncludeLinkedModels)
                {
                    int linkedElemCount = perViewResults.Sum(r => r.ElementResults.Count(er =>
                        !string.IsNullOrEmpty(er.SourceName)
                        && er.SourceName != ElementSourceRegistry.HostSourceName));
                    int linkedInstanceCount = perViewResults.Sum(r => r.LinkedInstanceCount);
                    if (linkedElemCount > 0 || linkedInstanceCount > 0)
                    {
                        summary += "\n\n" + string.Format(
                            Loc.S("Formwork.LinkedIncluded"),
                            linkedElemCount, linkedInstanceCount);
                    }
                }

                var allExcluded = perViewResults
                    .Where(r => r.ExcludedResults != null)
                    .SelectMany(r => r.ExcludedResults)
                    .ToList();
                if (allExcluded.Count > 0)
                {
                    int steelN = 0, deckN = 0, sweepN = 0, steelStairN = 0, lgsN = 0;
                    foreach (var ex in allExcluded)
                    {
                        if (ex.Kind == ExclusionKind.Steel) steelN++;
                        else if (ex.Kind == ExclusionKind.DeckSlab) deckN++;
                        else if (ex.Kind == ExclusionKind.WallSweep) sweepN++;
                        else if (ex.Kind == ExclusionKind.SteelStair) steelStairN++;
                        else if (ex.Kind == ExclusionKind.LgsWall) lgsN++;
                    }
                    if (steelN > 0)
                        summary += "\n\n" + string.Format(Loc.S("Formwork.SteelExcluded"), steelN);
                    if (deckN > 0)
                        summary += "\n" + string.Format(Loc.S("Formwork.DeckSlabExcluded"), deckN);
                    if (sweepN > 0)
                        summary += "\n" + string.Format(Loc.S("Formwork.WallSweepExcluded"), sweepN);
                    if (steelStairN > 0)
                        summary += "\n" + string.Format(Loc.S("Formwork.SteelStairExcluded"), steelStairN);
                    if (lgsN > 0)
                        summary += "\n" + string.Format(Loc.S("Formwork.LgsExcluded"), lgsN);
                    summary += "\n" + Loc.S("Formwork.ExcludedFilterNote");
                }

                int totalErrors = perViewResults.Sum(r => r.Errors?.Count ?? 0);
                if (totalErrors > 0)
                    summary += "\n\n" + string.Format(Loc.S("Formwork.ErrorCount"), totalErrors);

                TaskDialog.Show(Loc.S("Formwork.DoneTitle"), summary);
                FormworkDebugLog.Close();
                return Result.Succeeded;
            }
            catch (Exception ex)
            {
                FormworkDebugLog.Close();
                message = string.Format(Loc.S("Formwork.Fatal"), ex.Message)
                    + "\n\n" + ex.StackTrace;
                return Result.Failed;
            }
        }

        /// <summary>
        /// 分析ビュー ("3D_型枠数量 - XXX" 等) が含まれている場合、
        /// タグから元のソースビュー名を取得して実際のソースビューに置き換える。
        /// これにより、分析ビューをアクティブにした状態でボタンを実行しても
        /// 更新モード検出が正常に機能する。
        /// </summary>
        private static List<View3D> ResolveAnalysisViews(Document doc, List<View3D> views)
        {
            if (views == null || views.Count == 0) return views ?? new List<View3D>();

            var allView3Ds = new FilteredElementCollector(doc)
                .OfClass(typeof(View3D))
                .Cast<View3D>()
                .Where(v => !v.IsTemplate)
                .ToDictionary(v => v.Name, v => v);

            var resolved = new List<View3D>();
            foreach (var v in views)
            {
                if (FormworkVisualizer.IsAnalysisViewName(v.Name))
                {
                    var sourceViewName = FormworkParameterManager.GetRelatedSourceView(v);
                    if (!string.IsNullOrEmpty(sourceViewName)
                        && allView3Ds.TryGetValue(sourceViewName, out var sourceView))
                    {
                        resolved.Add(sourceView);
                    }
                    else
                    {
                        // タグなし / ソースビュー不明の場合はそのまま追加
                        resolved.Add(v);
                    }
                }
                else
                {
                    resolved.Add(v);
                }
            }
            return resolved;
        }

        /// <summary>
        /// Scope のみ変更したコピーを返す。元の settings は変更しない。
        /// </summary>
        private static FormworkSettings CloneWithScope(FormworkSettings src, CalculationScope newScope)
        {
            return new FormworkSettings
            {
                Scope = newScope,
                GroupByCategory = src.GroupByCategory,
                GroupByZone = src.GroupByZone,
                ZoneParameterName = src.ZoneParameterName,
                GroupByFormworkType = src.GroupByFormworkType,
                FormworkTypeParameterName = src.FormworkTypeParameterName,
                ExportToExcel = src.ExportToExcel,
                CreateSchedule = src.CreateSchedule,
                Create3DView = src.Create3DView,
                CreateSheet = src.CreateSheet,
                ColorScheme = src.ColorScheme,
                ShowDeductedFaces = src.ShowDeductedFaces,
                IncludeLinkedModels = src.IncludeLinkedModels,
                EnableDebugLog = src.EnableDebugLog,
                ExcludeSteelMembers = src.ExcludeSteelMembers,
                ExcludeSteelStairs = src.ExcludeSteelStairs,
                ExcludeLgsWalls = src.ExcludeLgsWalls,
                SlopedWallTopWidthThresholdMm = src.SlopedWallTopWidthThresholdMm,
                IncludeCurvedFaces = src.IncludeCurvedFaces,
                KeepEditedPanels = src.KeepEditedPanels,
                IncludedCategories = src.IncludedCategories,
                ExcelOutputPath = src.ExcelOutputPath,
            };
        }

        /// <summary>
        /// プロジェクトブラウザで選択されている 3D ビューを収集する。
        /// 1 つも 3D ビューが選択されていない場合は null を返す。
        /// </summary>
        private static List<View3D> CollectSelectedView3Ds(UIDocument uidoc)
        {
            try
            {
                var sel = uidoc.Selection.GetElementIds();
                if (sel == null || sel.Count == 0) return null;

                var doc = uidoc.Document;
                var views = new List<View3D>();
                foreach (var id in sel)
                {
                    var v3d = doc.GetElement(id) as View3D;
                    if (v3d != null && !v3d.IsTemplate) views.Add(v3d);
                }
                return views.Count > 0 ? views : null;
            }
            catch
            {
                return null;
            }
        }
    }
}
