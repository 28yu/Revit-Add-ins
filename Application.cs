using System;
using System.Collections.Generic;
using Autodesk.Revit.UI;
using System.Reflection;
using System.Windows.Media.Imaging;
using System.IO;
using Tools28.Licensing;
using Tools28.Localization;

namespace Tools28
{
    public class Application : IExternalApplication
    {
        internal static PulldownButton LanguagePulldown { get; private set; }

        private static readonly List<RibbonPanel> _panels = new List<RibbonPanel>();
        private static readonly Dictionary<string, RibbonItem> _buttons = new Dictionary<string, RibbonItem>();

        private static readonly string[] _panelKeys = {
            "Ribbon.Panel.GridBubble", "Ribbon.Panel.SheetView", "Ribbon.Panel.3DView",
            "Ribbon.Panel.Annotation", "Ribbon.Panel.Structural", "Ribbon.Panel.Quantity",
            "Ribbon.Panel.Model", "Ribbon.Panel.Render", "Ribbon.Panel.Excel", "Ribbon.Panel.Parameter",
            "Ribbon.Panel.Settings"
        };

        private static readonly Dictionary<string, string> _buttonTextKeys = new Dictionary<string, string>
        {
            { "GridBubbleBoth", "Ribbon.GridBubble.Both" },
            { "GridBubbleLeft", "Ribbon.GridBubble.Left" },
            { "GridBubbleRight", "Ribbon.GridBubble.Right" },
            { "SheetCreation", "Ribbon.Sheet.Create" },
            { "ViewportPositionMatch", "Ribbon.Viewport.Match" },
            { "CropBoxMatch", "Ribbon.CbMatch" },
            { "ViewMatch", "Ribbon.ViewMatch" },
            { "SectionBoxMatch", "Ribbon.SbMatch" },
            { "RoomTagAutoCreator", "Ribbon.RoomTag" },
            { "Room3DColor", "Ribbon.Room3DColor" },
            { "FilledRegionSplitMerge2", "Ribbon.FilledRegion" },
            { "FillPatternIO", "Ribbon.FillPatternIO" },
            { "LineMerge", "Ribbon.LineMerge" },
            { "BeamUnderLevel", "Ribbon.BeamUnder" },
            { "BeamTopLevel", "Ribbon.BeamTop" },
            { "FireProtection", "Ribbon.FireProtection" },
            { "Formwork", "Ribbon.Formwork" },
            { "GenericModelMerge", "Ribbon.GmMerge" },
            { "DuplicateInstance", "Ribbon.DupInst" },
            { "FloorJoin", "Ribbon.FloorJoin" },
            { "FloorSeamHide", "Ribbon.FloorSeam" },
            { "RealtimeRender", "Ribbon.RtRender" },
            { "ExcelExport", "Ribbon.Excel.Export" },
            { "ExcelImport", "Ribbon.Excel.Import" },
            { "ParameterCleanup", "Ribbon.ParamCleanup" },
            { "ParameterValueReplace", "Ribbon.ValueReplace" },
            { "ParameterValueMove", "Ribbon.ValueMove" },
            { "FilterManagement", "Ribbon.FilterMgmt" },
            { "ViewTemplateManagement", "Ribbon.TemplateMgmt" },
            { "DwgLayerTransfer", "Ribbon.DwgVg" },
            { "AutoBackup", "Ribbon.AutoBackup" },
            { "About", "Ribbon.Settings.About" },
            { "Manual", "Ribbon.Settings.Manual" },
        };

        private static readonly Dictionary<string, string> _buttonTipKeys = new Dictionary<string, string>
        {
            { "GridBubbleBoth", "Ribbon.GridBubble.Both.Tip" },
            { "GridBubbleLeft", "Ribbon.GridBubble.Left.Tip" },
            { "GridBubbleRight", "Ribbon.GridBubble.Right.Tip" },
            { "SheetCreation", "Ribbon.Sheet.Create.Tip" },
            { "ViewportPositionMatch", "Ribbon.Viewport.Match.Tip" },
            { "CropBoxMatch", "Ribbon.CbMatch.Tip" },
            { "ViewMatch", "Ribbon.ViewMatch.Tip" },
            { "SectionBoxMatch", "Ribbon.SbMatch.Tip" },
            { "RoomTagAutoCreator", "Ribbon.RoomTag.Tip" },
            { "Room3DColor", "Ribbon.Room3DColor.Tip" },
            { "FilledRegionSplitMerge2", "Ribbon.FilledRegion.Tip" },
            { "FillPatternIO", "Ribbon.FillPatternIO.Tip" },
            { "LineMerge", "Ribbon.LineMerge.Tip" },
            { "BeamUnderLevel", "Ribbon.BeamUnder.Tip" },
            { "BeamTopLevel", "Ribbon.BeamTop.Tip" },
            { "FireProtection", "Ribbon.FireProtection.Tip" },
            { "Formwork", "Ribbon.Formwork.Tip" },
            { "GenericModelMerge", "Ribbon.GmMerge.Tip" },
            { "DuplicateInstance", "Ribbon.DupInst.Tip" },
            { "FloorJoin", "Ribbon.FloorJoin.Tip" },
            { "FloorSeamHide", "Ribbon.FloorSeam.Tip" },
            { "RealtimeRender", "Ribbon.RtRender.Tip" },
            { "ExcelExport", "Ribbon.Excel.Export.Tip" },
            { "ExcelImport", "Ribbon.Excel.Import.Tip" },
            { "ParameterCleanup", "Ribbon.ParamCleanup.Tip" },
            { "ParameterValueReplace", "Ribbon.ValueReplace.Tip" },
            { "ParameterValueMove", "Ribbon.ValueMove.Tip" },
            { "FilterManagement", "Ribbon.FilterMgmt.Tip" },
            { "ViewTemplateManagement", "Ribbon.TemplateMgmt.Tip" },
            { "DwgLayerTransfer", "Ribbon.DwgVg.Tip" },
            { "AutoBackup", "Ribbon.AutoBackup.Tip" },
            { "About", "Ribbon.Settings.About.Tip" },
            { "Manual", "Ribbon.Settings.Manual.Tip" },
            { "PrintHiddenToggle", "Ribbon.PrintHidden.Tip" },
            // 言語メニューの各項目。ボタン名(JP/US/CN)は言語共通なので _buttonTextKeys には入れない。
            { "LangJP", "Ribbon.Settings.Lang.JP.Tip" },
            { "LangUS", "Ribbon.Settings.Lang.US.Tip" },
            { "LangCN", "Ribbon.Settings.Lang.CN.Tip" },
        };

        /// <summary>起動処理のログ。出力先・ローテーション・ON/OFF は DiagLog に一元化している。</summary>
        private static void Log(string msg) => DiagLog.Write(msg);

        /// <summary>言語切替時に文言を更新できるよう、生成したリボン項目を登録する。</summary>
        private static void RegisterButton(string key, RibbonItem item)
        {
            if (item != null) _buttons[key] = item;
        }

        public Result OnStartup(UIControlledApplication application)
        {
            AppDomain.CurrentDomain.AssemblyResolve += OnAssemblyResolve;

            try
            {
                try
                {
                    var asm = Assembly.GetExecutingAssembly();
                    Log("OnStartup 開始");
                    Log($"  DLL場所: {asm.Location}");
                    Log($"  DLLバージョン: {asm.GetName().Version}");
                    Log($"  DLL更新日時: {File.GetLastWriteTime(asm.Location):yyyy-MM-dd HH:mm:ss}");
                    Log($"  .NET ランタイム: {System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription}");
                }
                catch { }

                if (ExpiryManager.IsExpired)
                {
                    Log("有効期限切れのため終了");
                    TaskDialog.Show(
                        Loc.S("Expiry.Title"),
                        string.Format(Loc.S("Expiry.ExpiredMessage"),
                            ExpiryManager.ExpiryDate.ToString("yyyy-MM-dd")));
                    return Result.Succeeded;
                }

                string tabName = "28 Tools";
                application.CreateRibbonTab(tabName);
                Log("リボンタブ作成完了");

                string assemblyPath = Assembly.GetExecutingAssembly().Location;

                CreateGridBubblePanel(application, tabName, assemblyPath);
                CreateSheetViewPanel(application, tabName, assemblyPath);
                CreateThreeDViewPanel(application, tabName, assemblyPath);
                CreateAnnotationPanel(application, tabName, assemblyPath);
                CreateStructuralPanel(application, tabName, assemblyPath);
                CreateQuantityPanel(application, tabName, assemblyPath);
                CreateModelPanel(application, tabName, assemblyPath);
                CreateRenderPanel(application, tabName, assemblyPath);
                CreateExcelPanel(application, tabName, assemblyPath);
                CreateParameterPanel(application, tabName, assemblyPath);
                CreateSettingsPanel(application, tabName, assemblyPath);
                Log("全パネル作成完了");

                Loc.LanguageChanged += UpdateRibbonLanguage;
                UpdateRibbonLanguage();

                Tools28.Commands.AutoBackup.Services.AutoBackupService.Instance.Initialize(application);
                // 印刷・PDF 出力の間だけ、タイプ名に「非表示」を含むテキストを隠す（ボタンなし・常時有効）
                Tools28.Commands.PrintHiddenText.PrintHiddenTextService.Instance.Initialize(application);
                // 型枠パネル (型枠数量算出で作るファミリ) の寸法を変えたら面積を計算し直す
                Tools28.Commands.FormworkCalculator.Engine.FormworkPanelUpdater.Register(application.ActiveAddInId);
                Log("OnStartup 完了");

                if (ExpiryManager.ShouldShowWarning)
                {
                    TaskDialog.Show(
                        Loc.S("Expiry.WarningTitle"),
                        string.Format(Loc.S("Expiry.WarningMessage"),
                            ExpiryManager.DaysRemaining,
                            ExpiryManager.ExpiryDate.ToString("yyyy-MM-dd")));
                }

                return Result.Succeeded;
            }
            catch (Exception ex)
            {
                Log($"OnStartup 例外: {ex}");
                TaskDialog.Show(Loc.S("Common.Error"), string.Format(Loc.S("App.StartupFailed"), ex.Message));
                return Result.Failed;
            }
        }

        public Result OnShutdown(UIControlledApplication application)
        {
            Tools28.Commands.AutoBackup.Services.AutoBackupService.Instance.Shutdown();
            Tools28.Commands.PrintHiddenText.PrintHiddenTextService.Instance.Shutdown();
            Tools28.Commands.FormworkCalculator.Engine.FormworkPanelUpdater.Unregister(application.ActiveAddInId);
            Loc.LanguageChanged -= UpdateRibbonLanguage;
            AppDomain.CurrentDomain.AssemblyResolve -= OnAssemblyResolve;
            return Result.Succeeded;
        }

        /// <summary>印刷非表示ボタンの文字・アイコンを現在の ON/OFF に合わせる（状態で変わるので _buttonTextKeys は使わない）</summary>
        internal static void UpdatePrintHiddenButton()
        {
            if (!_buttons.TryGetValue("PrintHiddenToggle", out var item) || !(item is PushButton btn)) return;
            bool on = Tools28.Commands.PrintHiddenText.PrintHiddenSettings.Enabled;
            try
            {
                btn.ItemText = Loc.S(on ? "Ribbon.PrintHidden.On" : "Ribbon.PrintHidden.Off");
                var img = LoadImage(on ? "print_hidden_on_16.png" : "print_hidden_off_16.png");
                if (img != null) btn.Image = img;
                var large = LoadImage(on ? "print_hidden_on.png" : "print_hidden_off.png");
                if (large != null) btn.LargeImage = large;
            }
            catch { }
        }

        internal static void UpdateRibbonLanguage()
        {
            for (int i = 0; i < _panels.Count && i < _panelKeys.Length; i++)
            {
                try { _panels[i].Title = Loc.S(_panelKeys[i]); } catch { }
            }

            foreach (var kv in _buttonTextKeys)
            {
                if (_buttons.TryGetValue(kv.Key, out var btn))
                {
                    try { btn.ItemText = Loc.S(kv.Value); } catch { }
                }
            }

            foreach (var kv in _buttonTipKeys)
            {
                if (_buttons.TryGetValue(kv.Key, out var btn))
                {
                    try { btn.ToolTip = Loc.S(kv.Value); } catch { }
                }
            }

            UpdatePrintHiddenButton();

            if (LanguagePulldown != null)
            {
                try
                {
                    LanguagePulldown.ItemText = Loc.CurrentLang;
                    LanguagePulldown.ToolTip = Loc.S("Ribbon.Settings.Lang.Tip");

                    string flagFile = $"flag_{Loc.CurrentLang.ToLower()}_16.png";
                    var flagImage = LoadImage(flagFile);
                    if (flagImage != null)
                        LanguagePulldown.Image = flagImage;
                } catch { }
            }
        }

        private Assembly OnAssemblyResolve(object sender, ResolveEventArgs args)
        {
            try
            {
                string assemblyName = new AssemblyName(args.Name).Name;

                // ClosedXML 等の NuGet パッケージが要求する .NET ライブラリは、
                // Revit の bin に含まれない場合があるため add-in フォルダから解決する。
                // 例: System.Runtime.CompilerServices.Unsafe (ClosedXML→DocumentFormat.OpenXml 経由)
                bool isNuGetDependency =
                    assemblyName.Equals("System.Runtime.CompilerServices.Unsafe",
                        StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.Equals("System.Memory",
                        StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.Equals("System.Buffers",
                        StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.Equals("System.Numerics.Vectors",
                        StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.Equals("System.IO.Packaging",
                        StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.Equals("System.Text.Encoding.CodePages",
                        StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.Equals("System.Threading.Tasks.Extensions",
                        StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.Equals("System.ValueTuple",
                        StringComparison.OrdinalIgnoreCase);

                // System/Framework アセンブリは解決しない（.NET 8 の resolver と競合してデッドロックの可能性）
                // ただし上記の NuGet 依存ライブラリは例外的に add-in フォルダから解決する
                if (!isNuGetDependency &&
                    (assemblyName.StartsWith("System.", StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.StartsWith("Microsoft.", StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.StartsWith("Autodesk.", StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.StartsWith("PresentationCore", StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.StartsWith("PresentationFramework", StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.StartsWith("WindowsBase", StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.StartsWith("mscorlib", StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.StartsWith("netstandard", StringComparison.OrdinalIgnoreCase) ||
                    assemblyName.EndsWith(".resources", StringComparison.OrdinalIgnoreCase)))
                {
                    return null;
                }

                string assemblyDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                if (string.IsNullOrEmpty(assemblyDir)) return null;
                string dllPath = Path.Combine(assemblyDir, assemblyName + ".dll");

                if (File.Exists(dllPath))
                {
                    DiagLog.Write($"AssemblyResolve: {assemblyName} を {dllPath} から読込");
                    return Assembly.LoadFrom(dllPath);
                }
            }
            catch (Exception ex)
            {
                DiagLog.Write($"AssemblyResolve 例外: {ex.Message}");
            }
            return null;
        }

        private RibbonItem AddButton(RibbonPanel panel, PushButtonData data)
        {
            var item = panel.AddItem(data);
            _buttons[data.Name] = item;
            return item;
        }

        private void CreateGridBubblePanel(UIControlledApplication application, string tabName, string assemblyPath)
        {
            RibbonPanel panel = application.CreateRibbonPanel(tabName, Loc.S("Ribbon.Panel.GridBubble"));
            _panels.Add(panel);

            var bothData = new PushButtonData("GridBubbleBoth", Loc.S("Ribbon.GridBubble.Both"), assemblyPath, "Tools28.Commands.GridBubble.ExecuteGridBubbleBothCommand");
            bothData.ToolTip = Loc.S("Ribbon.GridBubble.Both.Tip");
            bothData.Image = LoadImage("both_16.png");
            bothData.LargeImage = LoadImage("both.png");

            var leftData = new PushButtonData("GridBubbleLeft", Loc.S("Ribbon.GridBubble.Left"), assemblyPath, "Tools28.Commands.GridBubble.ExecuteGridBubbleLeftCommand");
            leftData.ToolTip = Loc.S("Ribbon.GridBubble.Left.Tip");
            leftData.Image = LoadImage("left_16.png");
            leftData.LargeImage = LoadImage("left.png");

            var rightData = new PushButtonData("GridBubbleRight", Loc.S("Ribbon.GridBubble.Right"), assemblyPath, "Tools28.Commands.GridBubble.ExecuteGridBubbleRightCommand");
            rightData.ToolTip = Loc.S("Ribbon.GridBubble.Right.Tip");
            rightData.Image = LoadImage("right_16.png");
            rightData.LargeImage = LoadImage("right.png");

            var stackedItems = panel.AddStackedItems(bothData, leftData, rightData);
            _buttons["GridBubbleBoth"] = stackedItems[0] as RibbonItem;
            _buttons["GridBubbleLeft"] = stackedItems[1] as RibbonItem;
            _buttons["GridBubbleRight"] = stackedItems[2] as RibbonItem;
        }

        private void CreateSheetViewPanel(UIControlledApplication application, string tabName, string assemblyPath)
        {
            RibbonPanel panel = application.CreateRibbonPanel(tabName, Loc.S("Ribbon.Panel.SheetView"));
            _panels.Add(panel);

            var sheetData = new PushButtonData("SheetCreation", Loc.S("Ribbon.Sheet.Create"), assemblyPath, "Tools28.Commands.SheetCreation.ExecuteSheetCreationCommand");
            sheetData.ToolTip = Loc.S("Ribbon.Sheet.Create.Tip");
            sheetData.LargeImage = LoadImage("sheet_creation.png");
            AddButton(panel, sheetData);

            panel.AddSeparator();

            // ビューポート位置合わせ（Revit の「タイプ プロパティを一致」と同じ操作。旧 位置コピー／位置ペーストを統合）
            var vpMatchData = new PushButtonData("ViewportPositionMatch", Loc.S("Ribbon.Viewport.Match"), assemblyPath, "Tools28.Commands.ViewportPosition.ViewportMatchCommand");
            vpMatchData.ToolTip = Loc.S("Ribbon.Viewport.Match.Tip");
            vpMatchData.Image = LoadImage("viewport_match_16.png");
            vpMatchData.LargeImage = LoadImage("viewport_match.png");
            AddButton(panel, vpMatchData);

            panel.AddSeparator();

            // トリミング領域合わせ（コピー／ペーストを1ボタンにまとめた。ViewSettingMatchCommandBase）
            var cbMatchData = new PushButtonData("CropBoxMatch", Loc.S("Ribbon.CbMatch"), assemblyPath, "Tools28.Commands.CropBoxCopy.CropBoxMatchCommand");
            cbMatchData.ToolTip = Loc.S("Ribbon.CbMatch.Tip");
            cbMatchData.Image = LoadImage("cropbox_copy_16.png");
            cbMatchData.LargeImage = LoadImage("cropbox_copy.png");
            AddButton(panel, cbMatchData);

            panel.AddSeparator();

            var filterMgmtData = new PushButtonData("FilterManagement", Loc.S("Ribbon.FilterMgmt"), assemblyPath, "Tools28.Commands.FilterManagement.FilterManagementCommand");
            filterMgmtData.ToolTip = Loc.S("Ribbon.FilterMgmt.Tip");
            filterMgmtData.Image = LoadImage("filter_management_16.png");
            filterMgmtData.LargeImage = LoadImage("filter_management.png");
            AddButton(panel, filterMgmtData);

            var templateMgmtData = new PushButtonData("ViewTemplateManagement", Loc.S("Ribbon.TemplateMgmt"), assemblyPath, "Tools28.Commands.ViewTemplateManagement.ViewTemplateManagementCommand");
            templateMgmtData.ToolTip = Loc.S("Ribbon.TemplateMgmt.Tip");
            templateMgmtData.Image = LoadImage("view_template_16.png");
            templateMgmtData.LargeImage = LoadImage("view_template.png");
            AddButton(panel, templateMgmtData);

            var dwgVgData = new PushButtonData("DwgLayerTransfer", Loc.S("Ribbon.DwgVg"), assemblyPath, "Tools28.Commands.DwgLayerTransfer.DwgLayerTransferCommand");
            dwgVgData.ToolTip = Loc.S("Ribbon.DwgVg.Tip");
            dwgVgData.Image = LoadImage("dwg_layer_transfer_16.png");
            dwgVgData.LargeImage = LoadImage("dwg_layer_transfer.png");
            AddButton(panel, dwgVgData);
        }

        private void CreateThreeDViewPanel(UIControlledApplication application, string tabName, string assemblyPath)
        {
            RibbonPanel panel = application.CreateRibbonPanel(tabName, Loc.S("Ribbon.Panel.3DView"));
            _panels.Add(panel);

            // 視点・切断ボックスは、コピー／ペーストを1ボタンにまとめた「〜合わせ」（ViewSettingMatchCommandBase）
            var viewMatchData = new PushButtonData("ViewMatch", Loc.S("Ribbon.ViewMatch"), assemblyPath, "Tools28.Commands.ViewCopy.ViewMatchCommand");
            viewMatchData.ToolTip = Loc.S("Ribbon.ViewMatch.Tip");
            viewMatchData.LargeImage = LoadImage("view_match.png");
            AddButton(panel, viewMatchData);

            panel.AddSeparator();

            var sbMatchData = new PushButtonData("SectionBoxMatch", Loc.S("Ribbon.SbMatch"), assemblyPath, "Tools28.Commands.SectionBoxCopy.SectionBoxMatchCommand");
            sbMatchData.ToolTip = Loc.S("Ribbon.SbMatch.Tip");
            sbMatchData.LargeImage = LoadImage("sectionbox_match.png");
            AddButton(panel, sbMatchData);
        }

        private void CreateAnnotationPanel(UIControlledApplication application, string tabName, string assemblyPath)
        {
            RibbonPanel panel = application.CreateRibbonPanel(tabName, Loc.S("Ribbon.Panel.Annotation"));
            _panels.Add(panel);

            var roomTagData = new PushButtonData("RoomTagAutoCreator", Loc.S("Ribbon.RoomTag"), assemblyPath, "Tools28.Commands.RoomTagCreator.RoomTagAutoCreatorCommand");
            roomTagData.ToolTip = Loc.S("Ribbon.RoomTag.Tip");
            roomTagData.LargeImage = LoadImage("room_tag.png");
            AddButton(panel, roomTagData);

            var room3dColorData = new PushButtonData("Room3DColor", Loc.S("Ribbon.Room3DColor"), assemblyPath, "Tools28.Commands.Room3DColor.Room3DColorCommand");
            room3dColorData.ToolTip = Loc.S("Ribbon.Room3DColor.Tip");
            room3dColorData.LargeImage = LoadImage("room_3d_color.png");
            AddButton(panel, room3dColorData);

            panel.AddSeparator();

            var filledData = new PushButtonData("FilledRegionSplitMerge2", Loc.S("Ribbon.FilledRegion"), assemblyPath, "Tools28.Commands.FilledRegionSplitMerge.FilledRegionSplitMergeCommand");
            filledData.ToolTip = Loc.S("Ribbon.FilledRegion.Tip");
            filledData.LargeImage = LoadImage("filled_region.png");
            AddButton(panel, filledData);

            var fillPatternData = new PushButtonData("FillPatternIO", Loc.S("Ribbon.FillPatternIO"), assemblyPath, "Tools28.Commands.FillPatternIO.FillPatternIOCommand");
            fillPatternData.ToolTip = Loc.S("Ribbon.FillPatternIO.Tip");
            fillPatternData.LargeImage = LoadImage("fill_pattern_io.png");
            AddButton(panel, fillPatternData);

            var lineMergeData = new PushButtonData("LineMerge", Loc.S("Ribbon.LineMerge"), assemblyPath, "Tools28.Commands.LineMerge.LineMergeCommand");
            lineMergeData.ToolTip = Loc.S("Ribbon.LineMerge.Tip");
            lineMergeData.LargeImage = LoadImage("line_merge.png");
            AddButton(panel, lineMergeData);
        }

        private void CreateStructuralPanel(UIControlledApplication application, string tabName, string assemblyPath)
        {
            RibbonPanel panel = application.CreateRibbonPanel(tabName, Loc.S("Ribbon.Panel.Structural"));
            _panels.Add(panel);

            var beamUnderData = new PushButtonData("BeamUnderLevel", Loc.S("Ribbon.BeamUnder"), assemblyPath, "Tools28.Commands.BeamUnderLevel.BeamUnderLevelCommand");
            beamUnderData.ToolTip = Loc.S("Ribbon.BeamUnder.Tip");
            beamUnderData.LargeImage = LoadImage("beam_under_level.png");
            AddButton(panel, beamUnderData);

            var beamTopData = new PushButtonData("BeamTopLevel", Loc.S("Ribbon.BeamTop"), assemblyPath, "Tools28.Commands.BeamTopLevel.BeamTopLevelCommand");
            beamTopData.ToolTip = Loc.S("Ribbon.BeamTop.Tip");
            beamTopData.LargeImage = LoadImage("beam_top_level.png");
            AddButton(panel, beamTopData);

            panel.AddSeparator();

            var fireData = new PushButtonData("FireProtection", Loc.S("Ribbon.FireProtection"), assemblyPath, "Tools28.Commands.FireProtection.FireProtectionCommand");
            fireData.ToolTip = Loc.S("Ribbon.FireProtection.Tip");
            fireData.LargeImage = LoadImage("fire_protection.png");
            AddButton(panel, fireData);
        }

        private void CreateQuantityPanel(UIControlledApplication application, string tabName, string assemblyPath)
        {
            RibbonPanel panel = application.CreateRibbonPanel(tabName, Loc.S("Ribbon.Panel.Quantity"));
            _panels.Add(panel);

            var formworkData = new PushButtonData("Formwork", Loc.S("Ribbon.Formwork"), assemblyPath, "Tools28.Commands.FormworkCalculator.FormworkCalculatorCommand");
            formworkData.ToolTip = Loc.S("Ribbon.Formwork.Tip");
            formworkData.LargeImage = LoadImage("formwork.png");
            AddButton(panel, formworkData);
        }

        private void CreateModelPanel(UIControlledApplication application, string tabName, string assemblyPath)
        {
            RibbonPanel panel = application.CreateRibbonPanel(tabName, Loc.S("Ribbon.Panel.Model"));
            _panels.Add(panel);

            var mergeData = new PushButtonData("GenericModelMerge", Loc.S("Ribbon.GmMerge"), assemblyPath, "Tools28.Commands.GenericModelMerge.GenericModelMergeCommand");
            mergeData.ToolTip = Loc.S("Ribbon.GmMerge.Tip");
            mergeData.Image = LoadImage("generic_model_merge_16.png");
            mergeData.LargeImage = LoadImage("generic_model_merge.png");
            AddButton(panel, mergeData);

            var dupData = new PushButtonData("DuplicateInstance", Loc.S("Ribbon.DupInst"), assemblyPath, "Tools28.Commands.DuplicateInstance.DuplicateInstanceCommand");
            dupData.ToolTip = Loc.S("Ribbon.DupInst.Tip");
            dupData.Image = LoadImage("duplicate_instance_16.png");
            dupData.LargeImage = LoadImage("duplicate_instance.png");
            AddButton(panel, dupData);

            var floorJoinData = new PushButtonData("FloorJoin", Loc.S("Ribbon.FloorJoin"), assemblyPath, "Tools28.Commands.FloorSeam.FloorJoinCommand");
            floorJoinData.ToolTip = Loc.S("Ribbon.FloorJoin.Tip");
            floorJoinData.Image = LoadImage("floor_join_16.png");
            floorJoinData.LargeImage = LoadImage("floor_join.png");
            AddButton(panel, floorJoinData);

            var floorSeamData = new PushButtonData("FloorSeamHide", Loc.S("Ribbon.FloorSeam"), assemblyPath, "Tools28.Commands.FloorSeam.FloorSeamHideCommand");
            floorSeamData.ToolTip = Loc.S("Ribbon.FloorSeam.Tip");
            floorSeamData.Image = LoadImage("floor_seam_16.png");
            floorSeamData.LargeImage = LoadImage("floor_seam.png");
            AddButton(panel, floorSeamData);
        }

        private void CreateRenderPanel(UIControlledApplication application, string tabName, string assemblyPath)
        {
            RibbonPanel panel = application.CreateRibbonPanel(tabName, Loc.S("Ribbon.Panel.Render"));
            _panels.Add(panel);

            var renderData = new PushButtonData("RealtimeRender", Loc.S("Ribbon.RtRender"), assemblyPath, "Tools28.Commands.RealtimeRender.RealtimeRenderCommand");
            renderData.ToolTip = Loc.S("Ribbon.RtRender.Tip");
            renderData.Image = LoadImage("realtime_render_16.png");
            renderData.LargeImage = LoadImage("realtime_render.png");
            AddButton(panel, renderData);
        }

        private void CreateExcelPanel(UIControlledApplication application, string tabName, string assemblyPath)
        {
            RibbonPanel panel = application.CreateRibbonPanel(tabName, Loc.S("Ribbon.Panel.Excel"));
            _panels.Add(panel);

            var exportData = new PushButtonData("ExcelExport", Loc.S("Ribbon.Excel.Export"), assemblyPath, "Tools28.Commands.ExcelExportImport.ExcelExportCommand");
            exportData.ToolTip = Loc.S("Ribbon.Excel.Export.Tip");
            exportData.LargeImage = LoadImage("excel_export.png");
            AddButton(panel, exportData);

            var importData = new PushButtonData("ExcelImport", Loc.S("Ribbon.Excel.Import"), assemblyPath, "Tools28.Commands.ExcelExportImport.ExcelImportCommand");
            importData.ToolTip = Loc.S("Ribbon.Excel.Import.Tip");
            importData.LargeImage = LoadImage("excel_import.png");
            AddButton(panel, importData);
        }

        private void CreateParameterPanel(UIControlledApplication application, string tabName, string assemblyPath)
        {
            RibbonPanel panel = application.CreateRibbonPanel(tabName, Loc.S("Ribbon.Panel.Parameter"));
            _panels.Add(panel);

            var cleanupData = new PushButtonData("ParameterCleanup", Loc.S("Ribbon.ParamCleanup"), assemblyPath, "Tools28.Commands.ParameterCleanup.ParameterCleanupCommand");
            cleanupData.ToolTip = Loc.S("Ribbon.ParamCleanup.Tip");
            cleanupData.Image = LoadImage("parameter_cleanup_16.png");
            cleanupData.LargeImage = LoadImage("parameter_cleanup.png");
            AddButton(panel, cleanupData);

            var replaceData = new PushButtonData("ParameterValueReplace", Loc.S("Ribbon.ValueReplace"), assemblyPath, "Tools28.Commands.ParameterValueReplace.ParameterValueReplaceCommand");
            replaceData.ToolTip = Loc.S("Ribbon.ValueReplace.Tip");
            replaceData.Image = LoadImage("parameter_value_replace_16.png");
            replaceData.LargeImage = LoadImage("parameter_value_replace.png");
            AddButton(panel, replaceData);

            var moveData = new PushButtonData("ParameterValueMove", Loc.S("Ribbon.ValueMove"), assemblyPath, "Tools28.Commands.ParameterValueReplace.ParameterValueMoveCommand");
            moveData.ToolTip = Loc.S("Ribbon.ValueMove.Tip");
            moveData.Image = LoadImage("parameter_value_move_16.png");
            moveData.LargeImage = LoadImage("parameter_value_move.png");
            AddButton(panel, moveData);
        }

        private void CreateSettingsPanel(UIControlledApplication application, string tabName, string assemblyPath)
        {
            RibbonPanel panel = application.CreateRibbonPanel(tabName, Loc.S("Ribbon.Panel.Settings"));
            _panels.Add(panel);

            var backupData = new PushButtonData("AutoBackup", Loc.S("Ribbon.AutoBackup"), assemblyPath, "Tools28.Commands.AutoBackup.AutoBackupCommand");
            backupData.ToolTip = Loc.S("Ribbon.AutoBackup.Tip");
            backupData.Image = LoadImage("auto_backup_16.png");
            backupData.LargeImage = LoadImage("auto_backup.png");
            backupData.AvailabilityClassName = AlwaysAvailable.ClassName;
            AddButton(panel, backupData);

            // 印刷・PDF の間だけ「非表示」の注釈を隠す機能の ON/OFF（自動バックアップと同じ大きいボタン。既定は ON）
            bool printHiddenOn = Tools28.Commands.PrintHiddenText.PrintHiddenSettings.Enabled;
            var printHiddenData = new PushButtonData("PrintHiddenToggle",
                Loc.S(printHiddenOn ? "Ribbon.PrintHidden.On" : "Ribbon.PrintHidden.Off"),
                assemblyPath, "Tools28.Commands.PrintHiddenText.PrintHiddenToggleCommand");
            printHiddenData.ToolTip = Loc.S("Ribbon.PrintHidden.Tip");
            printHiddenData.Image = LoadImage(printHiddenOn ? "print_hidden_on_16.png" : "print_hidden_off_16.png");
            printHiddenData.LargeImage = LoadImage(printHiddenOn ? "print_hidden_on.png" : "print_hidden_off.png");
            printHiddenData.AvailabilityClassName = AlwaysAvailable.ClassName;
            AddButton(panel, printHiddenData);

            string currentLang = Loc.CurrentLang;
            string flagIcon = $"flag_{currentLang.ToLower()}_16.png";
            if (currentLang == "US") flagIcon = "flag_us_16.png";

            var langData = new PulldownButtonData("LanguageSwitch", currentLang);
            langData.ToolTip = Loc.S("Ribbon.Settings.Lang.Tip");
            langData.Image = LoadImage(flagIcon);

            var aboutData = new PushButtonData("About", Loc.S("Ribbon.Settings.About"), assemblyPath, "Tools28.Commands.LanguageSwitch.AboutCommand");
            aboutData.ToolTip = Loc.S("Ribbon.Settings.About.Tip");
            aboutData.Image = LoadImage("ver_16.png");
            aboutData.AvailabilityClassName = AlwaysAvailable.ClassName;

            var manualData = new PushButtonData("Manual", Loc.S("Ribbon.Settings.Manual"), assemblyPath, "Tools28.Commands.LanguageSwitch.ManualCommand");
            manualData.ToolTip = Loc.S("Ribbon.Settings.Manual.Tip");
            manualData.Image = LoadImage("manual_16.png");
            manualData.AvailabilityClassName = AlwaysAvailable.ClassName;

            var stackedItems = panel.AddStackedItems(langData, aboutData, manualData);

            _buttons["About"] = stackedItems[1] as RibbonItem;
            _buttons["Manual"] = stackedItems[2] as RibbonItem;

            LanguagePulldown = stackedItems[0] as PulldownButton;
            if (LanguagePulldown != null)
            {
                var jpData = new PushButtonData("LangJP", "JP", assemblyPath, "Tools28.Commands.LanguageSwitch.SwitchToJapaneseCommand");
                jpData.Image = LoadImage("flag_jp_16.png");
                jpData.AvailabilityClassName = AlwaysAvailable.ClassName;
                jpData.LargeImage = LoadImage("flag_jp_32.png");
                jpData.ToolTip = Loc.S("Ribbon.Settings.Lang.JP.Tip");
                // 戻り値を保持しないと UpdateRibbonLanguage() の対象外になり、
                // 言語を切り替えてもツールチップが旧言語のまま残る。
                RegisterButton("LangJP", LanguagePulldown.AddPushButton(jpData));

                var enData = new PushButtonData("LangUS", "US", assemblyPath, "Tools28.Commands.LanguageSwitch.SwitchToEnglishCommand");
                enData.Image = LoadImage("flag_us_16.png");
                enData.AvailabilityClassName = AlwaysAvailable.ClassName;
                enData.LargeImage = LoadImage("flag_us_32.png");
                enData.ToolTip = Loc.S("Ribbon.Settings.Lang.US.Tip");
                RegisterButton("LangUS", LanguagePulldown.AddPushButton(enData));

                var cnData = new PushButtonData("LangCN", "CN", assemblyPath, "Tools28.Commands.LanguageSwitch.SwitchToChineseCommand");
                cnData.Image = LoadImage("flag_cn_16.png");
                cnData.AvailabilityClassName = AlwaysAvailable.ClassName;
                cnData.LargeImage = LoadImage("flag_cn_32.png");
                cnData.ToolTip = Loc.S("Ribbon.Settings.Lang.CN.Tip");
                RegisterButton("LangCN", LanguagePulldown.AddPushButton(cnData));
            }
        }

        private static BitmapImage LoadImage(string fileName)
        {
            try
            {
                string packUri = $"pack://application:,,,/Tools28;component/Resources/Icons/{fileName}";
                var image = new BitmapImage(new Uri(packUri));
                image.Freeze();
                return image;
            }
            catch { }

            try
            {
                string assemblyDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                string filePath = Path.Combine(assemblyDir, "Icons", fileName);
                if (File.Exists(filePath))
                {
                    var image = new BitmapImage();
                    image.BeginInit();
                    image.UriSource = new Uri(filePath, UriKind.Absolute);
                    image.CacheOption = BitmapCacheOption.OnLoad;
                    image.EndInit();
                    image.Freeze();
                    return image;
                }
            }
            catch { }

            return null;
        }
    }
}
