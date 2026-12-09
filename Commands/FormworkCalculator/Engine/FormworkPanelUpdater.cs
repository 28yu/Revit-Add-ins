using System;
using Autodesk.Revit.DB;

namespace Tools28.Commands.FormworkCalculator.Engine
{
    /// <summary>
    /// 型枠パネル (ファミリ) を手で変更したときに呼ばれる。
    ///   - 面積 (28Tools_Formwork_面積) を 幅 × 高さ (または 幅 × 奥行) で計算し直す
    ///   - 「手動編集」の印 (28Tools_Formwork_手動編集 = Yes) を付ける
    ///     → 再実行時に「手で変えた型枠を残す」を選んでいれば、削除・作り直しされない
    ///
    /// アドイン自身が型枠を作り直している間 (Suspended) は何もしない。
    /// 新規作成 (Added) は対象外で、既存のパネルの変更 (Modified) だけを扱う。
    /// </summary>
    internal class FormworkPanelUpdater : IUpdater
    {
        private static readonly Guid UpdaterGuid = new Guid("6C1B2E44-8F0A-4D3B-9E57-2A8C4F1D7B90");
        private readonly UpdaterId _id;

        /// <summary>アドインが型枠を作成・削除している間は true にする。</summary>
        internal static bool Suspended { get; set; }

        private FormworkPanelUpdater(AddInId addInId)
        {
            _id = new UpdaterId(addInId, UpdaterGuid);
        }

        /// <summary>アドイン起動時に 1 回呼ぶ。</summary>
        internal static void Register(AddInId addInId)
        {
            try
            {
                var updater = new FormworkPanelUpdater(addInId);
                if (UpdaterRegistry.IsUpdaterRegistered(updater.GetUpdaterId())) return;
                // isOptional = true: アドインが無い PC でモデルを開いても警告を出さない
                UpdaterRegistry.RegisterUpdater(updater, true);
                var filter = new LogicalAndFilter(
                    new ElementCategoryFilter(FormworkParameterManager.FormworkCategory),
                    new ElementClassFilter(typeof(FamilyInstance)));
                UpdaterRegistry.AddTrigger(updater.GetUpdaterId(), filter, Element.GetChangeTypeAny());
            }
            catch (Exception ex)
            {
                DiagLog.Write($"[Formwork] PanelUpdater register EX: {ex.Message}");
            }
        }

        internal static void Unregister(AddInId addInId)
        {
            try
            {
                var id = new UpdaterId(addInId, UpdaterGuid);
                if (UpdaterRegistry.IsUpdaterRegistered(id)) UpdaterRegistry.UnregisterUpdater(id);
            }
            catch { }
        }

        public void Execute(UpdaterData data)
        {
            if (Suspended) return;
            Document doc = data.GetDocument();
            foreach (ElementId id in data.GetModifiedElementIds())
            {
                try
                {
                    Element e = doc.GetElement(id);
                    if (e == null || !FormworkPanelFamily.IsPanel(e, out bool vertical)) continue;
                    if (FormworkParameterManager.GetString(e, FormworkParameterManager.ParamMarker) == string.Empty)
                        continue;

                    double w = GetLength(e, FormworkPanelFamily.ParamWidth);
                    double h = GetLength(e, vertical ? FormworkPanelFamily.ParamHeight : FormworkPanelFamily.ParamDepth);
                    double area = w * h;
                    if (Math.Abs(FormworkParameterManager.GetAreaFeet2(e) - area) > 1e-6)
                        FormworkParameterManager.SetAreaFeet2(e, area);
                    if (!FormworkParameterManager.IsEdited(e))
                        FormworkParameterManager.MarkEdited(e);
                }
                catch { }
            }
        }

        private static double GetLength(Element e, string name)
        {
            var p = e.LookupParameter(name);
            return p != null && p.StorageType == StorageType.Double ? p.AsDouble() : 0;
        }

        public UpdaterId GetUpdaterId() => _id;
        public ChangePriority GetChangePriority() => ChangePriority.FloorsRoofsStructuralWalls;
        public string GetUpdaterName() => "Tools28 Formwork Panel";
        public string GetAdditionalInformation() => "Tools28: 型枠パネルの面積を寸法から再計算する";
    }
}
