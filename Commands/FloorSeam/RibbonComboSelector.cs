using System;
using System.Collections.Generic;
using System.Threading;
using System.Windows.Automation;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>Revit のリボンにあるコンボボックスを、UI オートメーションで操作して選ぶ。UI スレッド以外から呼ぶこと。</summary>
    internal static class RibbonComboSelector
    {
        /// <param name="bottom">この高さ（画面座標）より上にあるコンボボックスだけを対象にする（リボンの範囲）。</param>
        public static bool Select(IntPtr root, double bottom, Func<string, bool> match, List<string> seen)
        {
            AutomationElementCollection combos = AutomationElement.FromHandle(root).FindAll(TreeScope.Descendants,
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.ComboBox));
            foreach (AutomationElement combo in combos)
            {
                try
                {
                    var info = combo.Current;
                    if (info.IsOffscreen || !info.IsEnabled || info.BoundingRectangle.IsEmpty || info.BoundingRectangle.Top > bottom) continue;
                    if (TrySelect(combo, match, seen)) return true;
                }
                catch (Exception ex) { seen.Add("UIA 失敗: " + ex.Message); }
            }
            return false;
        }

        private static bool TrySelect(AutomationElement combo, Func<string, bool> match, List<string> seen)
        {
            ExpandCollapsePattern expand = combo.TryGetCurrentPattern(ExpandCollapsePattern.Pattern, out object ep)
                ? (ExpandCollapsePattern)ep : null;
            bool opened = false;
            try
            {
                if (expand != null && expand.Current.ExpandCollapseState == ExpandCollapseState.Collapsed)
                {
                    expand.Expand();
                    opened = true;
                    Thread.Sleep(250);
                }

                var names = new List<string>();
                AutomationElement hit = null;
                foreach (AutomationElement item in combo.FindAll(TreeScope.Descendants,
                             new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.ListItem)))
                {
                    string name = NameOf(item, match);
                    names.Add(name);
                    if (hit == null && match(name)) hit = item;
                }
                seen.Add($"UIA {combo.Current.ClassName} name='{combo.Current.Name}' id='{combo.Current.AutomationId}': {names.Count}件 ["
                    + string.Join(" | ", names.GetRange(0, Math.Min(8, names.Count))) + "]");
                if (hit == null) return false;

                if (hit.TryGetCurrentPattern(ScrollItemPattern.Pattern, out object sp))
                    try { ((ScrollItemPattern)sp).ScrollIntoView(); } catch { }
                if (!hit.TryGetCurrentPattern(SelectionItemPattern.Pattern, out object ip)) return false;
                var select = (SelectionItemPattern)ip;
                select.Select();
                Thread.Sleep(150);
                return select.Current.IsSelected;
            }
            finally
            {
                if (opened) try { expand.Collapse(); } catch { }
            }
        }

        /// <summary>項目の名前。項目自体が文字を持たず、中の部品が持つ場合もある。</summary>
        private static string NameOf(AutomationElement item, Func<string, bool> match)
        {
            string name = item.Current.Name ?? "";
            if (match(name)) return name;
            foreach (AutomationElement t in item.FindAll(TreeScope.Descendants,
                         new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Text)))
            {
                if (match(t.Current.Name ?? "")) return t.Current.Name;
                if (name.Length == 0) name = t.Current.Name ?? "";
            }
            return name;
        }
    }
}
