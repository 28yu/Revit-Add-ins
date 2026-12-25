using System;
using System.Collections.Generic;
using System.Threading;
using System.Windows.Automation;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>Revit のリボンにあるコンボボックスを、UI オートメーションで操作して選ぶ（LineworkStyleCombo で選べないときの予備）。UI スレッド以外から呼ぶこと。</summary>
    internal class RibbonComboSelector
    {
        /// <summary>中身を調べて、目的の線種が無いと分かったもの（開いて調べるのは遅いので、2回は調べない）。</summary>
        private readonly HashSet<string> _others = new HashSet<string>();

        /// <param name="root">探す範囲。リボンだけに絞ると速い。</param>
        /// <param name="bottom">この高さ（画面座標）より上にあるコンボボックスだけを対象にする（リボンの範囲）。</param>
        public bool Select(IntPtr root, double bottom, Func<string, bool> match, List<string> seen)
        {
            var combos = new List<AutomationElement>();
            foreach (AutomationElement c in AutomationElement.FromHandle(root).FindAll(TreeScope.Descendants,
                         new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.ComboBox)))
            {
                try
                {
                    var info = c.Current;
                    // プロパティ欄のタイプ選択は、さわると「タイプを変更」の記録が残るので除く
                    if (info.AutomationId != "TypeSelector" && !info.IsOffscreen && info.IsEnabled && !info.BoundingRectangle.IsEmpty && info.BoundingRectangle.Top <= bottom)
                        combos.Add(c);
                }
                catch (ElementNotAvailableException) { }
            }

            // すでに選ばれていれば、開かずに終える（速い）
            foreach (AutomationElement c in combos)
            {
                try
                {
                    string now = CurrentValue(c, match);
                    if (!match(now)) continue;
                    seen.Add("UIA 選択済み: " + now);
                    return true;
                }
                catch (Exception ex) { seen.Add("UIA 失敗: " + ex.Message); }
            }
            foreach (AutomationElement c in combos)
            {
                try
                {
                    string key = string.Join(".", c.GetRuntimeId());
                    if (_others.Contains(key)) continue;
                    if (TrySelect(c, match, seen, out bool hasItems)) return true;
                    if (hasItems) _others.Add(key);
                }
                catch (Exception ex) { seen.Add("UIA 失敗: " + ex.Message); }
            }
            return false;
        }

        private static string CurrentValue(AutomationElement combo, Func<string, bool> match)
        {
            if (combo.TryGetCurrentPattern(SelectionPattern.Pattern, out object sp))
            {
                AutomationElement[] sel = ((SelectionPattern)sp).Current.GetSelection();
                if (sel != null && sel.Length > 0)
                {
                    string name = NameOf(sel[0], match);
                    if (match(name)) return name;
                }
            }
            return combo.TryGetCurrentPattern(ValuePattern.Pattern, out object vp) ? ((ValuePattern)vp).Current.Value : null;
        }

        /// <param name="hasItems">候補を読めたのに目的のものが無かった（＝別の用途のコンボボックス）か。</param>
        private static bool TrySelect(AutomationElement combo, Func<string, bool> match, List<string> seen, out bool hasItems)
        {
            hasItems = false;
            AutomationElement hit = Find(combo, match, out List<string> names);
            ExpandCollapsePattern expand = null;
            try
            {
                // 開かないと候補が読めない作りのものだけ開く
                if (hit == null && combo.TryGetCurrentPattern(ExpandCollapsePattern.Pattern, out object ep)
                    && ((ExpandCollapsePattern)ep).Current.ExpandCollapseState == ExpandCollapseState.Collapsed)
                {
                    expand = (ExpandCollapsePattern)ep;
                    expand.Expand();
                    for (int i = 0; i < 6 && hit == null; i++)
                    {
                        Thread.Sleep(50);
                        hit = Find(combo, match, out names);
                    }
                }
                seen.Add($"UIA {combo.Current.ClassName} name='{combo.Current.Name}' id='{combo.Current.AutomationId}': {names.Count}件 ["
                    + string.Join(" | ", names.GetRange(0, Math.Min(8, names.Count))) + "]");
                if (hit == null) { hasItems = names.Count > 0; return false; }

                if (hit.TryGetCurrentPattern(ScrollItemPattern.Pattern, out object sp))
                    try { ((ScrollItemPattern)sp).ScrollIntoView(); } catch { }
                if (!hit.TryGetCurrentPattern(SelectionItemPattern.Pattern, out object ip)) return false;
                var select = (SelectionItemPattern)ip;
                select.Select();
                for (int i = 0; i < 10; i++)
                {
                    if (select.Current.IsSelected) return true;
                    Thread.Sleep(30);
                }
                return false;
            }
            finally
            {
                if (expand != null) try { expand.Collapse(); } catch { }
            }
        }

        private static AutomationElement Find(AutomationElement combo, Func<string, bool> match, out List<string> names)
        {
            names = new List<string>();
            foreach (AutomationElement item in combo.FindAll(TreeScope.Descendants,
                         new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.ListItem)))
            {
                string name = NameOf(item, match);
                names.Add(name);
                if (match(name)) return item;
            }
            return null;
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
