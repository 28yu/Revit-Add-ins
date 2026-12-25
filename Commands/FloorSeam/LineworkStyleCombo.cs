using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>
    /// ラインワークの「線種」コンボボックス。リボンは Revit と同じプロセスの WPF 画面なので、部品を直接さわって選ぶ。
    /// UI オートメーションだと約200件の候補を読むだけで十数秒かかるため、こちらを先に使う。UI スレッドで呼ぶこと。
    /// </summary>
    internal static class LineworkStyleCombo
    {
        /// <summary>Revit 2024 で確認した部品の名前。</summary>
        internal const string Id = "LineWorkCombo";

        internal enum State { NotFound, NoMatch, Changed, Ready }

        /// <summary>いま画面に出ている線種のコンボボックス。ラインワークの使用中だけ見つかる。</summary>
        public static Selector Find()
        {
            foreach (PresentationSource source in PresentationSource.CurrentSources.Cast<PresentationSource>().ToList())
            {
                if (source == null || source.IsDisposed || !source.CheckAccess() || source.RootVisual == null) continue;
                Selector s = Find(source.RootVisual);
                if (s != null) return s;
            }
            return null;
        }

        private static Selector Find(Visual root)
        {
            var stack = new Stack<DependencyObject>();
            stack.Push(root);
            while (stack.Count > 0)
            {
                DependencyObject d = stack.Pop();
                if (d is Selector s && s.IsVisible && (s.Name == Id || AutomationProperties.GetAutomationId(s) == Id)) return s;
                for (int i = VisualTreeHelper.GetChildrenCount(d) - 1; i >= 0; i--) stack.Push(VisualTreeHelper.GetChild(d, i));
            }
            return null;
        }

        /// <summary>選ばれていれば Ready。違えば選び直して Changed（次に呼んだとき Ready になれば確定）。</summary>
        public static State Select(Func<string, bool> match, out string info)
        {
            info = null;
            Selector combo = Find();
            if (combo == null) return State.NotFound;

            int index = -1;
            for (int i = 0; i < combo.Items.Count && index < 0; i++)
                if (Texts(combo.Items[i]).Any(match)) index = i;
            if (index < 0)
            {
                info = $"{combo.GetType().FullName} {combo.Items.Count}件: " + string.Join(" | ",
                    combo.Items.Cast<object>().Take(5).Select(o => $"{o?.GetType().FullName}[{string.Join(",", Texts(o).Take(4))}]"));
                return State.NoMatch;
            }
            if (combo.SelectedIndex == index) return State.Ready;
            combo.SelectedIndex = index;
            return State.Changed;
        }

        /// <summary>候補の表示名になりうる文字列。候補の型は公開されていないので、文字のプロパティをひととおり見る。</summary>
        private static IEnumerable<string> Texts(object item)
        {
            if (item == null) yield break;
            if (item is string text) { yield return text; yield break; }
            if (item is TextBlock block) { yield return block.Text; yield break; }
            if (item is ContentControl control)
            {
                foreach (string s in Texts(control.Content)) yield return s;
                yield break;
            }
            if (item is Panel panel)
            {
                foreach (object child in panel.Children)
                    foreach (string s in Texts(child)) yield return s;
                yield break;
            }
            yield return item.ToString();
            foreach (PropertyInfo p in item.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                if (p.PropertyType != typeof(string) || !p.CanRead || p.GetIndexParameters().Length > 0) continue;
                string value = null;
                try { value = p.GetValue(item, null) as string; } catch { }
                if (!string.IsNullOrEmpty(value)) yield return value;
            }
        }
    }
}
