using System;
using System.Collections.Generic;
using System.Linq;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>
    /// クリックをまとめるための計算（Revit に依存しない）。
    /// ラインワークの起動・線種の選択・画面の切り替えには時間がかかるので、できるだけ少ない回数にまとめる。
    /// </summary>
    internal static class ClickGrouping
    {
        /// <summary>画面の右・上の向きで測った範囲。</summary>
        internal struct Range2
        {
            public double R0, U0, R1, U1;
            public double W => R1 - R0;
            public double H => U1 - U0;
        }

        internal class Zoom
        {
            public List<int> Items;
            public Range2 Range;
        }

        /// <summary>
        /// 隣どうし（conflicts）が同じ組にならないように組分けする。戻り値は組の番号（0〜）。
        /// 床の枚数が増えても、組の数はふつう 2〜4 で済む。
        /// </summary>
        public static int[] Color(int count, IEnumerable<(int A, int B)> conflicts)
        {
            var next = Enumerable.Range(0, count).Select(_ => new HashSet<int>()).ToArray();
            foreach (var (a, b) in conflicts)
            {
                if (a == b) continue;
                next[a].Add(b); next[b].Add(a);
            }
            var color = Enumerable.Repeat(-1, count).ToArray();
            foreach (int i in Enumerable.Range(0, count).OrderByDescending(i => next[i].Count))
            {
                var used = new HashSet<int>(next[i].Select(j => color[j]));
                int c = 0;
                while (used.Contains(c)) c++;
                color[i] = c;
            }
            return color;
        }

        /// <summary>
        /// 点の集まりを、どの点もほかの線から minPixels 以上離れて見える範囲に分ける。まとめて映せないものだけ半分に割って拡大する。
        /// </summary>
        /// <param name="r">点の位置（右向き）</param>
        /// <param name="u">点の位置（上向き）</param>
        /// <param name="clearance">いちばん近いほかの線までの距離</param>
        public static List<Zoom> Split(IList<double> r, IList<double> u, IList<double> clearance,
            double widthPx, double heightPx, double minPixels)
        {
            var result = new List<Zoom>();
            var work = new Stack<List<int>>();
            work.Push(Enumerable.Range(0, r.Count).ToList());
            while (work.Count > 0)
            {
                List<int> items = work.Pop();
                if (items.Count == 0) continue;
                double r0 = items.Min(i => r[i]), r1 = items.Max(i => r[i]);
                double u0 = items.Min(i => u[i]), u1 = items.Max(i => u[i]);

                if (items.Count == 1)
                {
                    // 1本だけなら、ほかの線から十分離れて見える大きさまで拡大する（広げすぎ・寄りすぎは避ける）
                    double half = Math.Min(30, Math.Max(0.3, clearance[items[0]] * Math.Min(widthPx, heightPx) / (4 * minPixels)));
                    result.Add(new Zoom { Items = items, Range = new Range2 { R0 = r0 - half, R1 = r0 + half, U0 = u0 - half, U1 = u0 + half } });
                    continue;
                }

                // 画面の端にある操作ボタンなどを避けるため、まわりに余白を取る
                double pr = Math.Max(1, (r1 - r0) * 0.15), pu = Math.Max(1, (u1 - u0) * 0.15);
                var range = new Range2 { R0 = r0 - pr, R1 = r1 + pr, U0 = u0 - pu, U1 = u1 + pu };
                double pxPerFoot = Math.Min(widthPx / range.W, heightPx / range.H);
                // この大きさで見分けられるものは一度に済ませ、残りだけを拡大する
                var clear = items.Where(i => clearance[i] * pxPerFoot >= minPixels).ToList();
                if (clear.Count > 0)
                {
                    result.Add(new Zoom { Items = clear, Range = range });
                    work.Push(items.Except(clear).ToList());
                    continue;
                }
                IList<double> key = r1 - r0 > u1 - u0 ? r : u;
                var sorted = items.OrderBy(i => key[i]).ToList();
                work.Push(sorted.Skip(sorted.Count / 2).ToList());
                work.Push(sorted.Take(sorted.Count / 2).ToList());
            }
            return result;
        }
    }
}
