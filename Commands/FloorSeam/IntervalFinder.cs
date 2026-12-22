using System;
using System.Collections.Generic;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>
    /// 0〜1 の範囲のうち、条件を満たす区間を求める計算。
    /// 一定間隔で調べ、条件が切り替わる所は二分探索で細かく求める。Revit API に依存させない（単体で試せるように）。
    /// </summary>
    internal static class IntervalFinder
    {
        public static List<KeyValuePair<double, double>> Find(Func<double, bool> test, double length, double step)
        {
            var result = new List<KeyValuePair<double, double>>();
            int n = Math.Max(4, (int)Math.Ceiling(length / step));
            double start = 0;
            bool inside = test(0);
            for (int i = 1; i <= n; i++)
            {
                double t0 = (i - 1) / (double)n, t1 = i / (double)n;
                bool now = test(t1);
                if (now == inside) continue;

                double lo = t0, hi = t1;
                for (int k = 0; k < 12; k++)
                {
                    double mid = (lo + hi) / 2;
                    if (test(mid) == inside) lo = mid; else hi = mid;
                }
                // 条件を満たす側の端を使う（はみ出させない）
                if (inside) result.Add(new KeyValuePair<double, double>(start, lo));
                else start = hi;
                inside = now;
            }
            if (inside) result.Add(new KeyValuePair<double, double>(start, 1));
            return result;
        }
    }
}
