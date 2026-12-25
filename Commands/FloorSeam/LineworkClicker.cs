using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Autodesk.Revit.DB;
using Autodesk.Revit.DB.Events;
using Autodesk.Revit.UI;
using Autodesk.Revit.UI.Events;
using Tools28.Localization;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>
    /// ラインワークツールを起動し、線種を選んで、エッジを順番に自動クリックする。
    /// ラインワークには API が無く、PostCommand で起動することしかできないため、残りは画面操作で行う。
    ///
    /// 流れ（1回分＝ClickBatch ごと）:
    ///   Idling: 対象の床（互いに離れたもの）だけを一時的に表示 → ズーム
    ///   Idling: 画面上の位置を計算 → ラインワークを起動 → 別スレッドを開始
    ///   別スレッド: 線種を選ぶ → クリック → Esc でツールを終える
    /// 対象の床だけを表示するのは、同じ位置に重なる隣の床・壁などのエッジを間違えてクリックしないため。
    ///
    /// クリックは、カーソルを動かさずに Revit のビューへ直接知らせる（実行中もほかのアプリを使えるように）。
    /// それで反応が無いときだけ、利用者に確認してから実際のマウスを動かす方式に切り替える。
    /// </summary>
    internal class LineworkClicker
    {
        private enum Step { Prepare, Post, Running, Finish }

        private static LineworkClicker _active;
        public static bool IsRunning => _active != null;

        private readonly UIApplication _app;
        private readonly Document _doc;
        private readonly ViewPlan _view;
        private readonly List<ClickBatch> _all;
        private Queue<ClickBatch> _batches;
        private readonly string _title, _styleName, _doneKey, _footer;
        private readonly Func<string, bool> _match;
        private readonly IntPtr _hwnd;
        private readonly int _total;
        private readonly ScreenInput.POINT _cursor0;
        private readonly IList<XYZ> _zoom0;

        private volatile Step _step = Step.Prepare;
        private volatile string _abort;          // 中止した理由
        private volatile int _changes;           // モデルが変更された回数（クリックが効いたかの確認用）
        private volatile bool _realMouse;       // 実際のマウスを動かす方式（予備）
        private volatile bool _restart;          // 方式を切り替えて最初からやり直す
        private readonly ManualResetEventSlim _resumed = new ManualResetEventSlim();   // ツールが終わり、Revit に処理が戻った
        private readonly System.Windows.Threading.Dispatcher _dispatcher = System.Windows.Threading.Dispatcher.CurrentDispatcher;
        private bool _staleCombo;                // ツールの起動前から「線種」が画面に残っている
        private readonly RibbonComboSelector _ribbon = new RibbonComboSelector();
        private readonly System.Diagnostics.Stopwatch _clock = System.Diagnostics.Stopwatch.StartNew();
        private int _done, _noReaction, _errors;
        private ClickBatch _batch;

        /// <param name="styleNames">選ぶ線種の名前の候補（先頭を画面の案内に使う）。</param>
        public static void Start(UIApplication app, ViewPlan view, List<ClickBatch> batches, IList<string> styleNames,
            string title, string doneKey, string footer)
        {
            _active = new LineworkClicker(app, view, batches, styleNames, title, doneKey, footer);
            app.Idling += _active.OnIdling;
            app.Application.DocumentChanged += _active.OnDocumentChanged;
        }

        private LineworkClicker(UIApplication app, ViewPlan view, List<ClickBatch> batches, IList<string> styleNames,
            string title, string doneKey, string footer)
        {
            _app = app; _doc = view.Document; _view = view;
            _all = batches;
            _batches = new Queue<ClickBatch>(batches);
            _total = batches.Sum(b => b.Targets.Count);
            _title = title; _doneKey = doneKey; _footer = footer;
            _styleName = styleNames[0];
            var keys = new HashSet<string>(styleNames.Select(Normalize));
            _match = s => keys.Contains(Normalize(s));
            _hwnd = app.MainWindowHandle;
            _cursor0 = ScreenInput.Cursor;
            _zoom0 = FindUiView(app.ActiveUIDocument, view)?.GetZoomCorners();
            DiagLog.Write($"[Linework] 開始: {batches.Count} 回 / {_total} 本, 線種='{_styleName}'");
        }

        /// <summary>前後の &lt; &gt; は残して比べる（利用者が作った「非表示」という名前の線種と取り違えないため）。</summary>
        private static string Normalize(string s) =>
            (s ?? "").Replace('＜', '<').Replace('＞', '>').Replace(" ", "").Trim().ToLowerInvariant();

        public static UIView FindUiView(UIDocument uidoc, View view) =>
            uidoc?.GetOpenUIViews().FirstOrDefault(v => v.ViewId == view.Id);

        private void OnDocumentChanged(object sender, DocumentChangedEventArgs e)
        {
            // 何も変えない記録（プロパティ欄の「タイプを変更」など）は、クリックの結果ではないので数えない
            if (_step != Step.Running || e.GetModifiedElementIds().Count == 0) return;
            _changes++;
            DiagLog.Write($"[Linework] 変更: {string.Join(", ", e.GetTransactionNames())} 対象={string.Join(",", e.GetModifiedElementIds().Take(5))}");
        }

        private void OnIdling(object sender, IdlingEventArgs e)
        {
            if (_step == Step.Running) return;
            _resumed.Set();
            // 最小化している間は画面の位置が決まらないので、元に戻されるまで待つ
            if (_step != Step.Finish && ScreenInput.IsMinimized(_hwnd)) return;
            try
            {
                switch (_step)
                {
                    case Step.Prepare:
                        if (_restart)
                        {
                            _restart = false;
                            _noReaction = 0;
                            _batches = new Queue<ClickBatch>(_all);
                        }
                        if (_abort != null || _batches.Count == 0) { _step = Step.Finish; e.SetRaiseWithoutDelay(); return; }
                        CheckView();
                        _batch = _batches.Peek();
                        Prepare();
                        _batches.Dequeue();   // 失敗してやり直すときに飛ばさないよう、成功してから外す
                        _step = Step.Post;
                        e.SetRaiseWithoutDelay();
                        break;
                    case Step.Post:
                        CheckView();
                        Post();
                        break;
                    case Step.Finish:
                        Finish();
                        break;
                }
            }
            catch (Exception ex)
            {
                DiagLog.Write("[Linework] 失敗: " + ex);
                // Esc の直後はまだツールが終わっていないことがあるので、少しだけ待ってやり直す
                if (_step == Step.Prepare && ++_errors < 5) { Thread.Sleep(200); e.SetRaiseWithoutDelay(); return; }
                _abort = _abort ?? ex.Message;
                if (_step == Step.Finish) Stop(); else _step = Step.Finish;
            }
        }

        private void CheckView()
        {
            UIDocument uidoc = _app.ActiveUIDocument;
            if (uidoc == null || !uidoc.Document.Equals(_doc) || uidoc.ActiveView?.Id != _view.Id)
            {
                _errors = 99;
                throw new InvalidOperationException(Loc.S("FloorSeam.AbortView"));
            }
        }

        private void Prepare()
        {
            using (var t = new Transaction(_doc, Loc.S("FloorSeam.TxnIsolate")))
            {
                t.Start();
                if (_view.IsTemporaryHideIsolateActive()) _view.DisableTemporaryViewMode(TemporaryViewMode.TemporaryHideIsolate);
                _view.IsolateElementsTemporary(_batch.FloorIds);
                t.Commit();
            }
            UIDocument uidoc = _app.ActiveUIDocument;
            uidoc.Selection.SetElementIds(new List<ElementId>());
            FindUiView(uidoc, _view).ZoomAndCenterRectangle(_batch.Corner0, _batch.Corner1);
            uidoc.RefreshActiveView();
        }

        private void Post()
        {
            UIView ui = FindUiView(_app.ActiveUIDocument, _view);
            Rectangle rect = ui.GetWindowRectangle();
            IList<XYZ> c = ui.GetZoomCorners();
            XYZ right = _view.RightDirection, up = _view.UpDirection;
            double r0 = Math.Min(c[0].DotProduct(right), c[1].DotProduct(right)), r1 = Math.Max(c[0].DotProduct(right), c[1].DotProduct(right));
            double u0 = Math.Min(c[0].DotProduct(up), c[1].DotProduct(up)), u1 = Math.Max(c[0].DotProduct(up), c[1].DotProduct(up));

            var points = new List<ScreenInput.POINT>();
            foreach (ClickTarget t in _batch.Targets)
            {
                var p = new ScreenInput.POINT
                {
                    X = rect.Left + (int)Math.Round((t.Point.DotProduct(right) - r0) / (r1 - r0) * (rect.Right - rect.Left)),
                    Y = rect.Bottom - (int)Math.Round((t.Point.DotProduct(up) - u0) / (u1 - u0) * (rect.Bottom - rect.Top)),
                };
                if (p.X > rect.Left + 10 && p.X < rect.Right - 10 && p.Y > rect.Top + 10 && p.Y < rect.Bottom - 10) points.Add(p);
                else { _noReaction++; DiagLog.Write($"[Linework] 画面の外: {p.X},{p.Y}"); }
            }
            DiagLog.Write($"[Linework] {_clock.ElapsedMilliseconds}ms 床 {_batch.FloorIds.Count} 枚: ビュー {rect.Left},{rect.Top}-{rect.Right},{rect.Bottom} クリック {string.Join(" / ", points.Select(p => p.X + "," + p.Y))}");
            if (points.Count == 0) { _step = Step.Prepare; return; }

            _staleCombo = LineworkStyleCombo.Find() != null;
            _step = Step.Running;
            var area = new ScreenInput.RECT { Left = rect.Left, Top = rect.Top, Right = rect.Right, Bottom = rect.Bottom };
            _app.PostCommand(RevitCommandId.LookupPostableCommandId(PostableCommand.Linework));
            var thread = new Thread(() => Run(points, area)) { IsBackground = true, Name = "Tools28.Linework" };
            thread.SetApartmentState(ApartmentState.MTA);
            thread.Start();
        }

        /// <summary>別スレッド。Revit API は呼ばず、画面操作だけを行う。</summary>
        private void Run(List<ScreenInput.POINT> points, ScreenInput.RECT area)
        {
            try
            {
                // 前の回のリボンが残っている間に始めないよう、起動の処理が一段落するのを待つ
                Thread.Sleep(200);
                ScreenInput.WaitResponsive(_hwnd, 15000);
                if (_realMouse) ScreenInput.Activate(_hwnd);
                if (!SelectStyle(area.Top))
                {
                    // 自動で選べないときは手で選んでもらい、クリックだけを自動で行う
                    if (_abort == null && !ScreenInput.Ask(string.Format(Loc.S("FloorSeam.AskStyle"), _styleName), _title))
                        _abort = Loc.S("FloorSeam.AbortUser");
                    if (_abort != null) return;
                    Thread.Sleep(200);
                }
                DiagLog.Write($"[Linework] {_clock.ElapsedMilliseconds}ms 線種の準備完了");
                if (_realMouse) ClickWithMouse(points); else ClickInBackground(points, area);
            }
            catch (Exception ex)
            {
                DiagLog.Write("[Linework] 画面操作に失敗: " + ex);
                _abort = ex.Message;
            }
            finally { EndTool(); }
        }

        private void ClickInBackground(List<ScreenInput.POINT> points, ScreenInput.RECT area)
        {
            IntPtr view = ScreenInput.FindViewWindow(_hwnd, area);
            DiagLog.Write("[Linework] ビューのウィンドウ: " + ScreenInput.Describe(view));
            if (view == IntPtr.Zero) { SwitchToMouse(); return; }

            // ウィンドウの中での位置にしておけば、途中で Revit を動かされてもずれない
            List<ScreenInput.POINT> local = points.Select(p => ScreenInput.ToClient(view, p)).ToList();
            var size = ScreenInput.ClientSize(view);
            foreach (ScreenInput.POINT p in local)
            {
                while (ScreenInput.IsMinimized(_hwnd)) Thread.Sleep(200);
                if (_abort != null) return;
                if (ScreenInput.ClientSize(view) != size) { _abort = Loc.S("FloorSeam.AbortView"); return; }

                bool ok = false;
                for (int attempt = 0; attempt < 2 && !ok && _abort == null; attempt++)
                {
                    int before = _changes;
                    ScreenInput.PostClick(view, p, attempt == 0 ? 40 : 250);
                    ok = WaitChange(before, attempt == 0 ? 500 : 800);
                    if (ok) break;
                    ScreenInput.WaitResponsive(_hwnd, 15000);
                    ok = WaitChange(before, 100);
                }
                if (_abort != null && !ok) return;
                Count(ok, p);
                // 一度も反応が無いまま続くときは、この方式が効いていないとみなす
                if (_done == 0 && _noReaction >= Math.Min(3, _total)) { SwitchToMouse(); return; }
            }
        }

        private void SwitchToMouse()
        {
            DiagLog.Write("[Linework] 裏側でのクリックに反応がありません");
            if (ScreenInput.Ask(Loc.S("FloorSeam.AskMouse"), _title)) { _realMouse = true; _restart = true; }
            else _abort = Loc.S("FloorSeam.AbortUser");
        }

        private void ClickWithMouse(List<ScreenInput.POINT> points)
        {
            ScreenInput.Activate(_hwnd);
            Thread.Sleep(200);
            ScreenInput.POINT last = ScreenInput.Cursor;
            foreach (ScreenInput.POINT p in points)
            {
                ScreenInput.POINT now = ScreenInput.Cursor;
                if (_abort != null || Math.Abs(now.X - last.X) > 10 || Math.Abs(now.Y - last.Y) > 10)
                {
                    _abort = Loc.S("FloorSeam.AbortUser");
                    return;
                }
                ScreenInput.MoveTo(p);
                Thread.Sleep(30);
                if (!ScreenInput.IsRevitAt(p))
                {
                    _abort = Loc.S("FloorSeam.AbortCovered");
                    return;
                }
                int before = _changes;
                ScreenInput.Click(p);
                Count(WaitChange(before, 1500), p);
                last = p;
            }
        }

        private void Count(bool ok, ScreenInput.POINT p)
        {
            if (ok) _done++;
            else { _noReaction++; DiagLog.Write($"[Linework] 反応なし: {p.X},{p.Y}"); }
        }

        /// <summary>モデルが変わるのを待つ。待っている間に Esc が押されたら中止にする。</summary>
        private bool WaitChange(int before, int ms)
        {
            var t = System.Diagnostics.Stopwatch.StartNew();
            while (_changes == before && t.ElapsedMilliseconds < ms)
            {
                if (ScreenInput.EscapePressed) { _abort = Loc.S("FloorSeam.AbortUser"); break; }
                Thread.Sleep(10);
            }
            return _changes != before;
        }

        /// <summary>ツールを終え、Revit に処理が戻る（Idling が来る）のを確かめる。</summary>
        private void EndTool()
        {
            Escape();
            _resumed.Reset();
            _step = Step.Prepare;
            for (int i = 1; ; i++)
            {
                ScreenInput.Wake(_hwnd);
                if (_resumed.Wait(500)) return;
                if (i % 20 == 0)
                {
                    DiagLog.Write("[Linework] ツールが終わりません");
                    ScreenInput.Ask(Loc.S("FloorSeam.AskEsc"), _title);
                    if (i >= 60) return;
                }
                ScreenInput.WaitResponsive(_hwnd, 15000);
                if (_resumed.IsSet) return;
                Escape();
            }
        }

        private void Escape()
        {
            // 1回目で選びかけの操作、2回目でツール自体が終わる
            ScreenInput.PostEscape(_hwnd);
            ScreenInput.PostEscape(_hwnd);
            if (_realMouse) { Thread.Sleep(100); ScreenInput.PressEscape(); }
        }

        /// <summary>ラインワークの線種が出てくるのを待って選ぶ。</summary>
        private bool SelectStyle(int viewTop)
        {
            // 前の回の「線種」がまだ残っていたら、今回のものに置き換わるまで少し待つ
            if (_staleCombo) Thread.Sleep(500);

            string info = null, last = null;
            bool changed = false;
            var t = System.Diagnostics.Stopwatch.StartNew();
            while (t.ElapsedMilliseconds < 5000)
            {
                if (ScreenInput.EscapePressed) { _abort = Loc.S("FloorSeam.AbortUser"); return false; }
                var state = LineworkStyleCombo.State.NotFound;
                try
                {
                    _dispatcher.Invoke(new Action(() => state = LineworkStyleCombo.Select(_match, out info)));
                }
                catch (Exception ex) { info = ex.Message; }
                if (state == LineworkStyleCombo.State.Ready)
                {
                    if (changed) ScreenInput.WaitResponsive(_hwnd, 5000);
                    return true;
                }
                changed |= state == LineworkStyleCombo.State.Changed;
                last = $"{state} {info}";
                // 候補が読めない作りなら、待っても変わらない
                if (state == LineworkStyleCombo.State.NoMatch && t.ElapsedMilliseconds > 1000) break;
                Thread.Sleep(50);
            }
            DiagLog.Write("[Linework] 線種を直接選べません: " + last);

            // 予備: UI オートメーションなどで探す（遅い）
            var seen = new List<string>();
            try
            {
                if (ScreenInput.SelectInWin32Combo(_hwnd, _match, seen)
                    || ScreenInput.FindRibbonWindows(_hwnd, viewTop).Any(h => _ribbon.Select(h, viewTop, _match, seen)))
                    return true;
            }
            catch (Exception ex) { seen.Add("失敗: " + ex.Message); }
            DiagLog.Write("[Linework] 線種を自動で選べません。見つかった一覧:\n  " + string.Join("\n  ", seen.Distinct().Take(60)));
            return false;
        }

        private void Finish()
        {
            Stop();
            if (_doc.IsValidObject && _view.IsValidObject)
            {
                try
                {
                    if (_view.IsTemporaryHideIsolateActive())
                    {
                        using (var t = new Transaction(_doc, Loc.S("FloorSeam.TxnIsolate")))
                        {
                            t.Start();
                            _view.DisableTemporaryViewMode(TemporaryViewMode.TemporaryHideIsolate);
                            t.Commit();
                        }
                    }
                    if (_zoom0 != null && _zoom0.Count == 2)
                        FindUiView(_app.ActiveUIDocument, _view)?.ZoomAndCenterRectangle(_zoom0[0], _zoom0[1]);
                }
                catch (Exception ex)
                {
                    DiagLog.Write("[Linework] 表示を戻せません: " + ex);
                    _abort = (_abort == null ? "" : _abort + "\n") + Loc.S("FloorSeam.IsolateLeft");
                }
            }
            if (_realMouse) ScreenInput.MoveTo(_cursor0);

            DiagLog.Write($"[Linework] 終了 {_clock.ElapsedMilliseconds}ms: 成功 {_done} / 反応なし {_noReaction} / 全体 {_total} 中止='{_abort}'");
            string msg = string.Format(Loc.S(_doneKey), _done, _total);
            if (_noReaction > 0) msg += "\n" + string.Format(Loc.S("FloorSeam.NoReaction"), _noReaction);
            if (_abort != null) msg += "\n\n" + string.Format(Loc.S("FloorSeam.Aborted"), _abort);
            ScreenInput.Flash(_hwnd);
            TaskDialog.Show(_title, msg + _footer);
        }

        private void Stop()
        {
            _app.Idling -= OnIdling;
            _app.Application.DocumentChanged -= OnDocumentChanged;
            _active = null;
        }
    }
}
