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
    /// ラインワークツールを起動し、線種を選んで、エッジを順番に自動クリックする（試作）。
    /// ラインワークには API が無く、PostCommand で起動することしかできないため、残りは画面操作で行う。
    ///
    /// 流れ（1回分＝ClickBatch ごと）:
    ///   Idling: 対象の床だけを一時的に表示 → ズーム
    ///   Idling: 画面上の位置を計算 → ラインワークを起動 → 別スレッドを開始
    ///   別スレッド: 線種を選ぶ → クリック → Esc でツールを終える
    /// 床を1枚だけ表示するのは、同じ位置に重なる隣の床・壁などのエッジを間違えてクリックしないため。
    /// </summary>
    internal class LineworkClicker
    {
        private enum Step { Prepare, Post, Running, Finish }

        private static LineworkClicker _active;
        public static bool IsRunning => _active != null;

        private readonly UIApplication _app;
        private readonly Document _doc;
        private readonly ViewPlan _view;
        private readonly Queue<ClickBatch> _batches;
        private readonly string _title, _styleName, _doneKey, _footer;
        private readonly Func<string, bool> _match;
        private readonly IntPtr _hwnd;
        private readonly int _total;
        private readonly ScreenInput.POINT _cursor0;
        private readonly IList<XYZ> _zoom0;

        private volatile Step _step = Step.Prepare;
        private volatile string _abort;          // 中止した理由
        private volatile int _changes;           // モデルが変更された回数（クリックが効いたかの確認用）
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

        private static string Normalize(string s) => (s ?? "").Trim().Trim('<', '>', '＜', '＞').Trim().ToLowerInvariant();

        public static UIView FindUiView(UIDocument uidoc, View view) =>
            uidoc?.GetOpenUIViews().FirstOrDefault(v => v.ViewId == view.Id);

        private void OnDocumentChanged(object sender, DocumentChangedEventArgs e)
        {
            if (_step != Step.Running) return;
            _changes++;
            DiagLog.Write($"[Linework] 変更: {string.Join(", ", e.GetTransactionNames())} 対象={string.Join(",", e.GetModifiedElementIds().Take(5))}");
        }

        private void OnIdling(object sender, IdlingEventArgs e)
        {
            try
            {
                switch (_step)
                {
                    case Step.Prepare:
                        if (_abort != null || _batches.Count == 0) { _step = Step.Finish; e.SetRaiseWithoutDelay(); return; }
                        CheckView();
                        _batch = _batches.Dequeue();
                        Prepare();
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
                if (_step == Step.Prepare && ++_errors < 5) { Thread.Sleep(200); return; }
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
                _view.IsolateElementTemporary(_batch.FloorId);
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
            DiagLog.Write($"[Linework] 床 {_batch.FloorId}: ビュー {rect.Left},{rect.Top}-{rect.Right},{rect.Bottom} クリック {string.Join(" / ", points.Select(p => p.X + "," + p.Y))}");
            if (points.Count == 0) { _step = Step.Prepare; return; }

            _step = Step.Running;
            int viewTop = rect.Top;
            _app.PostCommand(RevitCommandId.LookupPostableCommandId(PostableCommand.Linework));
            var thread = new Thread(() => Run(points, viewTop)) { IsBackground = true, Name = "Tools28.Linework" };
            thread.SetApartmentState(ApartmentState.MTA);
            thread.Start();
        }

        /// <summary>別スレッド。Revit API は呼ばず、画面操作だけを行う。</summary>
        private void Run(List<ScreenInput.POINT> points, int viewTop)
        {
            try
            {
                Thread.Sleep(800);   // ラインワークのタブが出るのを待つ
                ScreenInput.Activate(_hwnd);
                if (!SelectStyle(viewTop))
                {
                    // 自動で選べないときは手で選んでもらい、クリックだけを自動で行う
                    if (!ScreenInput.Ask(string.Format(Loc.S("FloorSeam.AskStyle"), _styleName), _title))
                    {
                        _abort = Loc.S("FloorSeam.AbortUser");
                        return;
                    }
                    Thread.Sleep(300);
                }
                ScreenInput.Activate(_hwnd);
                Thread.Sleep(300);

                ScreenInput.POINT last = ScreenInput.Cursor;
                foreach (ScreenInput.POINT p in points)
                {
                    ScreenInput.POINT now = ScreenInput.Cursor;
                    if (ScreenInput.EscapePressed || Math.Abs(now.X - last.X) > 10 || Math.Abs(now.Y - last.Y) > 10)
                    {
                        _abort = Loc.S("FloorSeam.AbortUser");
                        return;
                    }
                    ScreenInput.MoveTo(p);
                    Thread.Sleep(50);
                    if (!ScreenInput.IsRevitAt(p))
                    {
                        _abort = Loc.S("FloorSeam.AbortCovered");
                        return;
                    }

                    int before = _changes;
                    ScreenInput.Click(p);
                    for (int i = 0; i < 20 && _changes == before; i++) Thread.Sleep(100);
                    if (_changes != before) _done++; else { _noReaction++; DiagLog.Write($"[Linework] 反応なし: {p.X},{p.Y}"); }
                    last = p;
                }
            }
            catch (Exception ex)
            {
                DiagLog.Write("[Linework] 画面操作に失敗: " + ex);
                _abort = ex.Message;
            }
            finally
            {
                ScreenInput.Activate(_hwnd);
                Thread.Sleep(100);
                ScreenInput.PressEscape();
                Thread.Sleep(200);
                ScreenInput.PressEscape();
                Thread.Sleep(400);
                _step = Step.Prepare;
                ScreenInput.Wake(_hwnd);
            }
        }

        private bool SelectStyle(int viewTop)
        {
            var seen = new List<string>();
            for (int i = 0; i < 3; i++)
            {
                seen.Clear();
                try
                {
                    if (ScreenInput.SelectInWin32Combo(_hwnd, _match, seen) || RibbonComboSelector.Select(_hwnd, viewTop, _match, seen))
                    {
                        DiagLog.Write("[Linework] 線種を選択: " + seen.LastOrDefault());
                        return true;
                    }
                }
                catch (Exception ex) { seen.Add("失敗: " + ex.Message); }
                Thread.Sleep(700);
            }
            DiagLog.Write("[Linework] 線種を自動で選べません。見つかった一覧:\n  " + string.Join("\n  ", seen));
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
            ScreenInput.MoveTo(_cursor0);

            DiagLog.Write($"[Linework] 終了: 成功 {_done} / 反応なし {_noReaction} / 全体 {_total} 中止='{_abort}'");
            string msg = string.Format(Loc.S(_doneKey), _done, _total);
            if (_noReaction > 0) msg += "\n" + string.Format(Loc.S("FloorSeam.NoReaction"), _noReaction);
            if (_abort != null) msg += "\n\n" + string.Format(Loc.S("FloorSeam.Aborted"), _abort);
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
