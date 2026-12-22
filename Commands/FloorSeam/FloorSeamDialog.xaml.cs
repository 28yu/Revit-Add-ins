using System.Windows;
using Tools28.Localization;

namespace Tools28.Commands.FloorSeam
{
    public enum FloorSeamMode { Join, Hide }

    /// <summary>「床の一斉結合」と「床の境目消し」で共用する設定画面。</summary>
    public partial class FloorSeamDialog : Window
    {
        public bool UseSelection => rbSelection.IsChecked == true;
        public bool IncludeStep => chkStep.IsChecked == true;
        public bool AnyMaterial => chkMaterial.IsChecked == true;
        /// <summary>「元に戻す」側のボタンが押された。</summary>
        public bool IsUndo { get; private set; }

        public FloorSeamDialog(FloorSeamMode mode, int selectedCount)
        {
            InitializeComponent();

            bool join = mode == FloorSeamMode.Join;
            Title = Loc.S(join ? "FloorJoin.Title" : "FloorSeam.Title");
            grpScope.Header = Loc.S("FloorSeam.Scope");
            rbView.Content = Loc.S("FloorSeam.ScopeView");
            rbSelection.Content = selectedCount > 0
                ? string.Format(Loc.S("FloorSeam.ScopeSelection"), selectedCount)
                : Loc.S("FloorSeam.ScopePick");
            grpOption.Header = Loc.S("FloorSeam.Options");
            chkStep.Content = Loc.S("FloorSeam.IncludeStep");
            chkStep.Visibility = join ? Visibility.Collapsed : Visibility.Visible;
            chkMaterial.Content = Loc.S(join ? "FloorJoin.AnyMaterial" : "FloorSeam.AnyMaterial");
            txtNote.Text = Loc.S(join ? "FloorJoin.Note" : "FloorSeam.Note");
            btnRun.Content = Loc.S(join ? "FloorJoin.Run" : "FloorSeam.Run");
            btnUndo.Content = Loc.S(join ? "FloorJoin.Undo" : "FloorSeam.Undo");
            btnCancel.Content = Loc.S("Common.Cancel");

            // すでに床を選んでいれば、その床を対象にするのが自然
            rbSelection.IsChecked = selectedCount > 0;
            rbView.IsChecked = selectedCount == 0;
        }

        private void BtnRun_Click(object sender, RoutedEventArgs e) => DialogResult = true;

        private void BtnUndo_Click(object sender, RoutedEventArgs e)
        {
            IsUndo = true;
            DialogResult = true;
        }
    }
}
