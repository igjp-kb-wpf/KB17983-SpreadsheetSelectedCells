using Infragistics.Documents.Excel;
using System.Windows;
using System.Windows.Media;

namespace SpreadsheetSelectedCells
{
    /// <summary>
    /// MainWindow.xaml の相互作用ロジック
    /// </summary>
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
        }

        private void Button_Click(object sender, RoutedEventArgs e)
        {
            var activeWorksheet = xamSpreadsheet1.ActiveWorksheet;
            var activeSelection = xamSpreadsheet1.ActiveSelection;
            var activeRanges = activeSelection.CellRanges;
            var bgYellow = CellFill.CreateSolidFill(Colors.Yellow);

            foreach (var item in activeRanges)
            {
                var firstRow = item.FirstRow;
                var lastRow = item.LastRow;
                var firstColumn = item.FirstColumn;
                var lastColumn = item.LastColumn;

                for (var i = firstRow; i <= lastRow; i++)
                {
                    for (var j = firstColumn; j <= lastColumn; j++)
                    {
                        activeWorksheet.Rows[i].Cells[j].Value = "updated";
                        activeWorksheet.Rows[i].Cells[j].CellFormat.Fill = bgYellow;
                    }
                }
            }
        }
    }
}
