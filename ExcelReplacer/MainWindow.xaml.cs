using System.Windows;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Microsoft.Win32;

namespace ExcelReplacer;

/// <summary>
/// Interaction logic for MainWindow.xaml
/// </summary>
public partial class MainWindow : Window
{
    public MainWindow()
    {
        InitializeComponent();
    }

    private void ReplaceButton_Click(object sender, RoutedEventArgs e)
    {
        string oldValue = OldValueTextBox.Text;
        string newValue = NewValueTextBox.Text;
        if (newValue.Length == 0)
        {
            newValue = "";
        }

        if (string.IsNullOrWhiteSpace(oldValue))
        {
            MessageBox.Show("Введите искомое значение!", "Ошибка");
            return;
        }

        // Диалог выбора файла
        OpenFileDialog ofd = new OpenFileDialog();
        ofd.Filter = "Excel files (*.xlsx)|*.xlsx";
        if (ofd.ShowDialog() == true)
        {
            try
            {
                ReplaceInExcel(ofd.FileName, oldValue, newValue);
                StatusText.Text = "Готово! Все вхождения заменены.";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка: " + ex.Message);
            }
        }
    }

    private void ReplaceInExcel(string filePath, string oldValue, string newValue)
    {
        using (SpreadsheetDocument document = SpreadsheetDocument.Open(filePath, true))
        {
            var workbookPart = document.WorkbookPart;
            var sstPart = workbookPart.GetPartsOfType<SharedStringTablePart>().FirstOrDefault();
            if (sstPart == null)
            {
                sstPart = workbookPart.AddNewPart<SharedStringTablePart>();
                sstPart.SharedStringTable = new SharedStringTable();
            }

            var sst = sstPart.SharedStringTable;


            int? oldIndex = null;
            for (int i = 0; i < sst.ChildElements.Count; i++)
            {
                if (sst.ElementAt(i).InnerText == oldValue)
                {
                    oldIndex = i;
                    break;
                }
            }
            
            int newIndex;
            var newItem = sst.Elements<SharedStringItem>().FirstOrDefault(i => i.InnerText == newValue);
            if (newItem == null)
            {
                sst.AppendChild(new SharedStringItem(new Text(newValue)));
                sst.Save();
                newIndex = sst.ChildElements.Count - 1;
            }
            else
            {
                newIndex = sst.Elements<SharedStringItem>().ToList().FindIndex(i => i.InnerText == newValue);
            }

            foreach (var sheet in workbookPart.Workbook.Sheets.OfType<Sheet>())
            {
                WorksheetPart wsPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id);

                foreach (var cell in wsPart.Worksheet.Descendants<Cell>())
                {
                    if (cell.DataType != null && cell.DataType == CellValues.SharedString && oldIndex != null)
                    {
                        if (cell.CellValue.Text == oldIndex.ToString())
                        {
                            cell.CellValue = new CellValue(newIndex.ToString());
                        }
                    }
                    else
                    {
                        if (cell.CellValue != null && cell.CellValue.Text == oldValue)
                        {
                            cell.CellValue = new CellValue(newValue);
                            cell.DataType = CellValues.String;
                        }
                    }
                }
                wsPart.Worksheet.Save();
            }

            sst.Save();
        }
    }
}