using Microsoft.Office.Interop.Excel;
using ExcelRange = Microsoft.Office.Interop.Excel.Range;

namespace ExcelFlow.Excel
{
    public class InteropExcelFile : IDisposable
    {
        private Microsoft.Office.Interop.Excel.Application _excel;
        private Workbook _workbook;
        private readonly string _filePath;
        private readonly FileInfo _fileInfo;
        public string FileName => _fileInfo.Name;
        public string FilePath => _fileInfo.FullName;

        public InteropExcelFile(string filePath)
        {
            if (!File.Exists(filePath))
                throw new FileNotFoundException($"Plik Excel nie istnieje: {filePath}");
            _filePath = filePath;
            _fileInfo = new FileInfo(_filePath);
            _excel = new Microsoft.Office.Interop.Excel.Application
            {
                DisplayAlerts = false,
                Visible = false
            };
            try
            {
                _workbook = _excel.Workbooks.Open(
                    _filePath,
                    ReadOnly: false,
                    Editable: true
                );
            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                MessageBox.Show($"Błąd otwierania pliku: {ex.Message}\nHRESULT: {ex.HResult}\nPath: {_filePath}");
                throw;
            }
        }

        public Worksheet GetWorksheet(int index = 0, bool throwIfNotFound = true)
        {
            if (index < 0 || index >= _workbook.Worksheets.Count)
            {
                if (throwIfNotFound)
                    throw new Exception($"Arkusz o indeksie {index} nie został znaleziony w pliku '{FileName}'.");
                return null;
            }
            return (Worksheet)_workbook.Worksheets[index + 1];
        }

        public Worksheet GetWorksheet(string name, bool throwIfNotFound = true)
        {
            foreach (Worksheet ws in _workbook.Worksheets)
            {
                if (ws.Name == name)
                    return ws;
            }
            if (throwIfNotFound)
                throw new Exception($"Arkusz o nazwie '{name}' nie został znaleziony w pliku '{FileName}'.");
            return null;
        }

        public List<string> GetWorksheetNames(bool excludeHidden = true, List<string> excludedSheets = null)
        {
            excludedSheets ??= new List<string>();
            var result = new List<string>();
            foreach (Worksheet ws in _workbook.Worksheets)
            {
                if (excludedSheets.Contains(ws.Name))
                    continue;
                if (excludeHidden && ws.Visible != XlSheetVisibility.xlSheetVisible)
                    continue;
                result.Add(ws.Name);
            }
            return result;
        }

        public ExcelRange FindCellByText(Worksheet worksheet, string searchText)
        {
            if (worksheet == null) return null;
            ExcelRange usedRange = worksheet.UsedRange;
            foreach (ExcelRange cell in usedRange)
            {
                if ((cell.Value2 != null) && cell.Text == searchText)
                    return cell;
            }
            return null;
        }

        public ExcelRange GetColumnDataByHeader(Worksheet worksheet, ExcelRange cell)
        {
            if (worksheet == null || cell == null) return null;
            int col = cell.Column;
            ExcelRange usedRange = worksheet.UsedRange;
            int rowStart = usedRange.Row;
            int rowEnd = usedRange.Rows.Count + usedRange.Row - 1;
            return worksheet.Range[worksheet.Cells[rowStart, col], worksheet.Cells[rowEnd, col]];
        }

        public List<string> GetValuesFromRange(ExcelRange columnRange)
        {
            var values = new List<string>();
            if (columnRange == null) return values;
            foreach (ExcelRange cell in columnRange)
            {
                if (cell.Value2 != null && !string.IsNullOrEmpty(cell.Value2.ToString()))
                    values.Add(cell.Value2.ToString());
            }
            return values;
        }

        public void Save()
        {
            _workbook.Save();
        }

        public bool HasPivotTables(out string sheetName)
        {
            foreach (Worksheet ws in _workbook.Worksheets)
            {
                if (ws.PivotTables() is Microsoft.Office.Interop.Excel.PivotTables pivots && pivots.Count > 0)
                {
                    sheetName = ws.Name;
                    return true;
                }
            }
            sheetName = null;
            return false;
        }

        public void Dispose()
        {
            if (_workbook != null)
            {
                _workbook.Close(false);
                System.Runtime.InteropServices.Marshal.ReleaseComObject(_workbook);
                _workbook = null;
            }
            if (_excel != null)
            {
                _excel.Quit();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(_excel);
                _excel = null;
            }
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }
}