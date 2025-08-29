using ExcelFlow.Excel;
using ExcelRange = Microsoft.Office.Interop.Excel.Range;

namespace ExcelLab
{
    public partial class ExcelLab : Form
    {
        private InteropExcelFile excelFile;

        public ExcelLab()
        {
            InitializeComponent();
        }

        private void btFilePathRead_Click(object sender, EventArgs e)
        {
            try
            {
                excelFile?.Dispose();
                excelFile = new InteropExcelFile(tbFilePath.Text);
                MessageBox.Show("File has been loaded successfully.", "Information", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error while loading file: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btFilePathChange_Click(object sender, EventArgs e)
        {
            try
            {
                var worksheet = excelFile.GetWorksheet("Sieradz");
                var range = worksheet.Range["B2:B16"];

                object[,] values = range.Value2 as object[,];

                for (int i = 1; i <= range.Rows.Count; i++)
                {
                    range.Cells[i, 1].Value2 = "Nowa wartoœæ";
                }

                excelFile.Save();
                excelFile?.Dispose();

                MessageBox.Show("Cells have been updated and file saved.", "Information", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error while updating cells: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ExcelLab_FormClosing(object sender, FormClosingEventArgs e)
        {
            excelFile?.Dispose();
        }
    }
}
