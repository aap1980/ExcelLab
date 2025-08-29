using ExcelFlow.Excel;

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
                excelFile = new InteropExcelFile(tbFilePath.Text);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error while loading file: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btFilePathChange_Click(object sender, EventArgs e)
        {

        }
    }
}
