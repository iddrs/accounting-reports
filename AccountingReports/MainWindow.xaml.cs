using AccountingReports.Reports;
using Npgsql;
using QuestPDF.Infrastructure;
using System.Windows;
using System.Windows.Controls;

namespace AccountingReports
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();

            QuestPDF.Settings.License = LicenseType.Community;
            QuestPDF.Settings.EnableCaching = false;

            entryRemessa.Text = GetRemessa();
        }

        private string GetRemessa()
        {
            int ano = DateTime.Now.Year;
            int mes = DateTime.Now.Month;
            mes--;
            if(mes == 0)
            {
                mes = 12; ano--;
            }
            return $"{ano}{mes:00}";
        }

        private void btnGenerateReport_Click(object sender, RoutedEventArgs e)
        {
            if(!ValidateRemessa(entryRemessa.Text))
            {
                MessageBox.Show("O campo Remessa está inválido.\nInforme uma remessa no formato AAAAMM.", "Remessa inválida.", MessageBoxButton.OK, MessageBoxImage.Warning);
                entryRemessa.Focus();
                return;
            }

            var selectedReport = treeviewReportList.SelectedItem as TreeViewItem;
            if(selectedReport == null)
            {
                MessageBox.Show("Você não selecionou qual relatório gerar.\nSelecione um relatório da lista à esquerda.", "Nenhum relatório selecionado.", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            NpgsqlConnection? conn = GetDbConnection();
            if(conn == null)
            {
                return;
            }

            //MessageBox.Show($"Generating report for {selectedReport.Name}");
            btnGenerateReport.IsEnabled = false;
            Cursor = System.Windows.Input.Cursors.Wait;
            IReport rpt;
            switch (selectedReport.Name)
            {
                case "rptSiopeBalRec":
                    rpt = new Reports.Siope.BalRecReport(conn);
                    rpt.Generate(entryRemessa.Text);
                    rpt.Open();
                    break;
                case "rptSiopeRestosPagar":
                    rpt = new Reports.Siope.RestosPagarReport(conn);
                    rpt.Generate(entryRemessa.Text);
                    rpt.Open();
                    break;
                case "rptSiopeRendimentos":
                    rpt = new Reports.Siope.RendimentosReport(conn);
                    rpt.Generate(entryRemessa.Text);
                    rpt.Open();
                    break;
                case "rptSiopeFundeb7030":
                    rpt = new Reports.Siope.FundebReport(conn);
                    rpt.Generate(entryRemessa.Text);
                    rpt.Open();
                    break;
                case "rptPadRpMdeCancelados":
                    rpt = new Reports.Pad.CancelamentoRpMdeReport(conn);
                    rpt.Generate(entryRemessa.Text);
                    rpt.Open();
                    break;
                case "rptSiopsRateioConsorcios":
                    rpt = new Reports.Siops.RateioConsorciosReport(conn);
                    rpt.Generate(entryRemessa.Text);
                    rpt.Open();
                    break;
                case "rptSiopsInfoComplementarReceita":
                    rpt = new Reports.Siops.InfoComplemReceitaReport(conn);
                    rpt.Generate(entryRemessa.Text);
                    rpt.Open();
                    break;
                case "rptSiopsDespesaFonteRp":
                    rpt = new Reports.Siops.DespesaFonteRpReport(conn);
                    rpt.Generate(entryRemessa.Text);
                    rpt.Open();
                    break;
                case "rptSiopsBalRec":
                    rpt = new Reports.Siops.BalRecReport(conn);
                    rpt.Generate(entryRemessa.Text);
                    rpt.Open();
                    break;
                default:
                    MessageBox.Show($"O relatório '{selectedReport.Header}' não está implementado.", "Relatório não implementado.", MessageBoxButton.OK, MessageBoxImage.Information);
                    break;
            }

            btnGenerateReport.IsEnabled = true;
            Cursor = System.Windows.Input.Cursors.Arrow;
        }

        private bool ValidateRemessa(string remessa, int maxMes = 12)
        {
            if(remessa.Length != 6)
            {
                return false;
            }
            int mes = int.Parse(remessa.Substring(4, 2));
            if(mes < 1 || mes > maxMes)
            {
                return false;
            }

            return true;
        }

        private void treeviewReportList_SelectedItemChanged(object sender, RoutedPropertyChangedEventArgs<object> e)
        {
            var selectedReport = treeviewReportList.SelectedItem as TreeViewItem;
            if(selectedReport != null)
            {
                //MessageBox.Show($"Selected report for {selectedReport.Name}");
            }
        }

        private void btnConfig_Click(object sender, RoutedEventArgs e)
        {
            var wndConfig = new ConfigWindow();
            wndConfig.Owner = this;
            wndConfig.ShowDialog();
        }

        private NpgsqlConnection? GetDbConnection()
        {
            string connStr = $"Host={Properties.Settings.Default.DbHost};Username={Properties.Settings.Default.DbUser};Password={Properties.Settings.Default.DbPassword};Database={Properties.Settings.Default.DbName}";
            try
            {
                Npgsql.NpgsqlConnection conn = new(connStr);
                conn.Open();
                return conn;
            }catch(Exception ex)
            {
                MessageBox.Show($"Não foi possível criar a conexão com o banco de dados.\n{ex.Message}", "Erro de conexão.", MessageBoxButton.OK, MessageBoxImage.Error);
                return null;
            }
        }
    }
}