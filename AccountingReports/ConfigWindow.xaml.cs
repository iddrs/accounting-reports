using System.Windows;

namespace AccountingReports
{
    /// <summary>
    /// Lógica interna para ConfigWindow.xaml
    /// </summary>
    public partial class ConfigWindow : Window
    {
        public ConfigWindow()
        {
            InitializeComponent();

            entryDbHostConfig.Text = Properties.Settings.Default.DbHost;
            entryDbNameConfig.Text = Properties.Settings.Default.DbName;
            entryDbUserConfig.Text = Properties.Settings.Default.DbUser;
            entryDbPasswordConfig.Password = Properties.Settings.Default.DbPassword;
        }

        private void btnSaveConfig_Click(object sender, RoutedEventArgs e)
        {
            if(entryDbHostConfig.Text.Length > 0 &&
               entryDbNameConfig.Text.Length > 0 &&
               entryDbUserConfig.Text.Length > 0)
            {
                Properties.Settings.Default.DbHost = entryDbHostConfig.Text;
                Properties.Settings.Default.DbName = entryDbNameConfig.Text;
                Properties.Settings.Default.DbUser = entryDbUserConfig.Text;
                Properties.Settings.Default.DbPassword = entryDbPasswordConfig.Password;
                Properties.Settings.Default.Save();
                MessageBox.Show("Configurações salvas!", "Sucesso", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            else
            {
                MessageBox.Show("Preencha todos os campos de configuração.", "Configurações faltando.", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }
}
