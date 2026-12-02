using System.Windows;

namespace kms_activate
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            // Must be admin
            if (!Util.IsAdmin())
            {
                MessageBox.Show("You have to perform this action as Admin!", "Privilege escalation required!", MessageBoxButton.OK, MessageBoxImage.Stop);
                Application.Current.Shutdown();
            }
            InitializeComponent();
            windows_option.IsChecked = true;
            ShowDebug.IsChecked = true;
        }

        private void Button_Click(object sender, RoutedEventArgs e)
        {
            // when to exit
            if (button.Content.ToString() == "Done! Click to exit")
            {
                Application.Current.Shutdown();
            }

            string host;
            string port;
            if (!Util.TryParseKmsServer(TextBox.Text, out host, out port))
            {
                MessageBox.Show("Enter a server name or host:port with a port between 1 and 65535.", "Invalid KMS server", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            // Disable all buttons
            button.Content = "Please wait...";
            button.IsEnabled = false;
            windows_option.IsEnabled = false;
            office_option.IsEnabled = false;
            ShowDebug.IsEnabled = false;

            // Try to activate
            Util.KMSActivate();
        }

        private void Windows_option_Checked(object sender, RoutedEventArgs e)
        {
            ActWin.WinEnv();
        }

        private void Office_option_Checked(object sender, RoutedEventArgs e)
        {
            ActOffice.OfficeEnv();
        }

        private void TextBox_TextChanged(object sender, System.Windows.Controls.TextChangedEventArgs e)
        {

        }

        private void CheckBox_Checked(object sender, RoutedEventArgs e)
        {

        }

        private void TextBox_TextChanged_1(object sender, System.Windows.Controls.TextChangedEventArgs e)
        {

        }
    }
}