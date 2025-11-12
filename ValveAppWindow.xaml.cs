#nullable enable
using System;
using System.Linq;
using System.Windows;
using Aucotec.EngineeringBase.Client.Runtime;
// Alias EB Application so it doesn’t collide with WPF Application
using EbApp = Aucotec.EngineeringBase.Client.Runtime.Application;

namespace JJ_Lurgi_Piping_EB
{
    public partial class ValveAppWindow : Window
    {
        private readonly EbApp _app;

        public ValveAppWindow(EbApp app)
        {
            _app = app ?? throw new ArgumentNullException(nameof(app));
            InitializeComponent();
        }

        private void btnAsme_Click(object sender, RoutedEventArgs e)
        {
            Run(ValveApplicationServiceEb.GenerationMode.AsmeOnly);
        }

        private void btnDin_Click(object sender, RoutedEventArgs e)
        {
            Run(ValveApplicationServiceEb.GenerationMode.DinOnly);
        }

        private void btnAll_Click(object sender, RoutedEventArgs e)
        {
            Run(ValveApplicationServiceEb.GenerationMode.All);
        }

        private void btnBack_Click(object sender, RoutedEventArgs e)
        {
            // Close back to your StartWindow/MainWindow owner
            DialogResult = false;
            Close();
        }

        private void btnQuit_Click(object sender, RoutedEventArgs e)
        {
            // Quit the whole Assistant if desired:
            System.Windows.Application.Current?.Shutdown();
        }

        private void Run(ValveApplicationServiceEb.GenerationMode mode)
        {
            try
            {
                // Reuse Module 2 discovery for pipe class list
                var all = PipeClassServiceEb.FetchAllPipeClassesFromEb(_app);
                var groups = PipeClassServiceEb.GroupByRating(all);

                var msg = ValveApplicationServiceEb.Generate(_app, mode, groups);
                MessageBox.Show(this, msg, "Valve Application Summary", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Valve Application Summary — Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }
}
#nullable disable
