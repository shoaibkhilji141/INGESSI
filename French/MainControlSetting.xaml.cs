using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using UserControl = System.Windows.Controls.UserControl;

namespace French
{
    public partial class MainControlSetting : UserControl
    {
        private SecondBorder _secondBorderControl;
        private SSI _ssiControl;
        private bool _isInitialized;
        private UIElement _currentContent;

        public MainControlSetting()
        {
            InitializeComponent();
            InitializeEventHandlers();
            InitializeControls(); // Initialize controls once in constructor
        }

        private void InitializeControls()
        {
            // Initialize both controls only once
            _secondBorderControl = new SecondBorder();
            _ssiControl = new SSI();
        }

        private void InitializeEventHandlers()
        {
            EtablissementToggle.Checked += ToggleButton_Checked;
            SSIToggle.Checked += ToggleButton_Checked;
            Loaded += MainControlSetting_Loaded;
        }

        private void MainControlSetting_Loaded(object sender, RoutedEventArgs e)
        {
            if (_isInitialized) return;

            Loaded -= MainControlSetting_Loaded;

            // ✅ Always load Etablissement content by default
            ShowEtablissementContent();

            _isInitialized = true;
        }

        private void ToggleButton_Checked(object sender, RoutedEventArgs e)
        {
            if (!IsLoaded || !_isInitialized) return;

            var clickedButton = sender as ToggleButton;

            // Ignore if the button is being unchecked
            if (clickedButton?.IsChecked != true) return;

            if (clickedButton == EtablissementToggle)
            {
                SSIToggle.IsChecked = false;
                ShowEtablissementContent();
            }
            else if (clickedButton == SSIToggle)
            {
                EtablissementToggle.IsChecked = false;
                ShowSSIContent();
            }
        }

        private void ShowEtablissementContent()
        {
            // Use the pre-initialized control
            UpdateContentPanel(_secondBorderControl);
        }

        private void ShowSSIContent()
        {
            // Use the pre-initialized control
            UpdateContentPanel(_ssiControl);
        }

        private void UpdateContentPanel(UIElement newContent)
        {
            // If we're already showing this content, do nothing
            if (_currentContent == newContent) return;

            ContentPanel.Children.Clear();

            if (newContent != null)
            {
                ContentPanel.Children.Add(newContent);
                _currentContent = newContent;
            }
            else
            {
                ContentPanel.Children.Add(new TextBlock
                {
                    Text = "Contenu non disponible",
                    HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                    VerticalAlignment = VerticalAlignment.Center
                });
                _currentContent = null;
            }
        }
    }
}