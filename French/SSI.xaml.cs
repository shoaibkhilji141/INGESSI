using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using DocumentFormat.OpenXml.Vml.Spreadsheet;
using UserControl = System.Windows.Controls.UserControl;
using Button= System.Windows.Controls.Button;
using Brushes= System.Windows.Media.Brushes;
using Color=System.Windows.Media.Color;

namespace French
{
    /// <summary>
    /// Interaction logic for SSI.xaml
    /// </summary>
    public partial class SSI : UserControl
    {
        private int _currentTabIndex = 0;
        private Button[] _tabButtons;
        private CategoryA categoryA;
        private CategoryB categoryB;
        private CategoryC categoryC;
        private CategoryE categoryE;
        private CategoryD categoryD;

        public event EventHandler<int> TabChanged;

        public SSI()
        {
            InitializeComponent();
            this.Loaded += OnSecondBorderLoaded;
        }

        private void OnSecondBorderLoaded(object sender, RoutedEventArgs e)
        {
            this.Loaded -= OnSecondBorderLoaded;
            InitializeTabs();
            InitializeContentControls(); // Initialize all controls once
            EnableAllTabs(); // Enable all tabs by default

            // Set initial state
            UpdateActiveTab(0);
            ShowCategoryAContent(); // Show CategoryA content by default
        }

        private void InitializeTabs()
        {
            _tabButtons = new Button[]
            {
                AButton,
                BButton,
                CButton,
                DButton,
                EButton
            };

            // Enable all tabs
            EnableAllTabs();
        }

        private void EnableAllTabs()
        {
            // Enable all tab buttons
            foreach (var btn in _tabButtons)
            {
                btn.IsEnabled = true;
            }
        }

        private void InitializeContentControls()
        {
            // Initialize all content controls only once
            categoryA = new CategoryA();
            categoryB = new CategoryB();
            categoryC = new CategoryC();
            categoryD = new CategoryD();
            categoryE = new CategoryE();
        }

        private void TabButton_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.Tag is string tagString)
            {
                if (int.TryParse(tagString, out int tabIndex))
                {
                    if (tabIndex != _currentTabIndex)
                    {
                        UpdateActiveTab(tabIndex);
                        TabChanged?.Invoke(this, tabIndex);
                        UpdateContent(tabIndex);
                    }
                }
            }
        }

        private void UpdateContent(int tabIndex)
        {
            // Clear existing content
            ContentPanel.Children.Clear();

            switch (tabIndex)
            {
                case 0: // Category A
                    ShowCategoryAContent();
                    break;
                case 1: // Category B
                    ShowCategoryBContent();
                    break;
                case 2: // Category C
                    ShowCategoryCContent();
                    break;
                case 3: // Category D
                    ShowCategoryDContent();
                    break;
                case 4: // Category E
                    ShowCategoryEContent();
                    break;
                default:
                    // For other tabs, you can show a message or empty content
                    ContentPanel.Children.Add(new TextBlock
                    {
                        Text = "Content not available",
                        HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                        VerticalAlignment = VerticalAlignment.Center
                    });
                    break;
            }
        }

        private void ShowCategoryAContent()
        {
            try
            {
                ContentPanel.Children.Clear();
                // Use the pre-initialized control
                ContentPanel.Children.Add(categoryA);
            }
            catch (Exception ex)
            {
                ContentPanel.Children.Clear();
                ContentPanel.Children.Add(new TextBlock
                {
                    Text = "Error loading content: " + ex.Message,
                    Foreground = Brushes.Red
                });
            }
        }

        private void ShowCategoryDContent()
        {
            try
            {
                ContentPanel.Children.Clear();
                // Use the pre-initialized control
                ContentPanel.Children.Add(categoryD);
            }
            catch (Exception ex)
            {
                ContentPanel.Children.Clear();
                ContentPanel.Children.Add(new TextBlock
                {
                    Text = "Error loading content: " + ex.Message,
                    Foreground = Brushes.Red
                });
            }
        }

        private void ShowCategoryEContent()
        {
            try
            {
                ContentPanel.Children.Clear();
                // Use the pre-initialized control
                ContentPanel.Children.Add(categoryE);
            }
            catch (Exception ex)
            {
                ContentPanel.Children.Clear();
                ContentPanel.Children.Add(new TextBlock
                {
                    Text = "Error loading content: " + ex.Message,
                    Foreground = Brushes.Red
                });
            }
        }

        private void ShowCategoryCContent()
        {
            try
            {
                ContentPanel.Children.Clear();
                // Use the pre-initialized control
                ContentPanel.Children.Add(categoryC);
            }
            catch (Exception ex)
            {
                ContentPanel.Children.Clear();
                ContentPanel.Children.Add(new TextBlock
                {
                    Text = "Error loading content: " + ex.Message,
                    Foreground = Brushes.Red
                });
            }
        }

        private void ShowCategoryBContent()
        {
            try
            {
                ContentPanel.Children.Clear();
                // Use the pre-initialized control
                ContentPanel.Children.Add(categoryB);
            }
            catch (Exception ex)
            {
                ContentPanel.Children.Clear();
                ContentPanel.Children.Add(new TextBlock
                {
                    Text = "Error loading content: " + ex.Message,
                    Foreground = Brushes.Red
                });
            }
        }

        private void UpdateActiveTab(int newTabIndex)
        {
            if (newTabIndex < 0 || newTabIndex >= _tabButtons.Length)
                return;

            // Update button styles
            for (int i = 0; i < _tabButtons.Length; i++)
            {
                if (i == newTabIndex)
                {
                    _tabButtons[i].Foreground = new SolidColorBrush(Color.FromRgb(229, 62, 62)); // Red color
                }
                else
                {
                    _tabButtons[i].Foreground = new SolidColorBrush(Color.FromRgb(74, 85, 104)); // Gray color
                }
            }

            // Animate indicator to new position
            AnimateIndicator(newTabIndex);
            _currentTabIndex = newTabIndex;
        }

        private void AnimateIndicator(int tabIndex)
        {
            if (tabIndex < 0 || tabIndex >= _tabButtons.Length)
                return;

            // Wait until the control has proper dimensions
            if (_tabButtons[0].ActualWidth <= 0)
            {
                Dispatcher.BeginInvoke(new Action(() => AnimateIndicator(tabIndex)),
                    System.Windows.Threading.DispatcherPriority.Loaded);
                return;
            }

            double buttonWidth = _tabButtons[0].ActualWidth;
            double newX = tabIndex * buttonWidth;

            var animation = new DoubleAnimation
            {
                To = newX,
                Duration = TimeSpan.FromMilliseconds(300),
                EasingFunction = new QuadraticEase { EasingMode = EasingMode.EaseOut }
            };

            IndicatorTransform.BeginAnimation(TranslateTransform.XProperty, animation);
        }

        public void SetActiveTab(int tabIndex)
        {
            UpdateActiveTab(tabIndex);
            UpdateContent(tabIndex);
        }

        public int ActiveTabIndex => _currentTabIndex;
    }
}