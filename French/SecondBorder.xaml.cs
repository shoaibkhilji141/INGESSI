using System;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Animation;
using UserControl = System.Windows.Controls.UserControl;
using Button = System.Windows.Controls.Button;
using Brushes = System.Windows.Media.Brushes;
using Color = System.Windows.Media.Color;

namespace French
{
    public partial class SecondBorder : UserControl
    {
        private int _currentTabIndex = 0;
        private Button[] _tabButtons;
        private ERP erpControl;
        private ERT ertControl;
        private IGH ighControl;
        private ICPE icpeControl;
        private Habitation habitationControl;

        public event EventHandler<int> TabChanged;

        public SecondBorder()
        {
            InitializeComponent();
            this.Loaded += OnSecondBorderLoaded;
        }

        private bool _isInitialized = false;

        private void OnSecondBorderLoaded(object sender, RoutedEventArgs e)
        {
            if (_isInitialized) return; // prevent reinitialization

            InitializeTabs();
            InitializeContentControls(); // only once

            EnableAllTabs();

            // Set the first tab as active
            UpdateActiveTab(0);
            UpdateContent(0);

            _isInitialized = true;
        }


        private void EnableAllTabs()
        {
            // Enable all tab buttons
            foreach (var btn in _tabButtons)
            {
                btn.IsEnabled = true;
            }
        }

        private void InitializeTabs()
        {
            _tabButtons = new Button[]
            {
                ERPButton,
                ERTButton,
                IGHButton,
                HabitationButton,
                ICPEButton
            };

            // Set initial state
            UpdateActiveTab(0);
        }

        private void InitializeContentControls()
        {
            // Initialize all content controls only once
            erpControl = new ERP();
            ertControl = new ERT();
            ighControl = new IGH();
            icpeControl = new ICPE();
            habitationControl = new Habitation();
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
                case 0: // ERP
                    ShowERPContent();
                    break;
                case 1: // ERT
                    ShowERTContent();
                    break;
                case 2: // IGH
                    ShowIGHContent();
                    break;
                case 3: // Habitation
                    ShowHabitationContent();
                    break;
                case 4: // ICPE
                    ShowICPEContent();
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

        private void ShowERPContent()
        {
            try
            {
                ContentPanel.Children.Clear();
                // Use the pre-initialized control
                ContentPanel.Children.Add(erpControl);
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

        private void ShowHabitationContent()
        {
            try
            {
                ContentPanel.Children.Clear();
                // Use the pre-initialized control
                ContentPanel.Children.Add(habitationControl);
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

        private void ShowICPEContent()
        {
            try
            {
                ContentPanel.Children.Clear();
                // Use the pre-initialized control
                ContentPanel.Children.Add(icpeControl);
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

        private void ShowIGHContent()
        {
            try
            {
                ContentPanel.Children.Clear();
                // Use the pre-initialized control
                ContentPanel.Children.Add(ighControl);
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

        private void ShowERTContent()
        {
            try
            {
                ContentPanel.Children.Clear();
                // Use the pre-initialized control
                ContentPanel.Children.Add(ertControl);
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