using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Microsoft.Win32;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System.Drawing;
using French;
using System.Diagnostics;
using Application = System.Windows.Application;
using UserControl = System.Windows.Controls.UserControl;
using MessageBox = System.Windows.MessageBox;
using ComboBox = System.Windows.Controls.ComboBox;
using CheckBox = System.Windows.Controls.CheckBox;
using TextBox = System.Windows.Controls.TextBox;
using Button = System.Windows.Controls.Button;
using Orientation = System.Windows.Controls.Orientation;
using OpenFileDialog = System.Windows.Forms.OpenFileDialog;
using Cursors= System.Windows.Input.Cursors;

namespace French
{
    public partial class TC : UserControl
    {
        bool isLoading = false;
        private bool _justClearedUI = false;
        bool isUpdatingUI = false;

        bool _isProcessingNextClick = false;  // Add this
        bool _isProcessingBackClick = false;  // 
        DateTime _lastNextClick = DateTime.MinValue;
        DateTime _lastBackClick = DateTime.MinValue;
        private const string CONFIG_SHARED_FILE_NAME = "CCF_details.txt";
        private const string ZF_PRESETS_FILE = "ZF.txt";
        private const string ZC_PRESETS_FILE = "ZC.txt";
        private const string ZA_PRESETS_FILE = "ZA.txt";

        private List<ZFPreset> zfPresets = new List<ZFPreset>();
        private List<ZCPreset> zcPresets = new List<ZCPreset>();
        private List<ZAPreset> zaPresets = new List<ZAPreset>();
        private const string CONFIG_FILE_NAME = "CCF_details.txt";
        private const string EXCEL_FILE_NAME = "TCExcel.xlsx";

        private Dictionary<int, ZoneData> zoneDataCache = new Dictionary<int, ZoneData>();

        // NEW: Index-specific data structures
        private Dictionary<string, Dictionary<int, ZoneData>> indexDataCache = new Dictionary<string, Dictionary<int, ZoneData>>();

        private int currentNumber = 1;
        // currentIndex remains defined 
        // currentZoneType is removed as a driver for navigation, but we'll keep it as a default for new entries
        private string currentZoneType = "ZDA"; 
        private string currentIndex = "Indice A"; 
        // Add event for zone data changes
        public event EventHandler<ZoneDataChangedEventArgs> ZoneDataChanged;

        // Class for event arguments
        public class ZoneDataChangedEventArgs : EventArgs
        {
            public ZoneData ZoneData { get; set; }
            public string ZoneType { get; set; }
            public int ZoneNumber { get; set; }
        }

        public TC()
        {
            InitializeComponent();

            // Initialize index-specific structures
            InitializeIndexData();

            // Load current index data cache
            zoneDataCache = indexDataCache[currentIndex];

            LoadZFPresets(); // Load presets on startup
            LoadZCPresets();
            LoadZAPresets();
            LoadFormDataFromFile();
            WireUpEvents();
            
            // Wire up NZFComboBox selection changed event
             if (NZFComboBox != null) 
            {
                NZFComboBox.SelectionChanged += (s, e) => 
                { 
                    if (!isLoading) 
                    { 
                        ApplyZFPreset(); 
                        SaveCurrentZoneData(); 
                        NotifyZoneDataChanged(); 
                    } 
                };
            }

            UpdateUI();
        }

        private void InitializeIndexData()
        {
            indexDataCache = new Dictionary<string, Dictionary<int, ZoneData>>();

            // Initialize for all indices
            string[] indices = { "Indice A", "Indice B", "Indice C", "Indice D", "Indice E" };

            foreach (var index in indices)
            {
                indexDataCache[index] = new Dictionary<int, ZoneData>();
            }
        }

        private void WireUpEvents()
        {
            // Print button
            if (PrintButton != null)
            {
                PrintButton.Click -= PrintButton_Click; // Remove existing first
                PrintButton.Click += PrintButton_Click;
            }

            // Navigation buttons
            if (NextButton != null)
            {
                NextButton.Click -= NextButton_Click; // Remove existing first
                NextButton.Click += NextButton_Click;
            }

            if (BackButton != null)
            {
                BackButton.Click -= BackButton_Click; // Remove existing first
                BackButton.Click += BackButton_Click;
            }

            // Zone type textbox auto-save
            if (ZoneTypeTextBox != null)
            {
                ZoneTypeTextBox.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            }

            // Index combobox
            if (_indexComboBox != null)
            {
                _indexComboBox.SelectionChanged -= _indexComboBox_SelectionChanged;
                _indexComboBox.SelectionChanged += _indexComboBox_SelectionChanged;
            }

            // Register button
            if (RegisterButton != null)
            {
                RegisterButton.Click -= RegisterButton_Click;
                RegisterButton.Click += RegisterButton_Click;
            }

            //// Wire up auto-save events
            WireUpAutoSaveEvents();
        }



        private void WireUpTextBoxGroupForAutoSave(TextBox[] textBoxes)
        {
            foreach (var tb in textBoxes)
            {
                if (tb != null)
                    tb.TextChanged += (s, e) => SaveCurrentZoneData();
            }
        }

        private void WireUpCheckBoxForAutoSave(CheckBox checkBox)
        {
            if (checkBox != null)
                checkBox.Checked += (s, e) => SaveCurrentZoneData();
        }

        private void NextButton_Click(object sender, RoutedEventArgs e)
        {
            // Debounce: ignore clicks within 300ms
            var now = DateTime.Now;
            if ((now - _lastNextClick).TotalMilliseconds < 300)
            {
                Debug.WriteLine($"Ignoring rapid Next click within 300ms");
                return;
            }
            _lastNextClick = now;

            // Add timestamp to detect double-firing
            var timestamp = now.ToString("HH:mm:ss.fff");
            Debug.WriteLine($"[{timestamp}] === NEXT BUTTON CLICKED ===");

            // Check if we're already processing a click
            if (_isProcessingNextClick)
            {
                Debug.WriteLine($"[{timestamp}] Already processing a click - ignoring duplicate");
                return;
            }

            _isProcessingNextClick = true;
            try
            {
                SaveCurrentZoneData();  // Save the current zone first

                int maxZones = GetMaxZonesTotal();
                Debug.WriteLine($"Max zones total: {maxZones}");

                if (currentNumber < maxZones)
                {
                    currentNumber++;
                    Debug.WriteLine($"Updated: currentNumber = {currentNumber}");
                }
                else
                {
                    MessageBox.Show($"Maximum des zones atteint ({maxZones})",
                                  "Limite Atteinte",
                                  MessageBoxButton.OK,
                                  MessageBoxImage.Information);
                    return;
                }

                UpdateUI();

                // NOW notify about the change - after everything is updated!
                NotifyZoneDataChanged(); 

                Debug.WriteLine($"[{timestamp}] === NEXT BUTTON COMPLETE ===");
            }
            finally
            {
                _isProcessingNextClick = false;
            }
        }
        private void WireUpAutoSaveEvents()
        {
            // Main zone info - modify to trigger change events
            ZoneLabelTextBox.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            NZFTextBox.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            ZFLabelTextBox.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            NZCTextBox.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            ZCLabelTextBox.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            NZATextBox.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            ZALabelTextBox.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };

            // UCMC Validation
            UCMCTextBox.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            UCMCCompartimentageTextBox.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            UCMCEvacuationTextBox.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };

            // ComboBoxes
            if (NZFComboBox != null) 
            {
                NZFComboBox.SelectionChanged += (s, e) => 
                { 
                    if (!isLoading) 
                    { 
                        ApplyZFPreset(); 
                        SaveCurrentZoneData(); 
                        NotifyZoneDataChanged(); 
                    } 
                };
            }
            if (NZCComboBox != null) 
            {
                NZCComboBox.SelectionChanged += (s, e) => 
                { 
                    if (!isLoading) 
                    { 
                        ApplyZCPreset(); 
                        SaveCurrentZoneData(); 
                        NotifyZoneDataChanged(); 
                    } 
                };
            }
            if (NZAComboBox != null) 
            {
                NZAComboBox.SelectionChanged += (s, e) => 
                { 
                    if (!isLoading) 
                    { 
                        ApplyZAPreset(); 
                        SaveCurrentZoneData(); 
                        NotifyZoneDataChanged(); 
                    } 
                };
            }

            // Désenfumage textboxes
            WireUpTextBoxGroupForAutoSaveWithNotify(new[] { VHTextBox1, VHTextBox2, VHTextBox3, VHTextBox4, VHTextBox5 });
            WireUpTextBoxGroupForAutoSaveWithNotify(new[] { VBTextBox1, VBTextBox2, VBTextBox3, VBTextBox4, VBTextBox5 });
            WireUpTextBoxGroupForAutoSaveWithNotify(new[] { OUVVBTextBox1, OUVVBTextBox2, OUVVBTextBox3, OUVVBTextBox4, OUVVBTextBox5 });
            WireUpTextBoxGroupForAutoSaveWithNotify(new[] { DACTextBox1, DACTextBox2, DACTextBox3, DACTextBox4, DACTextBox5 });
            WireUpTextBoxGroupForAutoSaveWithNotify(new[] { CoffretRelayageTextBox1, CoffretRelayageTextBox2, CoffretRelayageTextBox3, CoffretRelayageTextBox4, CoffretRelayageTextBox5 });
            WireUpTextBoxGroupForAutoSaveWithNotify(new[] { ArretCTA2TextBox1, ArretCTA2TextBox2, ArretCTA2TextBox3, ArretCTA2TextBox4, ArretCTA2TextBox5 });

            // Compartimentage textboxes
            WireUpTextBoxGroupForAutoSaveWithNotify(new[] { PCFTextBox1, PCFTextBox2, PCFTextBox3, PCFTextBox4, PCFTextBox5 });
            WireUpTextBoxGroupForAutoSaveWithNotify(new[] { PCFDASTextBox1, PCFDASTextBox2, PCFDASTextBox3, PCFDASTextBox4, PCFDASTextBox5 });
            WireUpTextBoxGroupForAutoSaveWithNotify(new[] { CCFTextBox1, CCFTextBox2, CCFTextBox3, CCFTextBox4, CCFTextBox5 });
            WireUpTextBoxGroupForAutoSaveWithNotify(new[] { NonStopAscTextBox1, NonStopAscTextBox2, NonStopAscTextBox3, NonStopAscTextBox4, NonStopAscTextBox5 });
            WireUpTextBoxGroupForAutoSaveWithNotify(new[] { ArretCTATextBox1, ArretCTATextBox2, ArretCTATextBox3, ArretCTATextBox4, ArretCTATextBox5 });

            // Evacuation textboxes
            WireUpTextBoxGroupForAutoSaveWithNotify(new[] { DevedeSecTextBox1, DevedeSecTextBox2, DevedeSecTextBox3, DevedeSecTextBox4, DevedeSecTextBox5 });
            if (RemiseEnLumiereTextBox1 != null) RemiseEnLumiereTextBox1.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            if (RemiseEnLumiereTextBox2 != null) RemiseEnLumiereTextBox2.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            if (RemiseEnLumiereTextBox3 != null) RemiseEnLumiereTextBox3.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };

            // Checkboxes
            WireUpCheckBoxForAutoSaveWithNotify(VHCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(VBCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(OUVVBCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(OUVVHCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(DACCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(CoffretRelayageCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(ArretCTACheckBox1);
            WireUpCheckBoxForAutoSaveWithNotify(PCFCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(PCFDASCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(CCFCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(NonStopAscCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(ArretCTACheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(AlarmeGeneraleCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(AlarmeGeneraleSelectiveCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(DevedeSecCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(EclairageSecuriteCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(RemiseEnLumiereCheckBox);
            WireUpCheckBoxForAutoSaveWithNotify(RemiseEnLumiereCheckBox1);
            WireUpCheckBoxForAutoSaveWithNotify(RemiseEnLumiereCheckBox2);
        }

        private void WireUpTextBoxGroupForAutoSaveWithNotify(TextBox[] textBoxes)
        {
            foreach (var tb in textBoxes)
            {
                if (tb != null)
                    tb.TextChanged += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            }
        }

        private void WireUpCheckBoxForAutoSaveWithNotify(CheckBox checkBox)
        {
            if (checkBox != null)
            {
                checkBox.Checked += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
                checkBox.Unchecked += (s, e) => { if (!isLoading) { SaveCurrentZoneData(); NotifyZoneDataChanged(); } };
            }
        }
        // Add method to notify about zone data changes
        private void NotifyZoneDataChanged()
        {
            try
            {
                if (isLoading) return;

                Debug.WriteLine($"NotifyZoneDataChanged called for global zone: {currentNumber}");
                var currentData = CollectCurrentZoneData();
                ZoneDataChanged?.Invoke(this, new ZoneDataChangedEventArgs
                {
                    ZoneData = currentData,
                    ZoneType = currentZoneType,
                    ZoneNumber = currentNumber
                });

                Debug.WriteLine($"Zone data change notified");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error notifying zone data change: {ex.Message}");
            }
        }
        private void BackButton_Click(object sender, RoutedEventArgs e)
        {
            SaveCurrentZoneData();

            if (currentNumber > 1)
            {
                currentNumber--;
            }

            UpdateUI();

            // Notify AFTER updating
            NotifyZoneDataChanged(); 
        }
        private void RegisterButton_Click(object sender, RoutedEventArgs e)
        {
            // MainWindow ka reference lo
            MainWindow main = Application.Current.MainWindow as MainWindow;

            if (main != null)
            {
                main.OpenInformationTab();
            }
        }

        private void UpdateUI()
        {
            if (isUpdatingUI) return;
            // Aggressive null check for all Critical UI elements
            if (NumberTextBlock == null || BackButton == null || NextButton == null || 
                ZDATextBox == null || ZDMTextBox == null || ZoneTypeTextBox == null ||
                DatePicker2 == null) 
                return;

            isUpdatingUI = true;
            try
            {
                Debug.WriteLine($"=== UpdateUI called ===");
                Debug.WriteLine($"global currentNumber: {currentNumber}");

                // Update the text block
                NumberTextBlock.Text = $"n°{currentNumber}";

                BackButton.IsEnabled = currentNumber > 1;

                int maxZones = GetMaxZonesTotal();
                NextButton.IsEnabled = currentNumber < maxZones;

                if (zoneDataCache == null)
                    zoneDataCache = new Dictionary<int, ZoneData>();

                // Check if we're switching to a new zone number for the first time
                bool isNewZoneEntry = !zoneDataCache.ContainsKey(currentNumber);

                Debug.WriteLine($"isNewZoneEntry: {isNewZoneEntry}");

                if (isNewZoneEntry)
                {
                    // Show empty form for new zone 
                    Debug.WriteLine("Clearing UI for new zone number");
                    ClearZoneUI();
                    
                    // Determine default type based on current summary values
                    int zdaCount = int.TryParse(ZDATextBox.Text, out int zda) ? zda : 0;
                    ZoneTypeTextBox.Text = currentNumber <= zdaCount ? "ZDA" : "ZDM";
                    
                    if (DatePicker2 != null)
                        DatePicker2.SelectedDate = DateTime.Now;

                    // Reset the flag after clearing (if using _justClearedUI approach)
                    if (_justClearedUI)
                    {
                        ResetJustClearedFlag();
                    }
                }
                else
                {
                    // Load existing data
                    Debug.WriteLine("Loading cached data");
                    LoadZoneData(currentNumber);
                }

                Debug.WriteLine($"=== UpdateUI complete ===");
            }
            finally
            {
                isUpdatingUI = false;
            }
        }


        private int GetMaxZonesTotal()
        {
            int zda = int.TryParse(ZDATextBox.Text, out int z1) ? z1 : 0;
            int zdm = int.TryParse(ZDMTextBox.Text, out int z2) ? z2 : 0;
            return zda + zdm;
        }

        private void SaveCurrentZoneData()
        {
            try
            {
                if (isLoading || _justClearedUI)
                {
                    Debug.WriteLine($"SaveCurrentZoneData skipped: isLoading={isLoading}, _justClearedUI={_justClearedUI}");
                    return;
                }

                Debug.WriteLine($"SaveCurrentZoneData called for global zone: {currentNumber}");
                var data = CollectCurrentZoneData();
                SaveZoneDataToCache(currentNumber, data);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving zone data: {ex.Message}");
            }
        }
        private async void ResetJustClearedFlag()
        {
            // Wait a moment to allow UI to settle
            await System.Threading.Tasks.Task.Delay(100);
            _justClearedUI = false;
            Debug.WriteLine("Reset _justClearedUI flag");
        }


        private ZoneData CollectCurrentZoneData()
        {
            return new ZoneData
            {
                ZoneType = ZoneTypeTextBox?.Text ?? "ZDA",
                ZoneNumber = currentNumber,
                ZoneLabel = ZoneLabelTextBox?.Text ?? "",

                // Désenfumage
                NZF = NZFTextBox?.Text ?? "",
                ZFLabel = ZFLabelTextBox?.Text ?? "",
                VHValues = CombineTextBoxValues(new[] { VHTextBox1, VHTextBox2, VHTextBox3, VHTextBox4, VHTextBox5 }),
                VBValues = CombineTextBoxValues(new[] { VBTextBox1, VBTextBox2, VBTextBox3, VBTextBox4, VBTextBox5 }),
                OUVVBValues = CombineTextBoxValues(new[] { OUVVBTextBox1, OUVVBTextBox2, OUVVBTextBox3, OUVVBTextBox4, OUVVBTextBox5 }),
                DACValues = CombineTextBoxValues(new[] { DACTextBox1, DACTextBox2, DACTextBox3, DACTextBox4, DACTextBox5 }),
                CoffretRelayageValues = CombineTextBoxValues(new[] { CoffretRelayageTextBox1, CoffretRelayageTextBox2, CoffretRelayageTextBox3, CoffretRelayageTextBox4, CoffretRelayageTextBox5 }),
                ArretCTA2Values = CombineTextBoxValues(new[] { ArretCTA2TextBox1, ArretCTA2TextBox2, ArretCTA2TextBox3, ArretCTA2TextBox4, ArretCTA2TextBox5 }),
                UCMC = UCMCTextBox?.Text ?? "",
                NZFComboValue = NZFComboBox?.Text ?? "",

                // Compartimentage
                NZC = NZCTextBox?.Text ?? "",
                ZCLabel = ZCLabelTextBox?.Text ?? "",
                PCFValues = CombineTextBoxValues(new[] { PCFTextBox1, PCFTextBox2, PCFTextBox3, PCFTextBox4, PCFTextBox5 }),
                PCFDASValues = CombineTextBoxValues(new[] { PCFDASTextBox1, PCFDASTextBox2, PCFDASTextBox3, PCFDASTextBox4, PCFDASTextBox5 }),
                CCFValues = CombineTextBoxValues(new[] { CCFTextBox1, CCFTextBox2, CCFTextBox3, CCFTextBox4, CCFTextBox5 }),
                NonStopAscValues = CombineTextBoxValues(new[] { NonStopAscTextBox1, NonStopAscTextBox2, NonStopAscTextBox3, NonStopAscTextBox4, NonStopAscTextBox5 }),
                ArretCTAValues = CombineTextBoxValues(new[] { ArretCTATextBox1, ArretCTATextBox2, ArretCTATextBox3, ArretCTATextBox4, ArretCTATextBox5 }),
                UCMCCompartimentage = UCMCCompartimentageTextBox?.Text ?? "",
                NZCComboValue = NZCComboBox?.Text ?? "",

                // Evacuation
                NZA = NZATextBox?.Text ?? "",
                ZALabel = ZALabelTextBox?.Text ?? "",
                DevedeSecValues = CombineTextBoxValues(new[] { DevedeSecTextBox1, DevedeSecTextBox2, DevedeSecTextBox3, DevedeSecTextBox4, DevedeSecTextBox5 }),
                RemiseEnLumiereValues = $"{RemiseEnLumiereTextBox1?.Text ?? ""};{RemiseEnLumiereTextBox2?.Text ?? ""};{RemiseEnLumiereTextBox3?.Text ?? ""}",
                UCMCEvacuation = UCMCEvacuationTextBox?.Text ?? "",
                NZAComboValue = NZAComboBox?.Text ?? "",

                // Checkbox states
                IsVHChecked = VHCheckBox?.IsChecked ?? false,
                IsVBChecked = VBCheckBox?.IsChecked ?? false,
                IsOUVVBChecked = OUVVBCheckBox?.IsChecked ?? false,
                IsOUVVHChecked = OUVVHCheckBox?.IsChecked ?? false,
                IsDACChecked = DACCheckBox?.IsChecked ?? false,
                IsCoffretRelayageChecked = CoffretRelayageCheckBox?.IsChecked ?? false,
                IsArretCTAChecked1 = ArretCTACheckBox1?.IsChecked ?? false,
                IsPCFChecked = PCFCheckBox?.IsChecked ?? false,
                IsPCFDASChecked = PCFDASCheckBox?.IsChecked ?? false,
                IsCCFChecked = CCFCheckBox?.IsChecked ?? false,
                IsNonStopAscChecked = NonStopAscCheckBox?.IsChecked ?? false,
                IsArretCTAChecked = ArretCTACheckBox?.IsChecked ?? false,
                IsAlarmeGeneraleChecked = AlarmeGeneraleCheckBox?.IsChecked ?? false,
                IsAlarmeGeneraleSelectiveChecked = AlarmeGeneraleSelectiveCheckBox?.IsChecked ?? false,
                IsDevedeSecChecked = DevedeSecCheckBox?.IsChecked ?? false,
                IsEclairageSecuriteChecked = EclairageSecuriteCheckBox?.IsChecked ?? false,
                IsRemiseEnLumiereChecked = RemiseEnLumiereCheckBox?.IsChecked ?? false,
                IsRemiseEnLumiereChecked1 = RemiseEnLumiereCheckBox1?.IsChecked ?? false,
                IsRemiseEnLumiereChecked2 = RemiseEnLumiereCheckBox2?.IsChecked ?? false,

                ModificationDate = (DatePicker2 != null ? DatePicker2.SelectedDate?.ToString("dd/MM/yyyy") : DateTime.Now.ToString("dd/MM/yyyy")) ?? DateTime.Now.ToString("dd/MM/yyyy")
            };
        }

        private void LoadZoneData(int number)
        {
            isLoading = true;

            try
            {
                Debug.WriteLine($"Loading global zone data: {number}");

                if (zoneDataCache == null)
                {
                    Debug.WriteLine("zoneDataCache is null in LoadZoneData");
                    zoneDataCache = new Dictionary<int, ZoneData>();
                }
                
                bool hasData = zoneDataCache.TryGetValue(number, out ZoneData data);

                Debug.WriteLine($"Has data for global zone {number}: {hasData}");

                if (hasData && data != null)
                {
                    // Restore data with null checks
                    if (ZoneTypeTextBox != null) ZoneTypeTextBox.Text = data.ZoneType;
                    if (ZoneLabelTextBox != null) ZoneLabelTextBox.Text = data.ZoneLabel;
 
                    // Désenfumage
                    if (NZFTextBox != null) NZFTextBox.Text = data.NZF;
                    if (ZFLabelTextBox != null) ZFLabelTextBox.Text = data.ZFLabel;
                    SetTextBoxValues(new[] { VHTextBox1, VHTextBox2, VHTextBox3, VHTextBox4, VHTextBox5 }, data.VHValues);
                    SetTextBoxValues(new[] { VBTextBox1, VBTextBox2, VBTextBox3, VBTextBox4, VBTextBox5 }, data.VBValues);
                    SetTextBoxValues(new[] { OUVVBTextBox1, OUVVBTextBox2, OUVVBTextBox3, OUVVBTextBox4, OUVVBTextBox5 }, data.OUVVBValues);
                    SetTextBoxValues(new[] { DACTextBox1, DACTextBox2, DACTextBox3, DACTextBox4, DACTextBox5 }, data.DACValues);
                    SetTextBoxValues(new[] { CoffretRelayageTextBox1, CoffretRelayageTextBox2, CoffretRelayageTextBox3, CoffretRelayageTextBox4, CoffretRelayageTextBox5 }, data.CoffretRelayageValues);
                    SetTextBoxValues(new[] { ArretCTA2TextBox1, ArretCTA2TextBox2, ArretCTA2TextBox3, ArretCTA2TextBox4, ArretCTA2TextBox5 }, data.ArretCTA2Values);
                    if (UCMCTextBox != null) UCMCTextBox.Text = data.UCMC;
                    if (NZFComboBox != null) NZFComboBox.Text = data.NZFComboValue;

                    if (VHCheckBox != null) VHCheckBox.IsChecked = data.IsVHChecked;
                    if (VBCheckBox != null) VBCheckBox.IsChecked = data.IsVBChecked;
                    if (OUVVBCheckBox != null) OUVVBCheckBox.IsChecked = data.IsOUVVBChecked;
                    if (OUVVHCheckBox != null) OUVVHCheckBox.IsChecked = data.IsOUVVHChecked;
                    if (DACCheckBox != null) DACCheckBox.IsChecked = data.IsDACChecked;
                    if (CoffretRelayageCheckBox != null) CoffretRelayageCheckBox.IsChecked = data.IsCoffretRelayageChecked;
                    if (ArretCTACheckBox1 != null) ArretCTACheckBox1.IsChecked = data.IsArretCTAChecked1;

                    // Compartimentage
                    if (NZCTextBox != null) NZCTextBox.Text = data.NZC;
                    if (ZCLabelTextBox != null) ZCLabelTextBox.Text = data.ZCLabel;
                    SetTextBoxValues(new[] { PCFTextBox1, PCFTextBox2, PCFTextBox3, PCFTextBox4, PCFTextBox5 }, data.PCFValues);
                    SetTextBoxValues(new[] { PCFDASTextBox1, PCFDASTextBox2, PCFDASTextBox3, PCFDASTextBox4, PCFDASTextBox5 }, data.PCFDASValues);
                    SetTextBoxValues(new[] { CCFTextBox1, CCFTextBox2, CCFTextBox3, CCFTextBox4, CCFTextBox5 }, data.CCFValues);
                    SetTextBoxValues(new[] { NonStopAscTextBox1, NonStopAscTextBox2, NonStopAscTextBox3, NonStopAscTextBox4, NonStopAscTextBox5 }, data.NonStopAscValues);
                    SetTextBoxValues(new[] { ArretCTATextBox1, ArretCTATextBox2, ArretCTATextBox3, ArretCTATextBox4, ArretCTATextBox5 }, data.ArretCTAValues);
                    if (UCMCCompartimentageTextBox != null) UCMCCompartimentageTextBox.Text = data.UCMCCompartimentage;
                    if (NZCComboBox != null) NZCComboBox.Text = data.NZCComboValue;

                    if (PCFCheckBox != null) PCFCheckBox.IsChecked = data.IsPCFChecked;
                    if (PCFDASCheckBox != null) PCFDASCheckBox.IsChecked = data.IsPCFDASChecked;
                    if (CCFCheckBox != null) CCFCheckBox.IsChecked = data.IsCCFChecked;
                    if (NonStopAscCheckBox != null) NonStopAscCheckBox.IsChecked = data.IsNonStopAscChecked;
                    if (ArretCTACheckBox != null) ArretCTACheckBox.IsChecked = data.IsArretCTAChecked;

                    // Evacuation
                    if (NZATextBox != null) NZATextBox.Text = data.NZA;
                    if (ZALabelTextBox != null) ZALabelTextBox.Text = data.ZALabel;
                    SetTextBoxValues(new[] { DevedeSecTextBox1, DevedeSecTextBox2, DevedeSecTextBox3, DevedeSecTextBox4, DevedeSecTextBox5 }, data.DevedeSecValues);

                    if (!string.IsNullOrEmpty(data.RemiseEnLumiereValues))
                    {
                        var remiseValues = data.RemiseEnLumiereValues.Split(';');
                        if (remiseValues.Length >= 1) RemiseEnLumiereTextBox1.Text = remiseValues[0];
                        if (remiseValues.Length >= 2) RemiseEnLumiereTextBox2.Text = remiseValues[1];
                        if (remiseValues.Length >= 3) RemiseEnLumiereTextBox3.Text = remiseValues[2];
                    }

                    if (UCMCEvacuationTextBox != null) UCMCEvacuationTextBox.Text = data.UCMCEvacuation;
                    if (NZAComboBox != null) NZAComboBox.Text = data.NZAComboValue;

                    AlarmeGeneraleCheckBox.IsChecked = data.IsAlarmeGeneraleChecked;
                    AlarmeGeneraleSelectiveCheckBox.IsChecked = data.IsAlarmeGeneraleSelectiveChecked;
                    DevedeSecCheckBox.IsChecked = data.IsDevedeSecChecked;
                    EclairageSecuriteCheckBox.IsChecked = data.IsEclairageSecuriteChecked;
                    RemiseEnLumiereCheckBox.IsChecked = data.IsRemiseEnLumiereChecked;
                    RemiseEnLumiereCheckBox1.IsChecked = data.IsRemiseEnLumiereChecked1;
                    RemiseEnLumiereCheckBox2.IsChecked = data.IsRemiseEnLumiereChecked2;

                    // Date
                    if (DateTime.TryParse(data.ModificationDate, out DateTime date) && DatePicker2 != null)
                        DatePicker2.SelectedDate = date;
                }
                else
                {
                    // No saved data → clear everything
                    Debug.WriteLine($"No data found for global zone {number} - clearing UI");
                    ClearZoneUI();
                    
                    int zdaCount = int.TryParse(ZDATextBox.Text, out int zda) ? zda : 0;
                    ZoneTypeTextBox.Text = number <= zdaCount ? "ZDA" : "ZDM";

                    if (DatePicker2 != null)
                        DatePicker2.SelectedDate = DateTime.Now;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error loading zone data: {ex.Message}");
                ClearZoneUI();
            }
            finally
            {
                isLoading = false;
            }
        }
        private void DebugCacheContents()
        {
            Debug.WriteLine("=== CACHE CONTENTS ===");
            if (zoneDataCache == null)
            {
                Debug.WriteLine("Cache is null");
                return;
            }

            foreach (var kvp in zoneDataCache.OrderBy(k => k.Key))
            {
                Debug.WriteLine($"  Global Number {kvp.Key}: Type={kvp.Value?.ZoneType}, VHValues='{kvp.Value?.VHValues}'");
            }
            Debug.WriteLine("=== END CACHE ===");
        }
        private void ClearZoneUI()
        {
            try
            {
                Debug.WriteLine("=== Starting ClearZoneUI ===");

                // Set flag to prevent immediate auto-save
                _justClearedUI = true;

                // TEMPORARILY DISABLE auto-save events
                isLoading = true;

                // Clear main textboxes
                // Clear main textboxes with null checks
                if (ZoneLabelTextBox != null) ZoneLabelTextBox.Text = "";
                if (NZFTextBox != null) NZFTextBox.Text = "";
                if (ZFLabelTextBox != null) ZFLabelTextBox.Text = "";
                if (NZCTextBox != null) NZCTextBox.Text = "";
                if (ZCLabelTextBox != null) ZCLabelTextBox.Text = "";
                if (NZATextBox != null) NZATextBox.Text = "";
                if (ZALabelTextBox != null) ZALabelTextBox.Text = "";

                if (UCMCTextBox != null) UCMCTextBox.Text = "";
                if (UCMCCompartimentageTextBox != null) UCMCCompartimentageTextBox.Text = "";
                if (UCMCEvacuationTextBox != null) UCMCEvacuationTextBox.Text = "";

                if (NZFComboBox != null) NZFComboBox.SelectedIndex = -1;
                if (NZCComboBox != null) NZCComboBox.SelectedIndex = -1;
                if (NZAComboBox != null) NZAComboBox.SelectedIndex = -1;

                // Clear all textbox groups
                ClearTextBoxGroup(new[] { VHTextBox1, VHTextBox2, VHTextBox3, VHTextBox4, VHTextBox5 });
                ClearTextBoxGroup(new[] { VBTextBox1, VBTextBox2, VBTextBox3, VBTextBox4, VBTextBox5 });
                ClearTextBoxGroup(new[] { OUVVBTextBox1, OUVVBTextBox2, OUVVBTextBox3, OUVVBTextBox4, OUVVBTextBox5 });
                ClearTextBoxGroup(new[] { OUVVHTextBox1, OUVVHTextBox2, OUVVHTextBox3, OUVVHTextBox4, OUVVHTextBox5 });
                ClearTextBoxGroup(new[] { DACTextBox1, DACTextBox2, DACTextBox3, DACTextBox4, DACTextBox5 });
                ClearTextBoxGroup(new[] { CoffretRelayageTextBox1, CoffretRelayageTextBox2, CoffretRelayageTextBox3, CoffretRelayageTextBox4, CoffretRelayageTextBox5 });
                ClearTextBoxGroup(new[] { ArretCTA2TextBox1, ArretCTA2TextBox2, ArretCTA2TextBox3, ArretCTA2TextBox4, ArretCTA2TextBox5 });

                ClearTextBoxGroup(new[] { PCFTextBox1, PCFTextBox2, PCFTextBox3, PCFTextBox4, PCFTextBox5 });
                ClearTextBoxGroup(new[] { PCFDASTextBox1, PCFDASTextBox2, PCFDASTextBox3, PCFDASTextBox4, PCFDASTextBox5 });
                ClearTextBoxGroup(new[] { CCFTextBox1, CCFTextBox2, CCFTextBox3, CCFTextBox4, CCFTextBox5 });
                ClearTextBoxGroup(new[] { NonStopAscTextBox1, NonStopAscTextBox2, NonStopAscTextBox3, NonStopAscTextBox4, NonStopAscTextBox5 });
                ClearTextBoxGroup(new[] { ArretCTATextBox1, ArretCTATextBox2, ArretCTATextBox3, ArretCTATextBox4, ArretCTATextBox5 });

                ClearTextBoxGroup(new[] { DevedeSecTextBox1, DevedeSecTextBox2, DevedeSecTextBox3, DevedeSecTextBox4, DevedeSecTextBox5 });

                if (RemiseEnLumiereTextBox1 != null)
                    RemiseEnLumiereTextBox1.Text = "";

                if (RemiseEnLumiereTextBox2 != null)
                    RemiseEnLumiereTextBox2.Text = "";
                if (RemiseEnLumiereTextBox3 != null)
                    RemiseEnLumiereTextBox3.Text = "";

                // Uncheck all checkboxes
                VHCheckBox.IsChecked = false;
                VBCheckBox.IsChecked = false;
                OUVVBCheckBox.IsChecked = false;
                OUVVHCheckBox.IsChecked = false;
                DACCheckBox.IsChecked = false;
                CoffretRelayageCheckBox.IsChecked = false;
                ArretCTACheckBox1.IsChecked = false;
                PCFCheckBox.IsChecked = false;
                PCFDASCheckBox.IsChecked = false;
                CCFCheckBox.IsChecked = false;
                NonStopAscCheckBox.IsChecked = false;
                ArretCTACheckBox.IsChecked = false;
                AlarmeGeneraleCheckBox.IsChecked = false;
                AlarmeGeneraleSelectiveCheckBox.IsChecked = false;
                DevedeSecCheckBox.IsChecked = false;
                EclairageSecuriteCheckBox.IsChecked = false;
                RemiseEnLumiereCheckBox.IsChecked = false;
                RemiseEnLumiereCheckBox1.IsChecked = false;
                RemiseEnLumiereCheckBox2.IsChecked = false;

                Debug.WriteLine("=== ClearZoneUI complete ===");
            }
            finally
            {
                // RE-ENABLE auto-save events
                isLoading = false;
            }
        }

        private void ClearTextBoxGroup(TextBox[] textBoxes)
        {
            foreach (var tb in textBoxes)
            {
                if (tb != null)
                    tb.Text = "";
            }
        }

        private void SaveZoneDataToCache(int number, ZoneData data)
        {
            if (zoneDataCache == null) zoneDataCache = new Dictionary<int, ZoneData>();
            zoneDataCache[number] = data;
        }


        private void UpdateExcelHeadersWithProjectDetails(string filePath)
        {
            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = Path.Combine(projectDirectory, "ProjectDetails");
                string projectDetailsPath = Path.Combine(detailsDirectory, "Project_details.txt");

                if (!File.Exists(projectDetailsPath))
                {
                    MessageBox.Show($"Le fichier de détails du projet n'existe pas: {projectDetailsPath}",
                                  "Fichier manquant",
                                  MessageBoxButton.OK,
                                  MessageBoxImage.Warning);
                    return;
                }

                // Read project details
                var projectDetails = ReadProjectDetails(projectDetailsPath);

                // Update Excel file headers
                UpdateExcelFileHeaders(filePath, projectDetails);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur lors de la lecture des détails du projet:\n{ex.Message}",
                              "Erreur",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
            }
        }

        private Dictionary<string, string> ReadProjectDetails(string filePath)
        {
            var projectDetails = new Dictionary<string, string>();

            try
            {
                var lines = File.ReadAllLines(filePath);

                foreach (var line in lines)
                {
                    if (string.IsNullOrWhiteSpace(line) || !line.Contains(":"))
                        continue;

                    var parts = line.Split(new[] { ':' }, 2);
                    if (parts.Length == 2)
                    {
                        var key = parts[0].Trim();
                        var value = parts[1].Trim();

                        projectDetails[key] = value;
                    }
                }
            }
            catch (Exception ex)
            {
                throw new Exception($"Erreur de lecture du fichier de détails: {ex.Message}", ex);
            }

            return projectDetails;
        }

        private void UpdateExcelFileHeaders(string excelFilePath, Dictionary<string, string> projectDetails)
        {
            try
            {
                FileInfo file = new FileInfo(excelFilePath);

                using (ExcelPackage package = new ExcelPackage(file))
                {
                    // Update both Auto and Manu sheets
                    UpdateSheetHeaders(package, "Auto", projectDetails);

                    // Check if Manu sheet exists before updating
                    if (package.Workbook.Worksheets["Manu"] != null)
                    {
                        UpdateSheetHeaders(package, "Manu", projectDetails);
                    }

                    package.Save();
                }
            }
            catch (Exception ex)
            {
                throw new Exception($"Erreur de mise à jour des en-têtes Excel: {ex.Message}", ex);
            }
        }

        private void UpdateSheetHeaders(ExcelPackage package, string sheetName, Dictionary<string, string> projectDetails)
        {
            var ws = package.Workbook.Worksheets[sheetName];
            if (ws == null) return;

            string fileNumber = GetFileNumber(projectDetails);
            string currentDate = GetCurrentDateFromDatePicker();
            string projectName = GetProjectName(projectDetails);

            // Read existing header
            string oldHeader = ws.HeaderFooter.OddHeader.RightAlignedText ?? "";

            // Replace only the target parts
            string newHeader = oldHeader;

            newHeader = ReplaceHeaderField(newHeader, "Dossier N°", $"Dossier N° {fileNumber}");
            newHeader = ReplaceHeaderField(newHeader, "Date", $"Date {currentDate}");
            newHeader = ReplaceHeaderField(newHeader, "NOM DU CHANTIER", projectName);

            ws.HeaderFooter.OddHeader.RightAlignedText = newHeader;
        }
        private string ReplaceHeaderField(string header, string find, string replaceWith)
        {
            int index = header.IndexOf(find, StringComparison.OrdinalIgnoreCase);

            if (index == -1)
                return header; // Not found → no change

            // Move index up to end of "Dossier N°"
            int start = index + find.Length;

            // Find end of the text block (until next line or end of header)
            int end = header.IndexOf('\n', start);
            if (end == -1) end = header.Length;

            // Replace the whole block with new value
            string before = header.Substring(0, index);
            string after = header.Substring(end);

            return before + replaceWith + after;
        }

        private string GetCurrentDateFromDatePicker()
        {
            // Get date directly from the DatePicker2 control
            if (DatePicker2 != null && DatePicker2.SelectedDate.HasValue)
            {
                return DatePicker2.SelectedDate.Value.ToString("dd/MM/yyyy");
            }

            // Fallback to today's date
            return DateTime.Now.ToString("dd/MM/yyyy");
        }

        private void UpdateHeaderCellByAddress(ExcelWorksheet worksheet, string cellAddress, string headerText, string newValue)
        {
            var cell = worksheet.Cells[cellAddress];
            var cellValue = cell.Value?.ToString();

            if (!string.IsNullOrEmpty(cellValue))
            {
                // Check if the cell contains the expected header text
                if (cellValue.Trim().Equals(headerText, StringComparison.OrdinalIgnoreCase))
                {
                    // Update the cell with the new value
                    if (headerText.Equals("Dossier N°", StringComparison.OrdinalIgnoreCase))
                    {
                        cell.Value = $"Dossier N° {newValue}";
                    }
                    else if (headerText.Equals("Date", StringComparison.OrdinalIgnoreCase))
                    {
                        cell.Value = $"Date {newValue}";
                    }
                    else if (headerText.Equals("NOM DU CHANTIER", StringComparison.OrdinalIgnoreCase))
                    {
                        cell.Value = newValue;
                    }
                }
                else if (cellValue.StartsWith(headerText, StringComparison.OrdinalIgnoreCase))
                {
                    // If cell already has data like "Dossier N° 12345", update just the number
                    if (headerText.Equals("Dossier N°", StringComparison.OrdinalIgnoreCase))
                    {
                        cell.Value = $"Dossier N° {newValue}";
                    }
                    else if (headerText.Equals("Date", StringComparison.OrdinalIgnoreCase))
                    {
                        cell.Value = $"Date {newValue}";
                    }
                }
                else
                {
                    // If cell doesn't contain header text, but we know it's the right address
                    // Just update it with header + value
                    if (headerText.Equals("Dossier N°", StringComparison.OrdinalIgnoreCase))
                    {
                        cell.Value = $"Dossier N° {newValue}";
                    }
                    else if (headerText.Equals("Date", StringComparison.OrdinalIgnoreCase))
                    {
                        cell.Value = $"Date {newValue}";
                    }
                    else if (headerText.Equals("NOM DU CHANTIER", StringComparison.OrdinalIgnoreCase))
                    {
                        cell.Value = newValue;
                    }
                }

                ApplyHeaderFormatting(cell);
            }
            else
            {
                // Cell is empty, add the header and value
                if (headerText.Equals("Dossier N°", StringComparison.OrdinalIgnoreCase))
                {
                    cell.Value = $"Dossier N° {newValue}";
                }
                else if (headerText.Equals("Date", StringComparison.OrdinalIgnoreCase))
                {
                    cell.Value = $"Date {newValue}";
                }
                else if (headerText.Equals("NOM DU CHANTIER", StringComparison.OrdinalIgnoreCase))
                {
                    cell.Value = newValue;
                }

                ApplyHeaderFormatting(cell);
            }
        }

        private void ApplyHeaderFormatting(ExcelRange cell)
        {
            // Apply formatting that matches your template
            cell.Style.Font.Bold = true;
            cell.Style.Font.Size = 10;
            cell.Style.HorizontalAlignment = ExcelHorizontalAlignment.Left;
            cell.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
        }

        private string GetFileNumber(Dictionary<string, string> projectDetails)
        {
            if (projectDetails.TryGetValue("FileNumber", out string fileNumber))
                return fileNumber;

            return "N/A";
        }

        private string GetProjectName(Dictionary<string, string> projectDetails)
        {
            if (projectDetails.TryGetValue("Project Name", out string projectName))
                return projectName;

            return "NOM DU PROJET";
        }
        // ============ MODIFIED PRINT AND EXCEL EXPORT METHODS ============

        private void PrintButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                SaveCurrentZoneData();

                string affairsPath = ProjectPathHelper.GetProjectAffairsPath();
                if (string.IsNullOrWhiteSpace(affairsPath))
                {
                    MessageBox.Show("Aucun chemin de projet (Affaires) enregistré. Créez d'abord le dossier projet via Paramètres > Répertoire (Modèle).",
                        "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
                string tcFolder = ProjectPathHelper.GetTCDocumentsFolder(affairsPath);
                if (string.IsNullOrWhiteSpace(tcFolder))
                {
                    MessageBox.Show("Impossible de déterminer le dossier TC.", "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                if (!Directory.Exists(tcFolder))
                {
                    Directory.CreateDirectory(tcFolder);
                }

                string projectDir = AppDomain.CurrentDomain.BaseDirectory;
                string templateFilePath = Path.Combine(projectDir, EXCEL_FILE_NAME);

                // Check if template exists
                if (!File.Exists(templateFilePath))
                {
                    MessageBox.Show($"Le fichier template '{templateFilePath}' n'existe pas.\nVeuillez d'abord créer le fichier TCExcel.xlsx avec le format correct.",
                                  "Template manquant",
                                  MessageBoxButton.OK,
                                  MessageBoxImage.Error);
                    return;
                }

                // Get project details for filename
                var projectDetails = ReadProjectDetailsFromFile();
                string projectName = GetSafeFilename(projectDetails.GetValueOrDefault("Project Name", "UnknownProject"));
                string city = GetSafeFilename(projectDetails.GetValueOrDefault("ProjectCity", "UnknownCity"));
                string selectedIndex = GetSelectedIndexName();

                // Create filename with the specified format
                string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                string fileName = $"TC-{projectName}-{city}-{timestamp}-{selectedIndex}.xlsx";
                string newFilePath = Path.Combine(tcFolder, fileName);

                // Copy template to the new file
                File.Copy(templateFilePath, newFilePath, true);
                UpdateExcelHeadersWithProjectDetails(newFilePath);

                // Now modify the NEW file instead of template
                ExportToExcel(newFilePath);

                MessageBox.Show($"Tableau mis à jour!\nNouveau fichier: {fileName}\nChemin: {newFilePath}",
                                "Export Réussi",
                                MessageBoxButton.OK,
                                MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur lors de l'export Excel:\n{ex.Message}",
                              "Erreur d'Export",
                              MessageBoxButton.OK,
                              MessageBoxImage.Error);
            }
        }

        // Helper method to read project details from Project_details.txt
        private Dictionary<string, string> ReadProjectDetailsFromFile()
        {
            var projectDetails = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                string projectDirectory = AppDomain.CurrentDomain.BaseDirectory;
                string detailsDirectory = Path.Combine(projectDirectory, "ProjectDetails");
                string projectDetailsPath = Path.Combine(detailsDirectory, "Project_details.txt");

                if (!File.Exists(projectDetailsPath))
                {
                    // Try alternative location
                    projectDetailsPath = Path.Combine(projectDirectory, "Project_details.txt");
                }

                if (File.Exists(projectDetailsPath))
                {
                    var lines = File.ReadAllLines(projectDetailsPath);

                    foreach (var line in lines)
                    {
                        if (string.IsNullOrWhiteSpace(line) || !line.Contains(":"))
                            continue;

                        var parts = line.Split(new[] { ':' }, 2);
                        if (parts.Length == 2)
                        {
                            var key = parts[0].Trim();
                            var value = parts[1].Trim();
                            projectDetails[key] = value;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"Error reading project details: {ex.Message}");
            }

            return projectDetails;
        }

        // Helper method to get safe filename (remove invalid characters)
        private string GetSafeFilename(string filename)
        {
            if (string.IsNullOrWhiteSpace(filename))
                return "Unknown";

            // Remove invalid filename characters
            var invalidChars = Path.GetInvalidFileNameChars();
            var safeName = new string(filename
                .Where(ch => !invalidChars.Contains(ch))
                .ToArray())
                .Trim();

            // Replace spaces with underscores and remove extra spaces
            safeName = safeName.Replace(" ", "_");

            // Limit length to avoid path too long errors
            if (safeName.Length > 50)
                safeName = safeName.Substring(0, 50);

            return string.IsNullOrWhiteSpace(safeName) ? "Unknown" : safeName;
        }
        private void OpenDocument_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Mouse.OverrideCursor = Cursors.Wait;

                string affairsPath = ProjectPathHelper.GetProjectAffairsPath();
                if (string.IsNullOrWhiteSpace(affairsPath))
                {
                    MessageBox.Show("Aucun chemin de projet (Affaires) enregistré. Créez d'abord le dossier projet via Paramètres > Répertoire (Modèle).",
                        "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
                string tcFolderPath = ProjectPathHelper.GetTCDocumentsFolder(affairsPath);
                if (string.IsNullOrWhiteSpace(tcFolderPath))
                {
                    MessageBox.Show("Impossible de déterminer le dossier TC.", "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                // Check if TC folder exists
                if (!Directory.Exists(tcFolderPath))
                {
                    Directory.CreateDirectory(tcFolderPath);
                }

                // Get all TC files and find if any were created in the last minute
                DateTime oneMinuteAgo = DateTime.Now.AddMinutes(-1);
                string fileToOpen = null;

                var recentTcFiles = Directory.GetFiles(tcFolderPath, "TC-*.xlsx")
                    .Select(f => new FileInfo(f))
                    .Where(f => f.CreationTime >= oneMinuteAgo)
                    .OrderByDescending(f => f.CreationTime)
                    .ToList();

                if (recentTcFiles.Count > 0)
                {
                    // Open the most recent file created in the last minute
                    fileToOpen = recentTcFiles.First().FullName;
                }
                else
                {
                    // No recent files found - create a new one
                    var result = MessageBox.Show("Aucun fichier TC créé dans la dernière minute. Voulez-vous créer un nouveau tableau de corrélation?",
                                               "Créer nouveau fichier",
                                               MessageBoxButton.YesNo,
                                               MessageBoxImage.Question);

                    if (result == MessageBoxResult.Yes)
                    {
                        // Call PrintButton to create a new TC file
                        PrintButton_Click(sender, e);

                        // Wait for file creation and get it
                        System.Threading.Thread.Sleep(1000);

                        // Find the newly created file (should be within last minute now)
                        var newRecentFiles = Directory.GetFiles(tcFolderPath, "TC-*.xlsx")
                            .Select(f => new FileInfo(f))
                            .Where(f => f.CreationTime >= oneMinuteAgo)
                            .OrderByDescending(f => f.CreationTime)
                            .ToList();

                        if (newRecentFiles.Count > 0)
                        {
                            fileToOpen = newRecentFiles.First().FullName;
                        }
                        else
                        {
                            // If we still can't find a recent file, get the absolute latest
                            var allFiles = Directory.GetFiles(tcFolderPath, "TC-*.xlsx")
                                .Select(f => new FileInfo(f))
                                .OrderByDescending(f => f.CreationTime)
                                .ToList();

                            if (allFiles.Count > 0)
                            {
                                fileToOpen = allFiles.First().FullName;
                            }
                        }
                    }
                }

                // Open the file if we have one
                if (!string.IsNullOrEmpty(fileToOpen) && File.Exists(fileToOpen))
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = fileToOpen,
                        UseShellExecute = true
                    });
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur: {ex.Message}", "Erreur",
                              MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }
        }

        // Helper method to get selected index name
        private string GetSelectedIndexName()
        {
            if (_indexComboBox == null || _indexComboBox.SelectedItem == null)
                return "IndiceA";

            var selectedItem = _indexComboBox.SelectedItem as ComboBoxItem;
            if (selectedItem != null)
            {
                // Remove spaces from index name for filename
                return selectedItem.Content.ToString().Replace(" ", "");
            }

            return "IndiceA";
        }

        private void ExportToExcel(string filePath)
        {
            try
            {
                FileInfo file = new FileInfo(filePath);

                using (ExcelPackage package = new ExcelPackage(file))
                {
                    // Export to Auto sheet
                    ExportToSheet(package, "Auto", true);

                    // Export to Manu sheet (if exists)
                    if (package.Workbook.Worksheets["Manu"] != null)
                    {
                        ExportToSheet(package, "Manu", false);
                    }

                    // DO NOT auto-fit columns - this changes dimensions!
                    // Instead, preserve original column widths
                    PreserveOriginalColumnWidths(package, filePath);

                    // Save changes
                    package.Save();
                }
            }
            catch (Exception ex)
            {
                throw new Exception($"Erreur lors de l'export Excel: {ex.Message}", ex);
            }
        }

        private void ExportToSheet(ExcelPackage package, string sheetName, bool isAutoSheet)
        {
            var worksheet = package.Workbook.Worksheets[sheetName];

            if (worksheet == null)
            {
                // If Manu sheet doesn't exist, create it WITH SAME DIMENSIONS as Auto
                if (sheetName == "Manu")
                {
                    worksheet = package.Workbook.Worksheets.Add("Manu");
                    var autoSheet = package.Workbook.Worksheets["Auto"];
                    if (autoSheet != null)
                    {
                        // Copy entire sheet structure including dimensions
                        autoSheet.Cells[autoSheet.Dimension.Address].Copy(worksheet.Cells[1, 1]);

                        // Preserve column widths
                        for (int col = 1; col <= autoSheet.Dimension.End.Column; col++)
                        {
                            worksheet.Column(col).Width = autoSheet.Column(col).Width;
                        }

                        // Preserve row heights
                        for (int row = 1; row <= autoSheet.Dimension.End.Row; row++)
                        {
                            worksheet.Row(row).Height = autoSheet.Row(row).Height;
                        }
                    }
                }
                else
                {
                    throw new Exception($"La feuille '{sheetName}' n'existe pas dans le fichier Excel.");
                }
            }

            // Data should ALWAYS start from row 9 (as per your specification)
            int dataStartRow = 9;

            // Clear existing data from row 9 onward WITHOUT changing dimensions
            ClearTemplateDataPreservingDimensions(worksheet, dataStartRow);

            // Fill data starting from row 9
            FillDataIntoTemplate(worksheet, dataStartRow, isAutoSheet);
        }

        private void ClearTemplateDataPreservingDimensions(ExcelWorksheet worksheet, int startRow)
        {
            if (worksheet.Dimension == null) return;

            int lastRow = worksheet.Dimension.End.Row;
            int lastCol = worksheet.Dimension.End.Column;

            // Only clear content and reset formatting, don't remove rows/columns
            for (int row = startRow; row <= lastRow; row++)
            {
                for (int col = 1; col <= lastCol; col++)
                {
                    var cell = worksheet.Cells[row, col];

                    // Clear content
                    cell.Value = null;

                    // Reset formatting to match template's default
                    cell.Style.Fill.PatternType = ExcelFillStyle.None;
                    cell.Style.Border.BorderAround(ExcelBorderStyle.None);

                    // Preserve original formatting if needed
                    // This depends on your template - you might want to reset to specific styles
                }
            }

            // Ensure we don't shrink the worksheet dimensions
            // Force the dimension to remain the same
            if (worksheet.Dimension.End.Row < lastRow)
            {
                // EPPlus doesn't directly support setting dimension, but we can ensure
                // the last cell has something to maintain dimensions
                if (worksheet.Cells[lastRow, lastCol].Value == null)
                {
                    worksheet.Cells[lastRow, lastCol].Value = ""; // Empty string to maintain dimensions
                    worksheet.Cells[lastRow, lastCol].Style.Hidden = true; // Hide it
                }
            }
        }

        private void PreserveOriginalColumnWidths(ExcelPackage package, string originalFilePath)
        {
            try
            {
                // Load original file to get column widths
                using (var originalPackage = new ExcelPackage(new FileInfo(originalFilePath)))
                {
                    foreach (var worksheet in package.Workbook.Worksheets)
                    {
                        var originalWorksheet = originalPackage.Workbook.Worksheets[worksheet.Name];
                        if (originalWorksheet != null && originalWorksheet.Dimension != null)
                        {
                            int maxCol = Math.Min(originalWorksheet.Dimension.End.Column,
                                                 worksheet.Dimension?.End.Column ?? 22);

                            for (int col = 1; col <= maxCol; col++)
                            {
                                worksheet.Column(col).Width = originalWorksheet.Column(col).Width;
                            }
                        }
                    }
                }
            }
            catch
            {
                // If we can't read original, use default widths for your template
                foreach (var worksheet in package.Workbook.Worksheets)
                {
                    // Set consistent column widths based on your template requirements
                    SetDefaultColumnWidths(worksheet);
                }
            }
        }

        private void SetDefaultColumnWidths(ExcelWorksheet worksheet)
        {
            // Set column widths according to your template
            // Adjust these values to match your original template
            worksheet.Column(1).Width = 12;  // N° ZONE
            worksheet.Column(2).Width = 25;  // LIBELLE
            worksheet.Column(3).Width = 8;   // N° ZF
            worksheet.Column(4).Width = 12;  // VCF VH N°
            worksheet.Column(5).Width = 12;  // VCF VB N°
            worksheet.Column(6).Width = 15;  // VCF OUVRANT VB
            worksheet.Column(7).Width = 12;  // DAC
            worksheet.Column(8).Width = 18;  // COFFRET RELAYAGE
            worksheet.Column(9).Width = 10;  // A.T. (Désenfumage)
            worksheet.Column(10).Width = 8;  // N° ZC
            worksheet.Column(11).Width = 15; // DAS Porte Coupe-Feu
            worksheet.Column(12).Width = 15; // DAS PCF Commun
            worksheet.Column(13).Width = 10; // CCF Commun
            worksheet.Column(14).Width = 12; // NON STOP ASCENSEUR
            worksheet.Column(15).Width = 10; // A.T. (Compartimentage)
            worksheet.Column(16).Width = 8;  // N° ZA
            worksheet.Column(17).Width = 15; // Alarme Générale Sélective
            worksheet.Column(18).Width = 12; // Temporisation UGA
            worksheet.Column(19).Width = 20; // Déverrouillage issues
            worksheet.Column(20).Width = 15; // Éclairage sécurité
            worksheet.Column(21).Width = 25; // Remise en lumière
            worksheet.Column(22).Width = 10; // Additional column if needed
        }

        private void ClearTemplateData(ExcelWorksheet worksheet, int startRow)
        {
            if (worksheet.Dimension == null) return;

            // Clear from startRow to end of used range
            for (int row = startRow; row <= worksheet.Dimension.End.Row; row++)
            {
                // Clear only the data columns (1-22 based on your template)
                for (int col = 1; col <= 22; col++)
                {
                    worksheet.Cells[row, col].Value = null;
                    worksheet.Cells[row, col].Style.Fill.PatternType = ExcelFillStyle.None;
                    worksheet.Cells[row, col].Style.Border.BorderAround(ExcelBorderStyle.None);
                }
            }
        }

        private void FillDataIntoTemplate(ExcelWorksheet worksheet, int startRow, bool isAutoSheet)
        {
            int currentRow = startRow;

            // Get zones for the current sheet type
            var zonesForSheet = GetZonesForSheet(isAutoSheet);

            foreach (var zone in zonesForSheet)
            {
                var data = zone.Data;

                if (isAutoSheet)
                {
                    // AUTO SHEET - Original format
                    FillAutoSheetRow(worksheet, currentRow, zone.ZoneType, zone.Number, data);
                }
                else
                {
                    // MANU SHEET - Modified format
                    FillManuSheetRow(worksheet, currentRow, zone.ZoneType, zone.Number, data);
                }

                currentRow++;
            }
        }

        private List<(string ZoneType, int Number, ZoneData Data)> GetZonesForSheet(bool isAutoSheet)
        {
            var allZones = new List<(string ZoneType, int Number, ZoneData Data)>();

            if (zoneDataCache == null) return allZones;

            // Include all entered zones sorted by their global number
            foreach (var kvp in zoneDataCache.OrderBy(k => k.Key))
            {
                allZones.Add((kvp.Value.ZoneType, kvp.Key, kvp.Value));
            }

            return allZones;
        }

        private void FillAutoSheetRow(ExcelWorksheet worksheet, int row, string zoneType, int zoneNumber, ZoneData data)
        {
            // Original AUTO sheet format
            // Column 1: N° ZONE ZDA / ZDM
            worksheet.Cells[row, 1].Value = $"{zoneType}{zoneNumber}";

            // Column 2: LIBELLE DE ZDA/ZDM
            worksheet.Cells[row, 2].Value = data.ZoneLabel;

            // Column 3: N° ZF
            worksheet.Cells[row, 3].Value = string.IsNullOrEmpty(data.NZF) ? "" : data.NZF;

            // Column 4: VCF VH N° (from VH values)
            worksheet.Cells[row, 4].Value = FormatForExcel(data.VHValues);

            // Column 5: VCF VB N° (from VB values)
            worksheet.Cells[row, 5].Value = FormatForExcel(data.VBValues);

            // Column 6: VCF OUVRANT VB N° (from OUVRANT VB values)
            worksheet.Cells[row, 6].Value = FormatForExcel(data.OUVVBValues);

            // Column 7: DAC Coffret CO²
            worksheet.Cells[row, 7].Value = FormatForExcel(data.DACValues);

            // Column 8: N° COFFRET DE RELAYAGE
            worksheet.Cells[row, 8].Value = FormatForExcel(data.CoffretRelayageValues);

            // Column 9: A.T. (ARRET CTA - Désenfumage)
            worksheet.Cells[row, 9].Value = FormatForExcel(data.ArretCTA2Values);

            // Column 10: N° ZC
            worksheet.Cells[row, 10].Value = string.IsNullOrEmpty(data.NZC) ? "" : data.NZC;

            // Column 11: N° DAS Porte Coupe-Feu (from PCF values)
            worksheet.Cells[row, 11].Value = FormatForExcel(data.PCFValues);

            // Column 12: N° DAS PCF Commun (from PCF DAS values)
            worksheet.Cells[row, 12].Value = FormatForExcel(data.PCFDASValues);

            // Column 13: CCF Commun (from CCF values)
            worksheet.Cells[row, 13].Value = FormatForExcel(data.CCFValues);

            // Column 14: NON STOP ASCENSEUR
            worksheet.Cells[row, 14].Value = FormatForExcel(data.NonStopAscValues);

            // Column 15: A.T. (ARRET CTA - Compartimentage)
            worksheet.Cells[row, 15].Value = FormatForExcel(data.ArretCTAValues);

            // Column 16: N° ZA
            worksheet.Cells[row, 16].Value = string.IsNullOrEmpty(data.NZA) ? "" : data.NZA;

            // Column 17: Alarme Générale Sélective
            worksheet.Cells[row, 17].Value = data.IsAlarmeGeneraleSelectiveChecked ? "X" : "";

            // Column 18: Temporisation UGA - Get from your form's UGA textbox
            worksheet.Cells[row, 18].Value = GetTemporisationUGAValue();

            // Column 19: Déverrouillage issues de secours
            worksheet.Cells[row, 19].Value = FormatForExcel(data.DevedeSecValues);

            // Column 20: Éclairage de sécurité
            worksheet.Cells[row, 20].Value = data.IsEclairageSecuriteChecked ? "X" : "";

            // Column 21: Remise en lumière / Arrêt des programme / Coupure sonorisation
            worksheet.Cells[row, 21].Value = FormatRemiseEnLumiereForExcel(data.RemiseEnLumiereValues);

            ApplyTemplateFormatting(worksheet, row);
        }

        private void FillManuSheetRow(ExcelWorksheet worksheet, int row, string zoneType, int zoneNumber, ZoneData data)
        {
            // MANU SHEET - Modified format as per your requirements

            // Column 1: UCMC / UCMC Compartimentage / UCMC Evacuation
            var ucmcParts = new List<string>();
            if (!string.IsNullOrWhiteSpace(data.UCMC)) ucmcParts.Add(data.UCMC);
            if (!string.IsNullOrWhiteSpace(data.UCMCCompartimentage)) ucmcParts.Add(data.UCMCCompartimentage);
            if (!string.IsNullOrWhiteSpace(data.UCMCEvacuation)) ucmcParts.Add(data.UCMCEvacuation);
            worksheet.Cells[row, 1].Value = string.Join(" / ", ucmcParts);

            // Column 3: ZFLabel / ZCLabel / ZALabel
            var labelParts = new List<string>();
            if (!string.IsNullOrWhiteSpace(data.ZFLabel)) labelParts.Add(data.ZFLabel);
            if (!string.IsNullOrWhiteSpace(data.ZCLabel)) labelParts.Add(data.ZCLabel);
            if (!string.IsNullOrWhiteSpace(data.ZALabel)) labelParts.Add(data.ZALabel);
            worksheet.Cells[row, 3].Value = string.Join(" / ", labelParts);


            // Column 3: N° ZF
            worksheet.Cells[row, 4].Value = string.IsNullOrEmpty(data.NZF) ? "" : data.NZF;

            // Column 4: VCF VH N° (from VH values)
            worksheet.Cells[row, 5].Value = FormatForExcel(data.VHValues);

            // Column 5: VCF VB N° (from VB values)
            worksheet.Cells[row, 6].Value = FormatForExcel(data.VBValues);

            // Column 6: VCF OUVRANT VB N° (from OUVRANT VB values)
            worksheet.Cells[row, 7].Value = FormatForExcel(data.OUVVBValues);

            // Column 7: DAC Coffret CO²
            worksheet.Cells[row, 8].Value = FormatForExcel(data.DACValues);

            // Column 8: N° COFFRET DE RELAYAGE
            worksheet.Cells[row, 9].Value = FormatForExcel(data.CoffretRelayageValues);

            // Column 9: A.T. (ARRET CTA - Désenfumage)
            worksheet.Cells[row, 10].Value = FormatForExcel(data.ArretCTA2Values);

            // Column 10: N° ZC
            worksheet.Cells[row, 11].Value = string.IsNullOrEmpty(data.NZC) ? "" : data.NZC;

            // Column 11: N° DAS Porte Coupe-Feu (from PCF values)
            worksheet.Cells[row, 12].Value = FormatForExcel(data.PCFValues);

            // Column 12: N° DAS PCF Commun (from PCF DAS values)
            worksheet.Cells[row, 13].Value = FormatForExcel(data.PCFDASValues);

            // Column 13: CCF Commun (from CCF values)
            worksheet.Cells[row, 14].Value = FormatForExcel(data.CCFValues);

            // Column 14: NON STOP ASCENSEUR
            worksheet.Cells[row, 15].Value = FormatForExcel(data.NonStopAscValues);

            // Column 15: A.T. (ARRET CTA - Compartimentage)
            worksheet.Cells[row, 16].Value = FormatForExcel(data.ArretCTAValues);

            // Column 16: N° ZA
            worksheet.Cells[row, 17].Value = string.IsNullOrEmpty(data.NZA) ? "" : data.NZA;

            // Column 17: Alarme Générale Sélective
            worksheet.Cells[row, 18].Value = data.IsAlarmeGeneraleSelectiveChecked ? "X" : "";

            // Column 18: Temporisation UGA - Get from your form's UGA textbox
            worksheet.Cells[row, 19].Value = GetTemporisationUGAValue();

            // Column 19: Déverrouillage issues de secours
            worksheet.Cells[row, 20].Value = data.IsDevedeSecChecked ? "X" : "";

            // Column 20: Éclairage de sécurité
            worksheet.Cells[row, 21].Value = data.IsEclairageSecuriteChecked ? "X" : "";

            // Column 21: Remise en lumière / Arrêt des programme / Coupure sonorisation
            worksheet.Cells[row, 22].Value = FormatRemiseEnLumiereForExcel(data.RemiseEnLumiereValues);

            ApplyTemplateFormatting(worksheet, row);
        }
        

        private string GetTemporisationUGAValue()
        {
            // This should get the UGA value from your form
            // Assuming you have a TextBox for UGA temporisation
            // You need to add this control to your XAML and get its value here

            // For now, return empty or get from your form's UGA textbox
            // Example: return UGATextBox?.Text ?? "";
            return Temporisation.Text; // Replace with actual value
        }

        private string FormatForExcel(string values)
        {
            if (string.IsNullOrEmpty(values))
                return "";

            // Clean up the values for Excel - convert "1 2 3" to "1, 2, 3" if needed
            return values.Trim();
        }

        private string FormatRemiseEnLumiereForExcel(string remiseValues)
        {
            if (string.IsNullOrEmpty(remiseValues))
                return "";

            // Format the remise en lumière values
            var values = remiseValues.Split(';');
            if (values.Length == 2)
            {
                return $"{values[0].Trim()} / {values[1].Trim()}";
            }

            return remiseValues.Replace(";", " / ").Trim();
        }

        private void ApplyTemplateFormatting(ExcelWorksheet worksheet, int row)
        {
            // Apply borders to match template style
            for (int col = 1; col <= 22; col++)
            {
                var cell = worksheet.Cells[row, col];

                // Apply thin border if not already present
                if (cell.Style.Border.Top.Style == ExcelBorderStyle.None)
                {
                    cell.Style.Border.BorderAround(ExcelBorderStyle.Thin);
                }

                // Center align for specific columns (checkboxes and numbers)
                if (col == 9 || col == 15 || col == 17 || col == 19 || col == 20 || col == 21)
                {
                    cell.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    cell.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                }

                // Right align for numeric columns (zone numbers, etc.)
                if (col == 1 || col == 3 || col == 10 || col == 16)
                {
                    cell.Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                }
            }
        }

        private string CombineTextBoxValues(TextBox[] textBoxes)
        {
            if (textBoxes == null) return "";

            List<string> values = new List<string>();

            foreach (var textBox in textBoxes)
            {
                if (textBox != null && !string.IsNullOrWhiteSpace(textBox.Text))
                {
                    values.Add(textBox.Text.Trim());
                }
            }

            return string.Join("-", values);
        }

        private void SetTextBoxValues(TextBox[] textBoxes, string combinedValue)
        {
            if (textBoxes == null || string.IsNullOrEmpty(combinedValue))
            {
                // Clear all textboxes if no value
                foreach (var tb in textBoxes)
                {
                    if (tb != null) tb.Text = "";
                }
                return;
            }

            var values = combinedValue.Split(new[] { '-' }, StringSplitOptions.RemoveEmptyEntries);

            // Clear all first
            foreach (var tb in textBoxes)
            {
                if (tb != null) tb.Text = "";
            }

            // Then set values
            for (int i = 0; i < Math.Min(textBoxes.Length, values.Length); i++)
            {
                if (textBoxes[i] != null)
                    textBoxes[i].Text = values[i];
            }
        }

        private void LoadFormDataFromFile()
        {
            try
            {
                string projectDir = AppDomain.CurrentDomain.BaseDirectory;
                string filePath = Path.Combine(projectDir, CONFIG_FILE_NAME);

                if (File.Exists(filePath))
                {
                    var lines = File.ReadAllLines(filePath);
                    var data = ParseFormData(lines);

                    if (data.ContainsKey("ZDA")) ZDATextBox.Text = data["ZDA"];
                    if (data.ContainsKey("ZDM")) ZDMTextBox.Text = data["ZDM"];
                    if (data.ContainsKey("ZA")) ZATextBox.Text = data["ZA"];
                    if (data.ContainsKey("ZC")) ZCTextBox.Text = data["ZC"];
                    if (data.ContainsKey("ZF")) ZFTextBox.Text = data["ZF"];
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur chargement données: {ex.Message}", "Erreur",
                              MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private Dictionary<string, string> ParseFormData(string[] lines)
        {
            var data = new Dictionary<string, string>();

            foreach (var line in lines)
            {
                if (line.Contains(":"))
                {
                    var parts = line.Split(new[] { ':' }, 2);
                    if (parts.Length == 2)
                    {
                        var key = parts[0].Trim();
                        var value = parts[1].Trim();

                        if (key == "ZDA" || key == "ZDM" || key == "ZA" || key == "ZC" || key == "ZF")
                        {
                            data[key] = value;
                        }
                    }
                }
            }

            return data;
        }

        private void TextBox_GotFocus(object sender, RoutedEventArgs e)
        {
            if (sender is TextBox tb)
                tb.CaretIndex = tb.Text.Length;
        }

        private void TextBox_PreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            if (sender is TextBox tb && !tb.IsKeyboardFocused)
            {
                e.Handled = true;
                tb.Focus();
                tb.CaretIndex = tb.Text.Length;
            }
        }
        private void _indexComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (e.AddedItems.Count == 0) return;

            var selectedItem = _indexComboBox.SelectedItem as ComboBoxItem;
            if (selectedItem != null)
            {
                string newIndex = selectedItem.Content.ToString();

                // Save current index data
                SaveCurrentIndexData();

                // Switch to new index
                SwitchToIndex(newIndex);
            }
        }

        private void SaveCurrentIndexData()
        {
            try
            {
                // Save current zone data first
                SaveCurrentZoneData();

                // Note: zoneDataCache is a reference to the dictionary in indexDataCache,
                // so we don't need to manually copy it back. 
                // We ensure the Index property is updated for all cached items.
                if (zoneDataCache != null)
                {
                    foreach (var data in zoneDataCache.Values)
                    {
                        data.Index = currentIndex;
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving index data: {ex.Message}");
            }
        }

        private void SwitchToIndex(string newIndex)
        {
            // Store current index
            currentIndex = newIndex;

            // Load zone data cache for new index
            if (indexDataCache == null) 
            {
                 indexDataCache = new Dictionary<string, Dictionary<int, ZoneData>>();
            }

            if (indexDataCache.ContainsKey(newIndex))
            {
                zoneDataCache = indexDataCache[newIndex];
            }
            else
            {
                zoneDataCache = new Dictionary<int, ZoneData>();
                indexDataCache[newIndex] = zoneDataCache;
            }

            // Reset current zone number to 1 
            currentNumber = 1;

            UpdateUI();
        }
        // Add method to get all zone data for PVRT
        public List<ZoneDataForPVRT> GetAllZoneDataForPVRT()
        {
            var zoneDataList = new List<ZoneDataForPVRT>();

            if (zoneDataCache == null) return zoneDataList;

            // Sort by flat global number
            var sortedZones = zoneDataCache
                .OrderBy(kvp => kvp.Key)
                .ToList();

            // Convert to PVRT format
            foreach (var kvp in sortedZones)
            {
                var zone = kvp.Value;
                string zoneTypeNumber = $"{zone.ZoneType}{zone.ZoneNumber:D2}";

                // Format NZA, NZC, NZF with leading zeros
                string nza = FormatZoneNumber(zone.NZA);
                string nzc = FormatZoneNumber(zone.NZC);
                string nzf = FormatZoneNumber(zone.NZF);

                zoneDataList.Add(new ZoneDataForPVRT
                {
                    ColumnIndex = zoneDataList.Count + 1, // 1-based index for grid columns
                    ZoneTypeNumber = zoneTypeNumber,
                    ZoneLabel = zone.ZoneLabel ?? "",
                    NZA = nza,
                    NZC = nzc,
                    NZF = nzf,
                    RawZoneData = zone
                });
            }

            return zoneDataList;
        }
        private string FormatZoneNumber(string zoneNumber)
        {
            if (string.IsNullOrEmpty(zoneNumber)) return "01";

            // Remove any non-numeric characters
            string numbers = new string(zoneNumber.Where(char.IsDigit).ToArray());

            if (int.TryParse(numbers, out int num))
            {
                return num.ToString("D2"); // Format as two digits
            }

            return "01";
        }
        public (int zdaCount, int zdmCount) GetZoneCounts()
        {
            int zda = 0;
            int zdm = 0;

            if (zoneDataCache != null)
            {
                zda = zoneDataCache.Values.Count(z => z.ZoneType == "ZDA");
                zdm = zoneDataCache.Values.Count(z => z.ZoneType == "ZDM");
            }

            return (zda, zdm);
        }

        private void RegisterDesenfumageButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(NZFTextBox.Text))
            {
                MessageBox.Show("Veuillez entrer un nom de préréglage dans N°ZF (NZFTextBox).", "Nom manquant", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var preset = new ZFPreset
            {
                Name = NZFTextBox.Text.Trim(),
                UCMC = UCMCTextBox?.Text ?? "",
                Label = ZFLabelTextBox?.Text ?? "",
                IsVHChecked = VHCheckBox?.IsChecked ?? false,
                VHValues = CombineTextBoxValues(new[] { VHTextBox1, VHTextBox2, VHTextBox3, VHTextBox4, VHTextBox5 }),
                IsVBChecked = VBCheckBox?.IsChecked ?? false,
                VBValues = CombineTextBoxValues(new[] { VBTextBox1, VBTextBox2, VBTextBox3, VBTextBox4, VBTextBox5 }),
                IsOUVVBChecked = OUVVBCheckBox?.IsChecked ?? false,
                OUVVBValues = CombineTextBoxValues(new[] { OUVVBTextBox1, OUVVBTextBox2, OUVVBTextBox3, OUVVBTextBox4, OUVVBTextBox5 }),
                IsOUVVHChecked = OUVVHCheckBox?.IsChecked ?? false,
                OUVVHValues = CombineTextBoxValues(new[] { OUVVHTextBox1, OUVVHTextBox2, OUVVHTextBox3, OUVVHTextBox4, OUVVHTextBox5 }),
                IsDACChecked = DACCheckBox?.IsChecked ?? false,
                DACValues = CombineTextBoxValues(new[] { DACTextBox1, DACTextBox2, DACTextBox3, DACTextBox4, DACTextBox5 }),
                IsCoffretRelayageChecked = CoffretRelayageCheckBox?.IsChecked ?? false,
                CoffretRelayageValues = CombineTextBoxValues(new[] { CoffretRelayageTextBox1, CoffretRelayageTextBox2, CoffretRelayageTextBox3, CoffretRelayageTextBox4, CoffretRelayageTextBox5 }),
                IsArretCTAChecked1 = ArretCTACheckBox1?.IsChecked ?? false,
                ArretCTA2Values = CombineTextBoxValues(new[] { ArretCTA2TextBox1, ArretCTA2TextBox2, ArretCTA2TextBox3, ArretCTA2TextBox4, ArretCTA2TextBox5 })
            };

            // Update or Add
            var existingIndex = zfPresets.FindIndex(p => p.Name.Equals(preset.Name, StringComparison.OrdinalIgnoreCase));
            if (existingIndex >= 0)
            {
                zfPresets[existingIndex] = preset;
            }
            else
            {
                zfPresets.Add(preset);
            }

            SaveZFPresets();
            RefreshNZFComboBox();
            NZFComboBox.SelectedItem = NZFComboBox.Items.Cast<string>().FirstOrDefault(i => i == preset.Name);
            
            MessageBox.Show("Préréglage enregistré avec succès !", "Succès", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void DeleteDesenfumageButton_Click(object sender, RoutedEventArgs e)
        {
            string selectedPreset = NZFComboBox.SelectedItem as string;
            if (string.IsNullOrEmpty(selectedPreset))
            {
                MessageBox.Show("Veuillez sélectionner un préréglage à supprimer.", "Aucune sélection", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var boxResult = MessageBox.Show($"Êtes-vous sûr de vouloir supprimer le préréglage '{selectedPreset}' ?", "Confirmer la suppression", MessageBoxButton.YesNo, MessageBoxImage.Question);
            if (boxResult == MessageBoxResult.Yes)
            {
                zfPresets.RemoveAll(p => p.Name == selectedPreset);
                SaveZFPresets();
                RefreshNZFComboBox();
                MessageBox.Show("Préréglage supprimé.", "Succès", MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }

        private void LoadZFPresets()
        {
            zfPresets.Clear();
            string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ZF_PRESETS_FILE);

            if (File.Exists(filePath))
            {
                try
                {
                    var lines = File.ReadAllLines(filePath);
                    foreach (var line in lines)
                    {
                        var parts = line.Split('|');
                        if (parts.Length >= 15) // Basic check
                        {
                            zfPresets.Add(new ZFPreset
                            {
                                Name = parts[0],
                                UCMC = parts[1],
                                Label = parts[2],
                                IsVHChecked = bool.Parse(parts[3]),
                                VHValues = parts[4],
                                IsVBChecked = bool.Parse(parts[5]),
                                VBValues = parts[6],
                                IsOUVVBChecked = bool.Parse(parts[7]),
                                OUVVBValues = parts[8],
                                IsOUVVHChecked = bool.Parse(parts[9]),
                                OUVVHValues = parts[10],
                                IsDACChecked = bool.Parse(parts[11]),
                                DACValues = parts[12],
                                IsCoffretRelayageChecked = bool.Parse(parts[13]),
                                CoffretRelayageValues = parts[14],
                                IsArretCTAChecked1 = parts.Length > 15 ? bool.Parse(parts[15]) : false,
                                ArretCTA2Values = parts.Length > 16 ? parts[16] : ""
                            });
                        }
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"Error loading ZF presets: {ex.Message}");
                }
            }
            RefreshNZFComboBox();
        }

        private void SaveZFPresets()
        {
            string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ZF_PRESETS_FILE);
            try
            {
                var lines = new List<string>();
                foreach (var p in zfPresets)
                {
                    lines.Add($"{p.Name}|{p.UCMC}|{p.Label}|{p.IsVHChecked}|{p.VHValues}|{p.IsVBChecked}|{p.VBValues}|{p.IsOUVVBChecked}|{p.OUVVBValues}|{p.IsOUVVHChecked}|{p.OUVVHValues}|{p.IsDACChecked}|{p.DACValues}|{p.IsCoffretRelayageChecked}|{p.CoffretRelayageValues}|{p.IsArretCTAChecked1}|{p.ArretCTA2Values}");
                }
                File.WriteAllLines(filePath, lines);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Erreur lors de la sauvegarde des préréglages: {ex.Message}", "Erreur", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void RefreshNZFComboBox()
        {
            if (NZFComboBox == null) return;
            
            isLoading = true; // Prevent event firing during refresh
            string currentSelection = NZFComboBox.SelectedItem as string;
            
            NZFComboBox.Items.Clear();
            foreach (var preset in zfPresets)
            {
                NZFComboBox.Items.Add(preset.Name);
            }

            if (currentSelection != null && zfPresets.Any(p => p.Name == currentSelection))
            {
                NZFComboBox.SelectedItem = currentSelection;
            }
            
            isLoading = false;
        }

        private void ApplyZFPreset()
        {
            if (isLoading) return;

            string selectedName = NZFComboBox.SelectedItem as string;
            if (string.IsNullOrEmpty(selectedName)) return;

            var preset = zfPresets.FirstOrDefault(p => p.Name == selectedName);
            if (preset != null)
            {
                isLoading = true; // Prevent individual field change events during batch update

                if (NZFTextBox != null) NZFTextBox.Text = preset.Name;
                if (UCMCTextBox != null) UCMCTextBox.Text = preset.UCMC;
                if (ZFLabelTextBox != null) ZFLabelTextBox.Text = preset.Label;

                if (VHCheckBox != null) VHCheckBox.IsChecked = preset.IsVHChecked;
                SetTextBoxValues(new[] { VHTextBox1, VHTextBox2, VHTextBox3, VHTextBox4, VHTextBox5 }, preset.VHValues);

                if (VBCheckBox != null) VBCheckBox.IsChecked = preset.IsVBChecked;
                SetTextBoxValues(new[] { VBTextBox1, VBTextBox2, VBTextBox3, VBTextBox4, VBTextBox5 }, preset.VBValues);

                if (OUVVBCheckBox != null) OUVVBCheckBox.IsChecked = preset.IsOUVVBChecked;
                SetTextBoxValues(new[] { OUVVBTextBox1, OUVVBTextBox2, OUVVBTextBox3, OUVVBTextBox4, OUVVBTextBox5 }, preset.OUVVBValues);

                if (OUVVHCheckBox != null) OUVVHCheckBox.IsChecked = preset.IsOUVVHChecked;
                SetTextBoxValues(new[] { OUVVHTextBox1, OUVVHTextBox2, OUVVHTextBox3, OUVVHTextBox4, OUVVHTextBox5 }, preset.OUVVHValues);

                if (DACCheckBox != null) DACCheckBox.IsChecked = preset.IsDACChecked;
                SetTextBoxValues(new[] { DACTextBox1, DACTextBox2, DACTextBox3, DACTextBox4, DACTextBox5 }, preset.DACValues);

                if (CoffretRelayageCheckBox != null) CoffretRelayageCheckBox.IsChecked = preset.IsCoffretRelayageChecked;
                SetTextBoxValues(new[] { CoffretRelayageTextBox1, CoffretRelayageTextBox2, CoffretRelayageTextBox3, CoffretRelayageTextBox4, CoffretRelayageTextBox5 }, preset.CoffretRelayageValues);
                
                if (ArretCTACheckBox1 != null) ArretCTACheckBox1.IsChecked = preset.IsArretCTAChecked1;
                SetTextBoxValues(new[] { ArretCTA2TextBox1, ArretCTA2TextBox2, ArretCTA2TextBox3, ArretCTA2TextBox4, ArretCTA2TextBox5 }, preset.ArretCTA2Values);

                isLoading = false;
            }
        }

        private void RegisterCompartimentageButton_Click(object sender, RoutedEventArgs e)
        {
             if (string.IsNullOrWhiteSpace(NZCTextBox.Text))
            {
                MessageBox.Show("Veuillez entrer un nom de préréglage dans N°ZC (NZCTextBox).", "Nom manquant", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var preset = new ZCPreset
            {
                Name = NZCTextBox.Text.Trim(),
                UCMC = UCMCCompartimentageTextBox?.Text ?? "",
                Label = ZCLabelTextBox?.Text ?? "",
                IsPCFChecked = PCFCheckBox?.IsChecked ?? false,
                PCFValues = CombineTextBoxValues(new[] { PCFTextBox1, PCFTextBox2, PCFTextBox3, PCFTextBox4, PCFTextBox5 }),
                IsPCFDASChecked = PCFDASCheckBox?.IsChecked ?? false,
                PCFDASValues = CombineTextBoxValues(new[] { PCFDASTextBox1, PCFDASTextBox2, PCFDASTextBox3, PCFDASTextBox4, PCFDASTextBox5 }),
                IsCCFChecked = CCFCheckBox?.IsChecked ?? false,
                CCFValues = CombineTextBoxValues(new[] { CCFTextBox1, CCFTextBox2, CCFTextBox3, CCFTextBox4, CCFTextBox5 }),
                IsNonStopAscChecked = NonStopAscCheckBox?.IsChecked ?? false,
                NonStopAscValues = CombineTextBoxValues(new[] { NonStopAscTextBox1, NonStopAscTextBox2, NonStopAscTextBox3, NonStopAscTextBox4, NonStopAscTextBox5 }),
                IsArretCTAChecked = ArretCTACheckBox?.IsChecked ?? false,
                ArretCTAValues = CombineTextBoxValues(new[] { ArretCTATextBox1, ArretCTATextBox2, ArretCTATextBox3, ArretCTATextBox4, ArretCTATextBox5 })
            };

            // Update or Add
            var existingIndex = zcPresets.FindIndex(p => p.Name.Equals(preset.Name, StringComparison.OrdinalIgnoreCase));
            if (existingIndex >= 0)
            {
                zcPresets[existingIndex] = preset;
            }
            else
            {
                zcPresets.Add(preset);
            }

            SaveZCPresets();
            RefreshNZCComboBox();
            NZCComboBox.SelectedItem = NZCComboBox.Items.Cast<string>().FirstOrDefault(i => i == preset.Name);
            
            MessageBox.Show("Préréglage Compartimentage enregistré !", "Succès", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void DeleteCompartimentageButton_Click(object sender, RoutedEventArgs e)
        {
            string selectedPreset = NZCComboBox.SelectedItem as string;
            if (string.IsNullOrEmpty(selectedPreset))
            {
                MessageBox.Show("Veuillez sélectionner un préréglage à supprimer.", "Aucune sélection", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (MessageBox.Show($"Supprimer le préréglage '{selectedPreset}' ?", "Confirmation", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
            {
                zcPresets.RemoveAll(p => p.Name == selectedPreset);
                SaveZCPresets();
                RefreshNZCComboBox();
                MessageBox.Show("Préréglage supprimé.", "Succès", MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }

        private void LoadZCPresets()
        {
            zcPresets.Clear();
            string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ZC_PRESETS_FILE);
            if (File.Exists(filePath))
            {
                try
                {
                    var lines = File.ReadAllLines(filePath);
                    foreach (var line in lines)
                    {
                        var parts = line.Split('|');
                        if (parts.Length >= 11)
                        {
                            zcPresets.Add(new ZCPreset
                            {
                                Name = parts[0],
                                UCMC = parts[1],
                                Label = parts[2],
                                IsPCFChecked = bool.Parse(parts[3]),
                                PCFValues = parts[4],
                                IsPCFDASChecked = bool.Parse(parts[5]),
                                PCFDASValues = parts[6],
                                IsCCFChecked = bool.Parse(parts[7]),
                                CCFValues = parts[8],
                                IsNonStopAscChecked = bool.Parse(parts[9]),
                                NonStopAscValues = parts[10],
                                IsArretCTAChecked = parts.Length > 11 ? bool.Parse(parts[11]) : false,
                                ArretCTAValues = parts.Length > 12 ? parts[12] : ""
                            });
                        }
                    }
                }
                catch (Exception ex) { Debug.WriteLine($"Error loading ZC presets: {ex.Message}"); }
            }
            RefreshNZCComboBox();
        }

        private void SaveZCPresets()
        {
            string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ZC_PRESETS_FILE);
            try
            {
                var lines = zcPresets.Select(p => $"{p.Name}|{p.UCMC}|{p.Label}|{p.IsPCFChecked}|{p.PCFValues}|{p.IsPCFDASChecked}|{p.PCFDASValues}|{p.IsCCFChecked}|{p.CCFValues}|{p.IsNonStopAscChecked}|{p.NonStopAscValues}|{p.IsArretCTAChecked}|{p.ArretCTAValues}").ToList();
                File.WriteAllLines(filePath, lines);
            }
            catch (Exception ex) { MessageBox.Show($"Erreur sauvegarde ZC: {ex.Message}"); }
        }

        private void RefreshNZCComboBox()
        {
            if (NZCComboBox == null) return;
            isLoading = true;
            string current = NZCComboBox.SelectedItem as string;
            NZCComboBox.Items.Clear();
            foreach (var p in zcPresets) NZCComboBox.Items.Add(p.Name);
            if (current != null && zcPresets.Any(p => p.Name == current)) NZCComboBox.SelectedItem = current;
            isLoading = false;
        }

        private void ApplyZCPreset()
        {
            if (isLoading) return;
            string name = NZCComboBox.SelectedItem as string;
            if (string.IsNullOrEmpty(name)) return;
            var preset = zcPresets.FirstOrDefault(p => p.Name == name);
            if (preset != null)
            {
                isLoading = true;
                if (NZCTextBox != null) NZCTextBox.Text = preset.Name;
                if (UCMCCompartimentageTextBox != null) UCMCCompartimentageTextBox.Text = preset.UCMC;
                if (ZCLabelTextBox != null) ZCLabelTextBox.Text = preset.Label;

                if (PCFCheckBox != null) PCFCheckBox.IsChecked = preset.IsPCFChecked;
                SetTextBoxValues(new[] { PCFTextBox1, PCFTextBox2, PCFTextBox3, PCFTextBox4, PCFTextBox5 }, preset.PCFValues);

                if (PCFDASCheckBox != null) PCFDASCheckBox.IsChecked = preset.IsPCFDASChecked;
                SetTextBoxValues(new[] { PCFDASTextBox1, PCFDASTextBox2, PCFDASTextBox3, PCFDASTextBox4, PCFDASTextBox5 }, preset.PCFDASValues);

                if (CCFCheckBox != null) CCFCheckBox.IsChecked = preset.IsCCFChecked;
                SetTextBoxValues(new[] { CCFTextBox1, CCFTextBox2, CCFTextBox3, CCFTextBox4, CCFTextBox5 }, preset.CCFValues);

                if (NonStopAscCheckBox != null) NonStopAscCheckBox.IsChecked = preset.IsNonStopAscChecked;
                SetTextBoxValues(new[] { NonStopAscTextBox1, NonStopAscTextBox2, NonStopAscTextBox3, NonStopAscTextBox4, NonStopAscTextBox5 }, preset.NonStopAscValues);

                if (ArretCTACheckBox != null) ArretCTACheckBox.IsChecked = preset.IsArretCTAChecked;
                SetTextBoxValues(new[] { ArretCTATextBox1, ArretCTATextBox2, ArretCTATextBox3, ArretCTATextBox4, ArretCTATextBox5 }, preset.ArretCTAValues);
                isLoading = false;
            }
        }

        private void RegisterEvacuationButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(NZATextBox.Text))
            {
                MessageBox.Show("Veuillez entrer un nom de préréglage dans N°ZA (NZATextBox).", "Nom manquant", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var preset = new ZAPreset
            {
                Name = NZATextBox.Text.Trim(),
                UCMC = UCMCEvacuationTextBox?.Text ?? "",
                Label = ZALabelTextBox?.Text ?? "",
                IsAlarmeGeneraleChecked = AlarmeGeneraleCheckBox?.IsChecked ?? false,
                IsAlarmeGeneraleSelectiveChecked = AlarmeGeneraleSelectiveCheckBox?.IsChecked ?? false,
                IsDevedeSecChecked = DevedeSecCheckBox?.IsChecked ?? false,
                DevedeSecValues = CombineTextBoxValues(new[] { DevedeSecTextBox1, DevedeSecTextBox2, DevedeSecTextBox3, DevedeSecTextBox4, DevedeSecTextBox5 }),
                IsEclairageSecuriteChecked = EclairageSecuriteCheckBox?.IsChecked ?? false,
                IsRemiseEnLumiereChecked = RemiseEnLumiereCheckBox?.IsChecked ?? false,
                RemiseEnLumiereValue = RemiseEnLumiereTextBox1?.Text ?? "",
                IsRemiseEnLumiereChecked1 = RemiseEnLumiereCheckBox1?.IsChecked ?? false,
                RemiseEnLumiereValue1 = RemiseEnLumiereTextBox2?.Text ?? "",
                IsRemiseEnLumiereChecked2 = RemiseEnLumiereCheckBox2?.IsChecked ?? false,
                RemiseEnLumiereValue2 = RemiseEnLumiereTextBox3?.Text ?? ""
            };

            var existingIndex = zaPresets.FindIndex(p => p.Name.Equals(preset.Name, StringComparison.OrdinalIgnoreCase));
            if (existingIndex >= 0) zaPresets[existingIndex] = preset;
            else zaPresets.Add(preset);

            SaveZAPresets();
            RefreshNZAComboBox();
            NZAComboBox.SelectedItem = NZAComboBox.Items.Cast<string>().FirstOrDefault(i => i == preset.Name);
            
            MessageBox.Show("Préréglage Evacuation enregistré !", "Succès", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void DeleteEvacuationButton_Click(object sender, RoutedEventArgs e)
        {
             string selectedPreset = NZAComboBox.SelectedItem as string;
            if (string.IsNullOrEmpty(selectedPreset))
            {
                MessageBox.Show("Veuillez sélectionner un préréglage à supprimer.", "Aucune sélection", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (MessageBox.Show($"Supprimer le préréglage '{selectedPreset}' ?", "Confirmation", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
            {
                zaPresets.RemoveAll(p => p.Name == selectedPreset);
                SaveZAPresets();
                RefreshNZAComboBox();
                MessageBox.Show("Préréglage supprimé.", "Succès", MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }

        private void LoadZAPresets()
        {
            zaPresets.Clear();
            string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ZA_PRESETS_FILE);
            if (File.Exists(filePath))
            {
                try
                {
                    var lines = File.ReadAllLines(filePath);
                    foreach (var line in lines)
                    {
                        var parts = line.Split('|');
                        if (parts.Length >= 13)
                        {
                            zaPresets.Add(new ZAPreset
                            {
                                Name = parts[0],
                                UCMC = parts[1],
                                Label = parts[2],
                                IsAlarmeGeneraleChecked = bool.Parse(parts[3]),
                                IsAlarmeGeneraleSelectiveChecked = bool.Parse(parts[4]),
                                IsDevedeSecChecked = bool.Parse(parts[5]),
                                DevedeSecValues = parts[6],
                                IsEclairageSecuriteChecked = bool.Parse(parts[7]),
                                IsRemiseEnLumiereChecked = bool.Parse(parts[8]),
                                RemiseEnLumiereValue = parts[9],
                                IsRemiseEnLumiereChecked1 = bool.Parse(parts[10]),
                                RemiseEnLumiereValue1 = parts[11],
                                IsRemiseEnLumiereChecked2 = bool.Parse(parts[12]),
                                RemiseEnLumiereValue2 = parts.Length > 13 ? parts[13] : ""
                            });
                        }
                    }
                }
                catch (Exception ex) { Debug.WriteLine($"Error loading ZA presets: {ex.Message}"); }
            }
            RefreshNZAComboBox();
        }

        private void SaveZAPresets()
        {
            string filePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ZA_PRESETS_FILE);
            try
            {
                var lines = zaPresets.Select(p => $"{p.Name}|{p.UCMC}|{p.Label}|{p.IsAlarmeGeneraleChecked}|{p.IsAlarmeGeneraleSelectiveChecked}|{p.IsDevedeSecChecked}|{p.DevedeSecValues}|{p.IsEclairageSecuriteChecked}|{p.IsRemiseEnLumiereChecked}|{p.RemiseEnLumiereValue}|{p.IsRemiseEnLumiereChecked1}|{p.RemiseEnLumiereValue1}|{p.IsRemiseEnLumiereChecked2}|{p.RemiseEnLumiereValue2}").ToList();
                File.WriteAllLines(filePath, lines);
            }
            catch (Exception ex) { MessageBox.Show($"Erreur sauvegarde ZA: {ex.Message}"); }
        }

        private void RefreshNZAComboBox()
        {
            if (NZAComboBox == null) return;
            isLoading = true;
            string current = NZAComboBox.SelectedItem as string;
            NZAComboBox.Items.Clear();
            foreach (var p in zaPresets) NZAComboBox.Items.Add(p.Name);
            if (current != null && zaPresets.Any(p => p.Name == current)) NZAComboBox.SelectedItem = current;
            isLoading = false;
        }

        private void ApplyZAPreset()
        {
            if (isLoading) return;
            string name = NZAComboBox.SelectedItem as string;
            if (string.IsNullOrEmpty(name)) return;
            var preset = zaPresets.FirstOrDefault(p => p.Name == name);
            if (preset != null)
            {
                isLoading = true;
                if (NZATextBox != null) NZATextBox.Text = preset.Name;
                if (UCMCEvacuationTextBox != null) UCMCEvacuationTextBox.Text = preset.UCMC;
                if (ZALabelTextBox != null) ZALabelTextBox.Text = preset.Label;

                if (AlarmeGeneraleCheckBox != null) AlarmeGeneraleCheckBox.IsChecked = preset.IsAlarmeGeneraleChecked;
                if (AlarmeGeneraleSelectiveCheckBox != null) AlarmeGeneraleSelectiveCheckBox.IsChecked = preset.IsAlarmeGeneraleSelectiveChecked;

                if (DevedeSecCheckBox != null) DevedeSecCheckBox.IsChecked = preset.IsDevedeSecChecked;
                 SetTextBoxValues(new[] { DevedeSecTextBox1, DevedeSecTextBox2, DevedeSecTextBox3, DevedeSecTextBox4, DevedeSecTextBox5 }, preset.DevedeSecValues);

                if (EclairageSecuriteCheckBox != null) EclairageSecuriteCheckBox.IsChecked = preset.IsEclairageSecuriteChecked;

                if (RemiseEnLumiereCheckBox != null) RemiseEnLumiereCheckBox.IsChecked = preset.IsRemiseEnLumiereChecked;
                if (RemiseEnLumiereTextBox1 != null) RemiseEnLumiereTextBox1.Text = preset.RemiseEnLumiereValue;

                if (RemiseEnLumiereCheckBox1 != null) RemiseEnLumiereCheckBox1.IsChecked = preset.IsRemiseEnLumiereChecked1;
                if (RemiseEnLumiereTextBox2 != null) RemiseEnLumiereTextBox2.Text = preset.RemiseEnLumiereValue1;

                if (RemiseEnLumiereCheckBox2 != null) RemiseEnLumiereCheckBox2.IsChecked = preset.IsRemiseEnLumiereChecked2;
                if (RemiseEnLumiereTextBox3 != null) RemiseEnLumiereTextBox3.Text = preset.RemiseEnLumiereValue2;

                isLoading = false;
            }
        }

       
    }

    public class ZoneData
    {
        public string Index { get; set; } = "Indice A"; // Add this property

        // Keep all existing properties...
        public string ZoneType { get; set; }
        public int ZoneNumber { get; set; }
        public string ZoneLabel { get; set; }
        public string ModificationDate { get; set; }


        // Désenfumage
        public string NZF { get; set; }
        public string ZFLabel { get; set; }
        public string VHValues { get; set; }
        public string VBValues { get; set; }
        public string OUVVBValues { get; set; }
        public string DACValues { get; set; }
        public string CoffretRelayageValues { get; set; }
        public string ArretCTA2Values { get; set; }
        public string UCMC { get; set; }
        public string NZFComboValue { get; set; }

        // Compartimentage
        public string NZC { get; set; }
        public string ZCLabel { get; set; }
        public string PCFValues { get; set; }
        public string PCFDASValues { get; set; }
        public string CCFValues { get; set; }
        public string NonStopAscValues { get; set; }
        public string ArretCTAValues { get; set; }
        public string UCMCCompartimentage { get; set; }
        public string NZCComboValue { get; set; }

        // Evacuation
        public string NZA { get; set; }
        public string ZALabel { get; set; }
        public string DevedeSecValues { get; set; }
        public string RemiseEnLumiereValues { get; set; }
        public string UCMCEvacuation { get; set; }
        public string NZAComboValue { get; set; }

        // Checkbox states
        public bool IsVHChecked { get; set; }
        public bool IsVBChecked { get; set; }
        public bool IsOUVVBChecked { get; set; }
        public bool IsOUVVHChecked { get; set; }
        public bool IsDACChecked { get; set; }
        public bool IsCoffretRelayageChecked { get; set; }
        public bool IsArretCTAChecked1 { get; set; }
        public bool IsPCFChecked { get; set; }
        public bool IsPCFDASChecked { get; set; }
        public bool IsCCFChecked { get; set; }
        public bool IsNonStopAscChecked { get; set; }
        public bool IsArretCTAChecked { get; set; }
        public bool IsAlarmeGeneraleChecked { get; set; }
        public bool IsAlarmeGeneraleSelectiveChecked { get; set; }
        public bool IsDevedeSecChecked { get; set; }
        public bool IsEclairageSecuriteChecked { get; set; }
        public bool IsRemiseEnLumiereChecked { get; set; }
        public bool IsRemiseEnLumiereChecked1 { get; set; }
        public bool IsRemiseEnLumiereChecked2 { get; set; }
    }

    public class ZFPreset
    {
        public string Name { get; set; }
        public string UCMC { get; set; }
        public string Label { get; set; }
        public bool IsVHChecked { get; set; }
        public string VHValues { get; set; }
        public bool IsVBChecked { get; set; }
        public string VBValues { get; set; }
        public bool IsOUVVBChecked { get; set; }
        public string OUVVBValues { get; set; }
        public bool IsOUVVHChecked { get; set; }
        public string OUVVHValues { get; set; }
        public bool IsDACChecked { get; set; }
        public string DACValues { get; set; }
        public bool IsCoffretRelayageChecked { get; set; }
        public string CoffretRelayageValues { get; set; }
        public bool IsArretCTAChecked1 { get; set; }
        public string ArretCTA2Values { get; set; }
    }

    public class ZCPreset
    {
        public string Name { get; set; }
        public string UCMC { get; set; }
        public string Label { get; set; }
        public bool IsPCFChecked { get; set; }
        public string PCFValues { get; set; }
        public bool IsPCFDASChecked { get; set; }
        public string PCFDASValues { get; set; }
        public bool IsCCFChecked { get; set; }
        public string CCFValues { get; set; }
        public bool IsNonStopAscChecked { get; set; }
        public string NonStopAscValues { get; set; }
        public bool IsArretCTAChecked { get; set; }
        public string ArretCTAValues { get; set; }
    }

    public class ZAPreset
    {
        public string Name { get; set; }
        public string UCMC { get; set; }
        public string Label { get; set; }
        public bool IsAlarmeGeneraleChecked { get; set; }
        public bool IsAlarmeGeneraleSelectiveChecked { get; set; }
        public bool IsDevedeSecChecked { get; set; }
        public string DevedeSecValues { get; set; }
        public bool IsEclairageSecuriteChecked { get; set; }
        public bool IsRemiseEnLumiereChecked { get; set; }
        public string RemiseEnLumiereValue { get; set; }
        public bool IsRemiseEnLumiereChecked1 { get; set; }
        public string RemiseEnLumiereValue1 { get; set; }
        public bool IsRemiseEnLumiereChecked2 { get; set; }
        public string RemiseEnLumiereValue2 { get; set; }
    }

}
// Add this class to store zone data for PVRT
public class ZoneDataForPVRT
{
    public int ColumnIndex { get; set; }  // 1-based index for grid column
    public string ZoneTypeNumber { get; set; }  // e.g., "ZDA01"
    public string ZoneLabel { get; set; }       // e.g., "RDC CIRCULATION ACCUEIL"
    public string NZA { get; set; }            // e.g., "01"
    public string NZC { get; set; }            // e.g., "01"
    public string NZF { get; set; }            // e.g., "01"
    public ZoneData RawZoneData { get; set; }  // Original zone data
}