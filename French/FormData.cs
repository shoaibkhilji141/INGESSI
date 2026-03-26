using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace French
{
    public class FormData
    {
        public string DocumentText { get; set; }
        public string WorkProgramText { get; set; }
        public string NewTextBoxText { get; set; }
        public string DateText { get; set; }
        
        public string PresentationText { get; set; }
        public string RegulationText1 { get; set; }
        public string RegulationText2 { get; set; }
        public string EstablishmentType { get; set; }
        public string SecondaryActivity { get; set; }
        public bool HasSleepingRooms { get; set; }
        public string SSICategory { get; set; }
        public string ZoneType { get; set; }
        public Dictionary<string, int> ZoneCounts { get; set; }
        public Dictionary<string, bool> CheckboxStates { get; set; }
        public Dictionary<string, string> CheckboxTexts { get; set; }

        public FormData()
        {
            ZoneCounts = new Dictionary<string, int>();
            CheckboxStates = new Dictionary<string, bool>();
            CheckboxTexts = new Dictionary<string, string>();
        }
    }
}
