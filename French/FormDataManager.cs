using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace French
{
    public static class FormDataManager
    {
        private static Dictionary<string, FormData> indexData = new Dictionary<string, FormData>();

        public static void SaveData(string index, FormData data)
        {
            if (indexData.ContainsKey(index))
            {
                indexData[index] = data;
            }
            else
            {
                indexData.Add(index, data);
            }
        }

        public static FormData LoadData(string index)
        {
            if (indexData.ContainsKey(index))
            {
                return indexData[index];
            }
            else
            {
                return new FormData(); // Return empty form data
            }
        }

        public static bool HasData(string index)
        {
            return indexData.ContainsKey(index);
        }
    }
}
