using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OutlookZectrixAddin
{
    public class Settings
    {
        public static string DeviceID { get; set; }
        public static string APIKey { get; set; }

       static string configKey = @"Software\ZectrixCalendarSync\";
        public static void Load()
        {
           
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(configKey))
            {
                if (key == null)
                {
                    Registry.CurrentUser.CreateSubKey(configKey);
                    return;
                }


                APIKey = key.GetValue("ZECTRIX_API_KEY")?.ToString();
                DeviceID = key.GetValue("ZECTRIX_DEVICE_ID")?.ToString();

                if (APIKey == null) APIKey = "";
                if (DeviceID == null) DeviceID = "";
            }
        }

        public static void Save()
        {
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(configKey,true))
            {
                key.SetValue("ZECTRIX_API_KEY", APIKey);
                key.SetValue("ZECTRIX_DEVICE_ID", DeviceID);
            }
        }
    }
}
