using Microsoft.Office.Tools.Ribbon;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace OutlookZectrixAddin
{
    public partial class Zectrix
    {
        private readonly SemaphoreSlim _semaphore = new SemaphoreSlim(1, 1);
        private void Ribbon1_Load(object sender, RibbonUIEventArgs e)
        {
            if (Settings.APIKey != null) this.apiKey.Text = Settings.APIKey;
            if(Settings.DeviceID!=null) this.deviceId.Text = Settings.DeviceID;
                  
        }

        private void apiKey_TextChanged(object sender, RibbonControlEventArgs e)
        {
            Settings.APIKey = this.apiKey.Text;
            Settings.Save();
        }

        private void deviceId_TextChanged(object sender, RibbonControlEventArgs e)
        {
            Settings.DeviceID = this.deviceId.Text;
            Settings.Save();
        }

        private async void sync_Click(object sender, RibbonControlEventArgs e)
        {
            bool triggerByGui = sender != null;
            StringBuilder log = new StringBuilder();
            if (!await _semaphore.WaitAsync(0))
                return;

            try
            {
                
                var events =Globals.ThisAddIn._calendarService.GetTodayAndTomorrowReminders();
                log.AppendLine($"Get {events.Count} events from calendar.");

                ZetrixAPI api = Globals.ThisAddIn._zetrixAPI;
                await api.GetExistingTodos(false);
                log.AppendLine($"Get {api.UidMap.Count} todos from Zectrix");

                int added = 0;
                List<string> eventIds = new List<string>();
                foreach (var item in events)
                {
                    eventIds.Add(item.EntryID);
                    if (api.UidMap.ContainsKey(item.EntryID))
                    {
                        continue;                    }
                    else
                    {
                        await api.CreateTodo(item);
                        added++;
                    }
                }
                log.AppendLine($"Add {added} todo items");

                int deled = 0;
                DateTime today = DateTime.Today;
                foreach (var todo in api.CompletedTodos)
                {
                    if (eventIds.Contains(todo.Uid)) continue;
                    var dueDate = DateTime.Parse(todo.DueDate);
                    if (dueDate <= today.AddDays(-1))
                    {
                        await api.DeleteTodo(todo);
                        deled++;
                    }
                }

                foreach (var todo in api.ExistingTodos)
                {
                    if (eventIds.Contains(todo.Uid)) continue;
                    var dueDate = DateTime.Parse(todo.DueDate);
                    if (dueDate <= today.AddDays(-2))
                    {
                        await api.DeleteTodo(todo);
                        deled++;
                    }
                }
                log.AppendLine($"Del {deled} todo items");

                if(added>0 || deled > 0) {
                    await api.GetExistingTodos(true);
                }

            }
            catch (Exception ex)
            {
                Logger.Write(ex.Message);
                Logger.Write(ex.StackTrace);
                Debug.WriteLine(ex);
            }
            finally
            {
                _semaphore.Release();
                if (triggerByGui)
                {
                    MessageBox.Show(log.ToString(),"log",MessageBoxButtons.OK);
                }
            }
        }

        private void syncTimer_Tick(object sender, EventArgs e)
        {
            sync_Click(null, null);
        }
    }
}
