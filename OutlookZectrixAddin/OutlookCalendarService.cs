

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Outlook = Microsoft.Office.Interop.Outlook;
namespace OutlookZectrixAddin
{
    public class CalendarEventInfo
    {
        public string Subject { get; set; }

        public string EntryID { get; set; }

        public string GlobalAppointmentID { get; set; }

        public DateTime Start { get; set; }

        public DateTime End { get; set; }

        public string Location { get; set; }

        public bool ReminderSet { get; set; }

        public bool IsRecurring { get; set; }

        // 是否经过 Snooze
        public bool IsSnoozed { get; set; }

        // 原始提醒时间
        public DateTime OriginalReminderDate { get; set; }

        // 当前下一次提醒时间
        public DateTime NextReminderDate { get; set; }
    }

    public class OutlookCalendarService
    {
        private readonly Outlook.Application _app;

        public OutlookCalendarService(Outlook.Application app)
        {
            _app = app ?? throw new ArgumentNullException(nameof(app));
        }

        /// <summary>
        /// 获取今天和明天需要触发的 Outlook 日历提醒。
        /// 包含经过 Snooze 的提醒。
        /// </summary>
        public List<CalendarEventInfo> GetTodayAndTomorrowReminders()
        {
            var result = new List<CalendarEventInfo>();

            Outlook.Reminders reminders = null;

            try
            {
                reminders = _app.Reminders;

                DateTime today = DateTime.Today;
                DateTime startDate = today;
                DateTime endDate = today.AddDays(2);

                // 获取当前提醒数量
                int count = reminders.Count;

                for (int i = 1; i <= count; i++)
                {
                    Outlook.Reminder reminder = null;
                    object item = null;

                    try
                    {
                        reminder = reminders[i];

                        // 当前下一次提醒时间
                        DateTime nextReminderDate =reminder.NextReminderDate;

                        // 筛选今天和明天
                        if (nextReminderDate < startDate ||
                            nextReminderDate >= endDate)
                        {
                            continue;
                        }

                        // 获取对应 Outlook 项目
                        item = reminder.Item;

                        // 只处理日历事件
                        Outlook.AppointmentItem appointment =
                            item as Outlook.AppointmentItem;

                        if (appointment == null)
                            continue;

                        DateTime originalReminderDate =
                            reminder.OriginalReminderDate;

                        // 判断是否经过 Snooze
                        bool isSnoozed =
                            nextReminderDate != originalReminderDate;

                        var info = new CalendarEventInfo
                        {
                            Subject = appointment.Subject,

                            EntryID = appointment.EntryID,

                            GlobalAppointmentID =
                                appointment.GlobalAppointmentID,

                            Start = appointment.Start,

                            End = appointment.End,

                            Location = appointment.Location,

                            ReminderSet = appointment.ReminderSet,

                            IsRecurring = appointment.IsRecurring,

                            IsSnoozed = isSnoozed,

                            OriginalReminderDate =
                                originalReminderDate,

                            NextReminderDate =
                                nextReminderDate
                        };

                        result.Add(info);

                        Debug.WriteLine(
                            $"Subject: {info.Subject}, " +
                            $"Start: {info.Start:yyyy-MM-dd HH:mm}, " +
                            $"NextReminder: {info.NextReminderDate:yyyy-MM-dd HH:mm}, " +
                            $"OriginalReminder: {info.OriginalReminderDate:yyyy-MM-dd HH:mm}, " +
                            $"IsRecurring: {info.IsRecurring}, " +
                            $"IsSnoozed: {info.IsSnoozed}"
                        );
                    }
                    catch (System.Exception ex)
                    {
                        Debug.WriteLine(
                            $"读取第 {i} 个 Reminder 失败：{ex.Message}"
                        );
                    }
                    finally
                    {
                        // Reminder.Item 返回的 COM 对象只释放一次
                        if (item != null && Marshal.IsComObject(item))
                        {
                            Marshal.ReleaseComObject(item);
                        }

                        if (reminder != null &&
                            Marshal.IsComObject(reminder))
                        {
                            Marshal.ReleaseComObject(reminder);
                        }
                    }
                }
            }
            catch (System.Exception ex)
            {
                Debug.WriteLine(
                    $"获取 Outlook Reminders 失败：{ex.Message}"
                );

                throw;
            }
            finally
            {
                if (reminders != null &&
                    Marshal.IsComObject(reminders))
                {
                    Marshal.ReleaseComObject(reminders);
                }
            }

            return result;
        }
    }
}