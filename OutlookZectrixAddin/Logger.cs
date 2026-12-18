
using System;
using System.IO;
using System.Text;

public static class Logger
{
    private static readonly object LockObj = new object();

    // 获取插件所在目录
    private static readonly string BaseDirectory =
        Path.GetDirectoryName(
            typeof(Logger).Assembly.Location
        );

    // 日志目录
    private static readonly string LogDirectory =
        Path.Combine(BaseDirectory, "Logs");

    /// <summary>
    /// 写入日志
    /// </summary>
    public static void Write(string message)
    {
        try
        {
            lock (LockObj)
            {
                if (!Directory.Exists(LogDirectory))
                {
                    Directory.CreateDirectory(LogDirectory);
                }

                string fileName =
                    DateTime.Now.ToString("yyyy-MM-dd") + ".log";

                string filePath =
                    Path.Combine(LogDirectory, fileName);

                string log =
                    $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff}] {message}";

                File.AppendAllText(
                    filePath,
                    log + Environment.NewLine,
                    Encoding.UTF8
                );
            }
        }
        catch (Exception ex)
        {
            System.Diagnostics.Debug.WriteLine(
                "日志写入失败：" + ex.Message
            );
        }
    }

    /// <summary>
    /// 记录异常
    /// </summary>
    public static void Error(string message, Exception ex)
    {
        Write($"{message}{Environment.NewLine}{ex}");
    }
}
