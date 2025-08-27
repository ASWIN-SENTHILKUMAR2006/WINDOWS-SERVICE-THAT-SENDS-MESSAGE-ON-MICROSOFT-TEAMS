using System.IO;

public static class FileLogger
{

    //private static readonly string LogDirectory = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Logs");
    private static readonly string LogDirectory = @"C:\Users\ASWIN S\Desktop\WorkingDirectory\Teams_Msg_Service";
    private static readonly string LogFile = Path.Combine(LogDirectory, $"log_{DateTime.Now:yyyyMMdd}.txt");

    static FileLogger()
    {
        if (!Directory.Exists(LogDirectory))
            Directory.CreateDirectory(LogDirectory);
    }

    public static void Log(string message)
    {
        string entry = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} | {message}";
        File.AppendAllLines(LogFile, new[] { entry });
    }

    public static void LogError(string message, Exception ex)
    {
        string entry = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} | ❌ ERROR: {message}\n{ex}";
        File.AppendAllLines(LogFile, new[] { entry });
    }
}