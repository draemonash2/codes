using System;
using System.IO;
using System.Threading;
using static PerfMeter.Native;

namespace PerfMeter;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        // Debug aid: PerfMeter.exe --snapshot out.png [dpi] [seconds]
        // renders the widget off-screen with live data for a few seconds and saves it as a PNG.
        if (args.Length >= 2 && args[0] == "--snapshot")
        {
            uint dpi = args.Length >= 3 && uint.TryParse(args[2], out uint d) ? d : 0;
            int ticks = args.Length >= 4 && int.TryParse(args[3], out int t) ? t : 3;
            using var snap = new MainWindow(Path.GetFullPath(args[1]), dpi, ticks);
            snap.Run();
            return 0;
        }

        // Single instance: a second launch just brings the running widget back.
        using var mutex = new Mutex(true, @"Local\PerfMeter.SingleInstance", out bool created);
        if (!created)
        {
            IntPtr existing = FindWindowW(MainWindow.ClassName, null);
            if (existing != IntPtr.Zero)
                PostMessageW(existing, MainWindow.WM_APP_SHOW, IntPtr.Zero, IntPtr.Zero);
            return 0;
        }

        AppDomain.CurrentDomain.UnhandledException += (_, e) => CrashLog.Write(e.ExceptionObject);

        using var window = new MainWindow();
        window.Run();
        GC.KeepAlive(mutex);
        return 0;
    }
}

internal static class CrashLog
{
    public static void Write(object error)
    {
        try
        {
            File.AppendAllText(Path.Combine(Path.GetTempPath(), "PerfMeter_crash.txt"),
                $"{DateTime.Now}: {error}\n\n");
        }
        catch { }
    }
}
