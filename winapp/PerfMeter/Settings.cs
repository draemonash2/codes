using System;
using System.Globalization;
using System.IO;
using static PerfMeter.Native;

namespace PerfMeter;

/// <summary>
/// Window placement and options, kept in %APPDATA%\PerfMeter\settings.ini.
/// Position is in physical (virtual-screen) pixels; size is in DIPs so it survives
/// moving between monitors with different scaling.
/// </summary>
internal sealed unsafe class Settings
{
    public const int Unset = int.MinValue;

    public int Left = Unset, Top = Unset;
    public double Width, Height; // DIP; 0 = default
    public bool Topmost;

    private static string FilePath
    {
        get
        {
            var dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "PerfMeter");
            Directory.CreateDirectory(dir);
            return Path.Combine(dir, "settings.ini");
        }
    }

    public static Settings Load()
    {
        var s = new Settings();
        try
        {
            string file = FilePath;
            if (!File.Exists(file)) return s;
            if (int.TryParse(Read(file, "Left"), out int l)) s.Left = l;
            if (int.TryParse(Read(file, "Top"), out int t)) s.Top = t;
            double.TryParse(Read(file, "Width"), NumberStyles.Float, CultureInfo.InvariantCulture, out s.Width);
            double.TryParse(Read(file, "Height"), NumberStyles.Float, CultureInfo.InvariantCulture, out s.Height);
            s.Topmost = Read(file, "Topmost") == "1";
        }
        catch { }
        return s;
    }

    public void Save()
    {
        try
        {
            string file = FilePath;
            Write(file, "Left", Left.ToString(CultureInfo.InvariantCulture));
            Write(file, "Top", Top.ToString(CultureInfo.InvariantCulture));
            Write(file, "Width", Width.ToString("0.#", CultureInfo.InvariantCulture));
            Write(file, "Height", Height.ToString("0.#", CultureInfo.InvariantCulture));
            Write(file, "Topmost", Topmost ? "1" : "0");
        }
        catch { }
    }

    private static string Read(string file, string key)
    {
        char* buf = stackalloc char[64];
        uint n = GetPrivateProfileStringW("Window", key, "", buf, 64, file);
        return new string(buf, 0, (int)n);
    }

    private static void Write(string file, string key, string value) =>
        WritePrivateProfileStringW("Window", key, value, file);
}
