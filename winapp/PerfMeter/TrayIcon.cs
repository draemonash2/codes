using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using static PerfMeter.Native;

namespace PerfMeter;

/// <summary>
/// Notification-area icon (raw Shell_NotifyIcon, no WinForms). Mouse events arrive at
/// the owner window as <see cref="CallbackMessage"/> with the mouse message in lParam.
/// </summary>
internal sealed unsafe class TrayIcon : IDisposable
{
    public const uint CallbackMessage = WM_APP + 1;
    private const uint IconId = 1;
    private const string Glyph = "\uE9D9"; // chart glyph (Segoe MDL2 Assets), as in app.ico
    private static readonly Color Accent = Color.FromArgb(0x6E, 0xAA, 0xFF);

    private readonly IntPtr _hwnd;
    private IntPtr _hIcon;
    private bool _added;

    public TrayIcon(IntPtr hwnd, string tip)
    {
        _hwnd = hwnd;
        _hIcon = CreateGlyphIcon();
        Tip = tip;
        Add();
    }

    public string Tip { get; }

    /// <summary>Adds the icon (also used to restore it after Explorer restarts).</summary>
    public void Add()
    {
        var d = NewData();
        d.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP;
        d.uCallbackMessage = CallbackMessage;
        d.hIcon = _hIcon;
        int n = Math.Min(Tip.Length, 127);
        for (int i = 0; i < n; i++) d.szTip[i] = Tip[i];
        d.szTip[n] = '\0';
        _added = Shell_NotifyIconW(NIM_ADD, &d) != 0;
    }

    private NOTIFYICONDATAW NewData()
    {
        NOTIFYICONDATAW d = default;
        d.cbSize = (uint)sizeof(NOTIFYICONDATAW);
        d.hWnd = _hwnd;
        d.uID = IconId;
        return d;
    }

    private static IntPtr CreateGlyphIcon()
    {
        const int size = 32;
        using var bmp = new Bitmap(size, size);
        using (var g = Graphics.FromImage(bmp))
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            g.Clear(Color.Transparent);
            using var font = new Font("Segoe MDL2 Assets", 24f, FontStyle.Regular, GraphicsUnit.Pixel);
            using var brush = new SolidBrush(Accent);
            using var sf = new StringFormat
            {
                Alignment = StringAlignment.Center,
                LineAlignment = StringAlignment.Center,
            };
            g.DrawString(Glyph, font, brush, new RectangleF(0, 1, size, size), sf);
        }
        return bmp.GetHicon();
    }

    public void Dispose()
    {
        if (_added)
        {
            var d = NewData();
            Shell_NotifyIconW(NIM_DELETE, &d);
            _added = false;
        }
        if (_hIcon != IntPtr.Zero)
        {
            DestroyIcon(_hIcon);
            _hIcon = IntPtr.Zero;
        }
    }
}
