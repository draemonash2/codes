using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using static PerfMeter.Native;

namespace PerfMeter;

/// <summary>
/// The widget: a borderless, per-pixel-alpha (layered) Win32 window drawn with GDI+.
/// Dark rounded card with a soft drop shadow, right-edge drag handle, resizable edges,
/// right-click menu, tray icon, hidden from the taskbar and Alt+Tab.
/// </summary>
internal sealed unsafe class MainWindow : IDisposable
{
    public const string ClassName = "PerfMeter.Widget";
    public const uint WM_APP_SHOW = WM_APP + 2;
    private const string Title = "Perf Meter";
    private const uint WM_SETCURSOR = 0x0020;

    // ---- Layout (DIPs): 12 px shadow margin, 16 px corner radius, 16 px drag strip on
    // the right edge, 14 px resize band.
    private const float Margin = 12, Radius = 16, Strip = 16, ResizeBand = 14;
    private const float PadLeft = 14, PadTop = 12, PadRight = 4, PadBottom = 12;
    private const float RowGap = 8, GraphTextGap = 12, GraphRadius = 5;
    private const float MinRowH = 52, DefaultRowH = 62; // a GPU row holds 3 text lines
    // TextMinW fits "12.7/15.4 GB (82%)" at SubFontPx; MinWidth = margins + MinGraphW + TextMinW.
    private const float GraphAspect = 1.45f, MinGraphW = 50, TextMinW = 145;
    private const float DefaultWidth = 320, MinWidth = 265;
    private const float TitleFontPx = 18, SubFontPx = 14;
    private const float ShadowBlur = 5, ShadowOffset = 4, ShadowOpacity = 0.5f;
    private const int History = 60; // samples (= seconds) shown in each graph

    // ---- Palette
    private static readonly Color CCard = Color.FromArgb(0x1A, 0x1C, 0x22);
    private static readonly Color CSurface = Color.FromArgb(0x22, 0x25, 0x2E);
    private static readonly Color CTextPrimary = Color.FromArgb(0xF0, 0xF2, 0xF7);
    private static readonly Color CTextSecondary = Color.FromArgb(0x88, 0x90, 0xA4);
    private static readonly Color CCpu = Color.FromArgb(0x36, 0xC2, 0xD9);
    private static readonly Color CMem = Color.FromArgb(0x4F, 0x8E, 0xF7);
    private static readonly Color CGpu = Color.FromArgb(0xB5, 0x7B, 0xFF);

    // ---- Menu command ids
    private const int IdTaskManager = 1, IdTopmost = 2, IdExit = 3, IdToggle = 4;

    private sealed class Row
    {
        public string Title = "";
        public string? Detail;      // fixed second line (GPU name)
        public string Value = "--"; // live last line
        public Color Color;

        public readonly float[] Samples = new float[History];
        public int Count, Head;

        // layout (physical px)
        public RectangleF Graph;
        public GraphicsPath? GraphPath, BorderPath;
        public float TextX, TextY, TextW;
        public PointF[]? Line, Area;

        // DPI-dependent resources
        public Pen? LinePen, BorderPen;
        public Brush? AreaBrush;

        public void Push(double v)
        {
            if (double.IsNaN(v)) return;
            Samples[Head] = (float)v;
            Head = (Head + 1) % History;
            if (Count < History) Count++;
        }
    }

    private static MainWindow? s_instance;

    private IntPtr _hwnd;
    private readonly Settings _settings;
    private readonly CpuSensor _cpu = new();
    private readonly MemorySensor _mem = new();
    private readonly GpuSensor _gpu = new();
    private readonly Row[] _rows;
    private TrayIcon? _tray;
    private uint _taskbarCreatedMsg;
    private bool _timerOn;
    private int _ticks;

    // Debug snapshot mode (--snapshot): render off-screen, save a PNG, exit.
    private readonly string? _snapshotPath;
    private readonly int _snapshotTicks;
    private readonly uint _forcedDpi;

    // Drawing surfaces (rebuilt on size/DPI change)
    private int _w, _h;
    private uint _surfDpi;
    private float _s = 1;
    private IntPtr _memDC, _dib, _oldBmp, _bits;
    private Bitmap? _bmp;
    private Graphics? _g;
    private byte* _bg; // pre-rendered static layer (shadow, card, titles, graph wells)
    private RectangleF _card;

    // DPI-dependent shared resources
    private uint _resDpi;
    private readonly FontFamily _family = PickFontFamily();
    private Font? _titleFont, _subFont;
    private float _titleLH, _subLH;
    private readonly SolidBrush _cardBrush = new(CCard);
    private readonly SolidBrush _surfaceBrush = new(CSurface);
    private readonly SolidBrush _primaryBrush = new(CTextPrimary);
    private readonly SolidBrush _secondaryBrush = new(CTextSecondary);
    private readonly SolidBrush _dotBrush = new(Color.FromArgb(140, CTextSecondary));
    private readonly StringFormat _sf = new(StringFormat.GenericTypographic)
    {
        Trimming = StringTrimming.EllipsisCharacter,
        FormatFlags = StringFormatFlags.NoWrap,
    };

    public MainWindow(string? snapshotPath = null, uint snapshotDpi = 0, int snapshotTicks = 3)
    {
        s_instance = this;
        _snapshotPath = snapshotPath;
        _snapshotTicks = Math.Max(2, snapshotTicks);
        _forcedDpi = snapshotPath != null ? snapshotDpi : 0;
        _settings = Settings.Load();

        var rows = new List<Row>
        {
            new() { Title = "CPU", Color = CCpu },
            new() { Title = "メモリ", Color = CMem },
        };
        for (int i = 0; i < _gpu.Adapters.Count; i++)
            rows.Add(new Row { Title = $"GPU {i}", Detail = _gpu.Adapters[i].Name, Color = CGpu });
        _rows = rows.ToArray();

        CreateWidgetWindow();
    }

    private float MinHeight => 2 * Margin + PadTop + PadBottom + _rows.Length * MinRowH + (_rows.Length - 1) * RowGap;
    private float DefaultHeight => 2 * Margin + PadTop + PadBottom + _rows.Length * DefaultRowH + (_rows.Length - 1) * RowGap;

    private uint Dpi(IntPtr hwnd) => _forcedDpi != 0 ? _forcedDpi : GetDpiForWindow(hwnd);

    private static FontFamily PickFontFamily()
    {
        try { return new FontFamily("Meiryo UI"); }
        catch (ArgumentException) { return new FontFamily("Segoe UI"); }
    }

    // ================================================================ window setup

    private void CreateWidgetWindow()
    {
        IntPtr hInst = GetModuleHandleW(null);
        fixed (char* cls = ClassName)
        {
            WNDCLASSEXW wc = default;
            wc.cbSize = (uint)sizeof(WNDCLASSEXW);
            wc.lpfnWndProc = (IntPtr)(delegate* unmanaged<IntPtr, uint, IntPtr, IntPtr, IntPtr>)&WndProcThunk;
            wc.hInstance = hInst;
            wc.hCursor = LoadCursorW(IntPtr.Zero, (IntPtr)32512); // IDC_ARROW
            wc.lpszClassName = cls;
            RegisterClassExW(&wc);
        }

        var (x, y, wDip, hDip) = InitialPlacement();
        if (_snapshotPath != null) x = y = -30000; // never shown

        uint ex = WS_EX_LAYERED | WS_EX_TOOLWINDOW | (_settings.Topmost ? WS_EX_TOPMOST : 0);
        fixed (char* cls = ClassName)
        fixed (char* title = Title)
        {
            _hwnd = CreateWindowExW(ex, cls, title, WS_POPUP, x, y, 100, 100,
                IntPtr.Zero, IntPtr.Zero, hInst, IntPtr.Zero);
        }
        if (_hwnd == IntPtr.Zero)
            throw new InvalidOperationException("CreateWindowEx failed: " + Marshal.GetLastWin32Error());

        float s = Dpi(_hwnd) / 96f;
        SetWindowPos(_hwnd, IntPtr.Zero, x, y, Px(wDip, s), Px(hDip, s), SWP_NOZORDER | SWP_NOACTIVATE);

        if (_snapshotPath == null)
        {
            _taskbarCreatedMsg = RegisterWindowMessageW("TaskbarCreated");
            _tray = new TrayIcon(_hwnd, Title);
        }

        Sample();   // memory is immediate; CPU/GPU rates appear after the first tick
        Render();
        if (_snapshotPath == null) ShowWindow(_hwnd, SW_SHOWNOACTIVATE);
        StartTimer();
    }

    private (int x, int y, float wDip, float hDip) InitialPlacement()
    {
        float sys = GetDpiForSystem() / 96f;

        // 1) Saved placement, if still on a monitor.
        if (_settings.Left != Settings.Unset && _settings.Top != Settings.Unset &&
            IsOnScreen(_settings.Left, _settings.Top, sys))
        {
            // Keep the saved size, raised to the current minimum if it is smaller.
            float w = _settings.Width > 0 ? Math.Max((float)_settings.Width, MinWidth) : DefaultWidth;
            float h = _settings.Height > 0 ? Math.Max((float)_settings.Height, MinHeight) : DefaultHeight;
            return (_settings.Left, _settings.Top, w, h);
        }

        // 2) First launch: top-right corner of the primary monitor's work area.
        RECT origin = default;
        var mi = new MONITORINFO { cbSize = (uint)sizeof(MONITORINFO) };
        GetMonitorInfoW(MonitorFromRect(&origin, MONITOR_DEFAULTTOPRIMARY), &mi);
        return (mi.rcWork.Right - Px(DefaultWidth, sys) - Px(8, sys), mi.rcWork.Top + Px(8, sys),
            DefaultWidth, DefaultHeight);
    }

    // The card's top-left area must be on some monitor.
    private static bool IsOnScreen(int x, int y, float s)
    {
        var r = new RECT { Left = x + Px(40, s), Top = y + Px(20, s) };
        r.Right = r.Left + 1;
        r.Bottom = r.Top + 1;
        return MonitorFromRect(&r, MONITOR_DEFAULTTONULL) != IntPtr.Zero;
    }

    private static int Px(float dip, float scale) => (int)Math.Round(dip * scale);

    public void Run()
    {
        MSG msg;
        while (GetMessageW(&msg, IntPtr.Zero, 0, 0) > 0)
        {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    }

    // ================================================================ messages

    [UnmanagedCallersOnly]
    private static IntPtr WndProcThunk(IntPtr hwnd, uint msg, IntPtr wParam, IntPtr lParam)
    {
        try
        {
            var self = s_instance;
            if (self != null) return self.WndProc(hwnd, msg, wParam, lParam);
        }
        catch (Exception ex)
        {
            CrashLog.Write(ex);
        }
        return DefWindowProcW(hwnd, msg, wParam, lParam);
    }

    private IntPtr WndProc(IntPtr hwnd, uint msg, IntPtr wParam, IntPtr lParam)
    {
        if (_hwnd == IntPtr.Zero) _hwnd = hwnd; // messages sent during CreateWindowEx

        if (msg == _taskbarCreatedMsg && msg != 0)
        {
            _tray?.Add(); // Explorer restarted: put the tray icon back
            return IntPtr.Zero;
        }

        switch (msg)
        {
            case WM_NCHITTEST:
                return (IntPtr)HitTest(lParam);

            case WM_SETCURSOR:
                if (LoWord(lParam) == HTCAPTION)
                {
                    SetCursor(LoadCursorW(IntPtr.Zero, (IntPtr)32646)); // IDC_SIZEALL on the drag handle
                    return (IntPtr)1;
                }
                break;

            case WM_NCLBUTTONDBLCLK:
                return IntPtr.Zero; // no maximize on double-click

            case WM_SIZE:
                if ((long)wParam != 1) Render(); // not SIZE_MINIMIZED
                return IntPtr.Zero;

            case WM_GETMINMAXINFO:
            {
                float s = Dpi(hwnd) / 96f;
                var mmi = (MINMAXINFO*)lParam;
                mmi->ptMinTrackSize.X = Px(MinWidth, s);
                mmi->ptMinTrackSize.Y = Px(MinHeight, s);
                return IntPtr.Zero;
            }

            case WM_DPICHANGED:
            {
                var r = (RECT*)lParam;
                SetWindowPos(hwnd, IntPtr.Zero, r->Left, r->Top, r->Width, r->Height,
                    SWP_NOZORDER | SWP_NOACTIVATE);
                Render();
                return IntPtr.Zero;
            }

            case WM_EXITSIZEMOVE:
                SavePlacement();
                return IntPtr.Zero;

            case WM_TIMER:
                Tick();
                return IntPtr.Zero;

            case WM_CONTEXTMENU:
                ShowWindowMenu();
                return IntPtr.Zero;

            case TrayIcon.CallbackMessage:
                switch ((uint)LoWord(lParam))
                {
                    case WM_LBUTTONUP: ToggleVisible(); break;
                    case WM_RBUTTONUP: ShowTrayMenu(); break;
                }
                return IntPtr.Zero;

            case WM_APP_SHOW: // a second launch asks the running instance to show itself
                ShowWidget();
                return IntPtr.Zero;

            case WM_QUERYENDSESSION:
                return (IntPtr)1;

            case WM_ENDSESSION:
                if (wParam != IntPtr.Zero)
                {
                    SavePlacement();
                    _tray?.Dispose();
                }
                return IntPtr.Zero;

            case WM_CLOSE:
                DestroyWindow(hwnd);
                return IntPtr.Zero;

            case WM_DESTROY:
                SavePlacement();
                StopTimer();
                _tray?.Dispose(); // remove while the message pump is still alive (no ghost icon)
                PostQuitMessage(0);
                return IntPtr.Zero;
        }
        return DefWindowProcW(hwnd, msg, wParam, lParam);
    }

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern IntPtr SetCursor(IntPtr cursor);

    /// <summary>Edges resize; the right-edge strip moves the window; the rest is client.</summary>
    private int HitTest(IntPtr lParam)
    {
        RECT wr;
        GetWindowRect(_hwnd, &wr);
        float s = Dpi(_hwnd) / 96f;
        int x = LoWord(lParam) - wr.Left, y = HiWord(lParam) - wr.Top;
        int w = wr.Width, h = wr.Height;
        float b = ResizeBand * s;

        bool left = x < b, right = x >= w - b, top = y < b, bottom = y >= h - b;
        if (top && left) return HTTOPLEFT;
        if (top && right) return HTTOPRIGHT;
        if (bottom && left) return HTBOTTOMLEFT;
        if (bottom && right) return HTBOTTOMRIGHT;
        if (left) return HTLEFT;
        if (right) return HTRIGHT;
        if (top) return HTTOP;
        if (bottom) return HTBOTTOM;

        float m = Margin * s;
        if (x >= w - m - Strip * s && y >= m && y < h - m) return HTCAPTION;
        return HTCLIENT;
    }

    // ================================================================ behaviour

    private void StartTimer()
    {
        if (_timerOn) return;
        SetTimer(_hwnd, (UIntPtr)1, 1000, IntPtr.Zero);
        _timerOn = true;
    }

    private void StopTimer()
    {
        if (!_timerOn) return;
        KillTimer(_hwnd, (UIntPtr)1);
        _timerOn = false;
    }

    private void Tick()
    {
        Sample();
        Render();

        if (_snapshotPath != null)
        {
            if (_ticks + 1 >= _snapshotTicks)
            {
                _bmp?.Save(_snapshotPath, ImageFormat.Png);
                DestroyWindow(_hwnd);
                return;
            }
        }

        // Drop start-up-only pages once the steady state is reached.
        if (++_ticks == 3)
        {
            GC.Collect();
            TrimWorkingSet();
        }
    }

    private void ToggleVisible()
    {
        if (IsWindowVisible(_hwnd) != 0) HideWidget();
        else ShowWidget();
    }

    private void HideWidget()
    {
        ShowWindow(_hwnd, SW_HIDE);
        StopTimer(); // nothing is sampled or drawn while hidden
        TrimWorkingSet();
    }

    private void ShowWidget()
    {
        if (IsWindowVisible(_hwnd) == 0)
        {
            Sample();
            Render();
            ShowWindow(_hwnd, SW_SHOW);
            StartTimer();
        }
        SetForegroundWindow(_hwnd);
    }

    private void ShowWindowMenu()
    {
        IntPtr m = CreatePopupMenu();
        AppendMenuW(m, MF_STRING, IdTaskManager, "タスクマネージャーを開く");
        AppendMenuW(m, MF_STRING | (_settings.Topmost ? MF_CHECKED : 0), IdTopmost, "常に手前に表示");
        AppendMenuW(m, MF_SEPARATOR, UIntPtr.Zero, null);
        AppendMenuW(m, MF_STRING, IdExit, "終了");
        Execute(TrackMenu(m));
        DestroyMenu(m);
    }

    private void ShowTrayMenu()
    {
        IntPtr m = CreatePopupMenu();
        AppendMenuW(m, MF_STRING, IdToggle, "表示 / 非表示");
        AppendMenuW(m, MF_SEPARATOR, UIntPtr.Zero, null);
        AppendMenuW(m, MF_STRING, IdExit, "終了");
        Execute(TrackMenu(m));
        DestroyMenu(m);
    }

    private int TrackMenu(IntPtr menu)
    {
        POINT p;
        GetCursorPos(&p);
        SetForegroundWindow(_hwnd); // so the menu closes when clicking elsewhere
        int cmd = TrackPopupMenuEx(menu, TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_NONOTIFY, p.X, p.Y, _hwnd, IntPtr.Zero);
        PostMessageW(_hwnd, WM_NULL, IntPtr.Zero, IntPtr.Zero);
        return cmd;
    }

    private void Execute(int cmd)
    {
        switch (cmd)
        {
            case IdTaskManager:
                ShellExecuteW(_hwnd, null, "taskmgr.exe", null, null, SW_SHOWNORMAL);
                break;
            case IdTopmost:
                _settings.Topmost = !_settings.Topmost;
                SetWindowPos(_hwnd, _settings.Topmost ? HWND_TOPMOST : HWND_NOTOPMOST, 0, 0, 0, 0,
                    SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
                SavePlacement();
                break;
            case IdToggle:
                ToggleVisible();
                break;
            case IdExit:
                DestroyWindow(_hwnd);
                break;
        }
    }

    private void SavePlacement()
    {
        if (_hwnd == IntPtr.Zero || _snapshotPath != null) return;
        RECT r;
        if (GetWindowRect(_hwnd, &r) == 0 || r.Width <= 0) return;
        float s = Dpi(_hwnd) / 96f;
        _settings.Left = r.Left;
        _settings.Top = r.Top;
        _settings.Width = Math.Round(r.Width / s, 1);
        _settings.Height = Math.Round(r.Height / s, 1);
        _settings.Save();
    }

    // ================================================================ sampling

    private void Sample()
    {
        _cpu.Update();
        _mem.Update();
        _gpu.Update();

        var cpu = _rows[0];
        if (!double.IsNaN(_cpu.Usage))
        {
            cpu.Push(_cpu.Usage);
            cpu.Value = double.IsNaN(_cpu.SpeedGHz)
                ? $"{_cpu.Usage:0}%"
                : $"{_cpu.Usage:0}% {_cpu.SpeedGHz:0.00} GHz";
        }

        var mem = _rows[1];
        if (!double.IsNaN(_mem.Percent))
        {
            mem.Push(_mem.Percent);
            mem.Value = $"{_mem.UsedGB:0.0}/{_mem.TotalGB:0.0} GB ({_mem.Percent:0}%)";
        }

        for (int i = 0; i < _gpu.Adapters.Count; i++)
        {
            var a = _gpu.Adapters[i];
            var row = _rows[2 + i];
            if (double.IsNaN(a.Usage))
            {
                if (row.Count > 0) row.Value = "--";
                continue;
            }
            row.Push(a.Usage);
            row.Value = double.IsNaN(a.TemperatureC)
                ? $"{a.Usage:0}%"
                : $"{a.Usage:0}% ({a.TemperatureC:0} °C)";
        }
    }

    // ================================================================ rendering

    private void Render()
    {
        if (_hwnd == IntPtr.Zero) return;
        RECT wr;
        if (GetWindowRect(_hwnd, &wr) == 0) return;
        int w = wr.Width, h = wr.Height;
        if (w <= 0 || h <= 0) return;

        uint dpi = Dpi(_hwnd);
        if (w != _w || h != _h || dpi != _surfDpi || _g == null)
        {
            if (!RebuildSurfaces(w, h, dpi)) return;
        }

        long bytes = (long)w * h * 4;
        Buffer.MemoryCopy(_bg, (void*)_bits, bytes, bytes);
        DrawLive(_g!);
        _g!.Flush(FlushIntention.Sync);

        var size = new SIZE { Cx = w, Cy = h };
        var src = new POINT();
        var blend = new BLENDFUNCTION { BlendOp = 0, SourceConstantAlpha = 255, AlphaFormat = 1 }; // AC_SRC_ALPHA
        UpdateLayeredWindow(_hwnd, IntPtr.Zero, null, &size, _memDC, &src, 0, &blend, ULW_ALPHA);
    }

    private bool RebuildSurfaces(int w, int h, uint dpi)
    {
        FreeSurfaces();
        _w = w;
        _h = h;
        _surfDpi = dpi;
        _s = dpi / 96f;
        if (_resDpi != dpi) RebuildResources(dpi);
        Layout();

        if (_memDC == IntPtr.Zero) _memDC = CreateCompatibleDC(IntPtr.Zero);
        var bi = new BITMAPINFOHEADER
        {
            biSize = (uint)sizeof(BITMAPINFOHEADER),
            biWidth = w,
            biHeight = -h, // top-down
            biPlanes = 1,
            biBitCount = 32,
        };
        _dib = CreateDIBSection(_memDC, &bi, 0, out _bits, IntPtr.Zero, 0);
        if (_dib == IntPtr.Zero || _bits == IntPtr.Zero)
        {
            _dib = IntPtr.Zero;
            _w = _h = 0;
            return false;
        }
        _oldBmp = SelectObject(_memDC, _dib);

        // GDI+ draws straight into the DIB's memory (premultiplied BGRA, as ULW expects).
        _bmp = new Bitmap(w, h, w * 4, PixelFormat.Format32bppPArgb, _bits);
        _g = Graphics.FromImage(_bmp);
        Configure(_g);

        _bg = (byte*)NativeMemory.Alloc((nuint)((long)w * h * 4));
        BuildStaticLayer();
        return true;
    }

    private void FreeSurfaces()
    {
        _g?.Dispose();
        _g = null;
        _bmp?.Dispose();
        _bmp = null;
        if (_dib != IntPtr.Zero)
        {
            SelectObject(_memDC, _oldBmp);
            DeleteObject(_dib);
            _dib = IntPtr.Zero;
            _bits = IntPtr.Zero;
        }
        if (_bg != null)
        {
            NativeMemory.Free(_bg);
            _bg = null;
        }
    }

    private void RebuildResources(uint dpi)
    {
        float s = dpi / 96f;
        _resDpi = dpi;

        _titleFont?.Dispose();
        _subFont?.Dispose();
        _titleFont = new Font(_family, TitleFontPx * s, FontStyle.Regular, GraphicsUnit.Pixel);
        _subFont = new Font(_family, SubFontPx * s, FontStyle.Regular, GraphicsUnit.Pixel);
        _titleLH = LineHeight(TitleFontPx * s);
        _subLH = LineHeight(SubFontPx * s);

        float borderW = Math.Max(1f, MathF.Floor(s));
        foreach (var r in _rows)
        {
            r.LinePen?.Dispose();
            r.BorderPen?.Dispose();
            r.AreaBrush?.Dispose();
            r.LinePen = new Pen(r.Color, 1.3f * s) { LineJoin = LineJoin.Round };
            r.BorderPen = new Pen(Color.FromArgb(0x99, r.Color), borderW);
            r.AreaBrush = new SolidBrush(Color.FromArgb(0x40, r.Color));
        }
    }

    // Line advance for the font family at the given em size (pixels), tightened: Meiryo UI's
    // native spacing (1.27 em) leaves a wide gap; 1.18 em still clears descender + CJK height.
    private float LineHeight(float emPx)
    {
        const FontStyle st = FontStyle.Regular;
        float ratio = (float)_family.GetLineSpacing(st) / _family.GetEmHeight(st);
        return MathF.Round(emPx * Math.Min(ratio, 1.18f));
    }

    private static void Configure(Graphics g)
    {
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.PixelOffsetMode = PixelOffsetMode.Half;
        g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit; // grayscale AA (alpha-safe)
    }

    private void Layout()
    {
        float s = _s;
        float m = MathF.Round(Margin * s);
        _card = new RectangleF(m, m, _w - 2 * m, _h - 2 * m);

        float left = _card.Left + PadLeft * s;
        float top = _card.Top + PadTop * s;
        float right = _card.Right - (Strip + PadRight) * s;
        float bottom = _card.Bottom - PadBottom * s;

        int n = _rows.Length;
        float gap = RowGap * s;
        float rowH = Math.Max(1, (bottom - top - gap * (n - 1)) / n);
        float contentW = Math.Max(1, right - left);
        // Natural aspect, but keep a readable text column; never below a small minimum.
        float graphW = Math.Min(rowH * GraphAspect, contentW - (GraphTextGap + TextMinW) * s);
        graphW = Math.Max(graphW, Math.Min(MinGraphW * s, contentW * 0.5f));
        float borderW = Math.Max(1f, MathF.Floor(s));

        for (int i = 0; i < n; i++)
        {
            var r = _rows[i];
            float y = top + i * (rowH + gap);
            r.Graph = new RectangleF(MathF.Round(left), MathF.Round(y), MathF.Round(graphW),
                MathF.Round(y + rowH) - MathF.Round(y));

            r.GraphPath?.Dispose();
            r.BorderPath?.Dispose();
            r.GraphPath = RoundedRect(r.Graph, GraphRadius * s);
            var inner = r.Graph;
            inner.Inflate(-borderW / 2, -borderW / 2);
            r.BorderPath = RoundedRect(inner, GraphRadius * s - borderW / 2);

            r.TextX = MathF.Round(r.Graph.Right + GraphTextGap * s);
            r.TextW = Math.Max(1, right - r.TextX);
            int lines = r.Detail != null ? 3 : 2;
            float blockH = _titleLH + _subLH * (lines - 1);
            r.TextY = MathF.Round(y + (rowH - blockH) / 2);
        }
    }

    private static GraphicsPath RoundedRect(RectangleF r, float radius)
    {
        var p = new GraphicsPath();
        float d = Math.Min(radius * 2, Math.Min(r.Width, r.Height));
        if (d <= 0.5f)
        {
            p.AddRectangle(r);
            return p;
        }
        p.AddArc(r.X, r.Y, d, d, 180, 90);
        p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
        p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
        p.CloseFigure();
        return p;
    }

    /// <summary>Everything that only changes with size/DPI.</summary>
    private void BuildStaticLayer()
    {
        BuildShadow((uint*)_bg);

        using var bmp = new Bitmap(_w, _h, _w * 4, PixelFormat.Format32bppPArgb, (IntPtr)_bg);
        using var g = Graphics.FromImage(bmp);
        Configure(g);

        using (var card = RoundedRect(_card, Radius * _s))
            g.FillPath(_cardBrush, card);

        // Drag handle: three dots centred on the right-edge strip.
        float d = 3 * _s;
        float cx = _card.Right - Strip * _s / 2;
        float cy = _card.Top + _card.Height / 2;
        for (int i = -1; i <= 1; i++)
            g.FillEllipse(_dotBrush, cx - d / 2, cy + i * 7 * _s - d / 2, d, d);

        foreach (var r in _rows)
        {
            g.FillPath(_surfaceBrush, r.GraphPath!);
            g.DrawString(r.Title, _titleFont!, _primaryBrush,
                new RectangleF(r.TextX, r.TextY, r.TextW, _titleLH * 1.3f), _sf);
            if (r.Detail != null)
                g.DrawString(r.Detail, _subFont!, _secondaryBrush,
                    new RectangleF(r.TextX, r.TextY + _titleLH, r.TextW, _subLH * 1.3f), _sf);
        }
        g.Flush(FlushIntention.Sync);
    }

    /// <summary>
    /// Soft drop shadow of the card (offset down-right, box-blurred). Every pixel keeps
    /// alpha >= 2 so the whole window, margins included, stays hit-testable.
    /// </summary>
    private void BuildShadow(uint* px)
    {
        int w = _w, h = _h, n = w * h;
        float* a = (float*)NativeMemory.Alloc((nuint)n * sizeof(float));
        float* t = (float*)NativeMemory.Alloc((nuint)n * sizeof(float));
        try
        {
            float off = ShadowOffset * _s;
            float r = Radius * _s;
            float hw = _card.Width / 2, hh = _card.Height / 2;
            float cx = _card.X + hw + off, cy = _card.Y + hh + off;
            for (int y = 0; y < h; y++)
            {
                float qy = MathF.Abs(y + 0.5f - cy) - (hh - r);
                for (int x = 0; x < w; x++)
                {
                    float qx = MathF.Abs(x + 0.5f - cx) - (hw - r);
                    float ox = MathF.Max(qx, 0), oy = MathF.Max(qy, 0);
                    float dist = MathF.Sqrt(ox * ox + oy * oy) + MathF.Min(MathF.Max(qx, qy), 0) - r;
                    a[y * w + x] = Math.Clamp(0.5f - dist, 0f, 1f);
                }
            }

            int br = Math.Max(1, (int)MathF.Round(ShadowBlur * _s));
            for (int pass = 0; pass < 3; pass++) // 3 box passes ~ gaussian
            {
                BoxBlurH(a, t, w, h, br);
                BoxBlurV(t, a, w, h, br);
            }

            for (int i = 0; i < n; i++)
            {
                int alpha = (int)(a[i] * ShadowOpacity * 255f + 0.5f);
                px[i] = (uint)Math.Max(2, alpha) << 24; // premultiplied black
            }
        }
        finally
        {
            NativeMemory.Free(a);
            NativeMemory.Free(t);
        }
    }

    private static void BoxBlurH(float* src, float* dst, int w, int h, int r)
    {
        float inv = 1f / (2 * r + 1);
        for (int y = 0; y < h; y++)
        {
            float* s = src + y * w, d = dst + y * w;
            float sum = 0;
            for (int x = 0; x <= r && x < w; x++) sum += s[x];
            for (int x = 0; x < w; x++)
            {
                d[x] = sum * inv;
                int add = x + r + 1, rem = x - r;
                if (add < w) sum += s[add];
                if (rem >= 0) sum -= s[rem];
            }
        }
    }

    private static void BoxBlurV(float* src, float* dst, int w, int h, int r)
    {
        float inv = 1f / (2 * r + 1);
        for (int x = 0; x < w; x++)
        {
            float sum = 0;
            for (int y = 0; y <= r && y < h; y++) sum += src[y * w + x];
            for (int y = 0; y < h; y++)
            {
                dst[y * w + x] = sum * inv;
                int add = y + r + 1, rem = y - r;
                if (add < h) sum += src[add * w + x];
                if (rem >= 0) sum -= src[rem * w + x];
            }
        }
    }

    /// <summary>Per-second layer: graph lines, graph borders and the live values.</summary>
    private void DrawLive(Graphics g)
    {
        float step = 0;
        foreach (var r in _rows)
        {
            var gr = r.Graph;
            if (r.Count >= 2)
            {
                step = gr.Width / (History - 1);
                float inset = r.BorderPen!.Width;
                float top = gr.Top + inset + 1, bottom = gr.Bottom - inset;
                float span = bottom - top;

                if (r.Line?.Length != r.Count) r.Line = new PointF[r.Count];
                if (r.Area?.Length != r.Count + 2) r.Area = new PointF[r.Count + 2];
                var line = r.Line;
                var area = r.Area;
                for (int k = 0; k < r.Count; k++)
                {
                    int idx = (r.Head - r.Count + k + History) % History;
                    float v = Math.Clamp(r.Samples[idx], 0f, 100f);
                    line[k] = new PointF(gr.Right - (r.Count - 1 - k) * step, bottom - v / 100f * span);
                    area[k] = line[k];
                }
                area[r.Count] = new PointF(line[r.Count - 1].X, gr.Bottom);
                area[r.Count + 1] = new PointF(line[0].X, gr.Bottom);

                g.SetClip(r.GraphPath!);
                g.FillPolygon(r.AreaBrush!, area);
                g.DrawLines(r.LinePen!, line);
                g.ResetClip();
            }
            g.DrawPath(r.BorderPen!, r.BorderPath!);

            float y = r.TextY + _titleLH + (r.Detail != null ? _subLH : 0);
            g.DrawString(r.Value, _subFont!, _secondaryBrush,
                new RectangleF(r.TextX, y, r.TextW, _subLH * 1.3f), _sf);
        }
    }

    public void Dispose()
    {
        StopTimer();
        _tray?.Dispose();
        FreeSurfaces();
        if (_memDC != IntPtr.Zero)
        {
            DeleteDC(_memDC);
            _memDC = IntPtr.Zero;
        }
        _cpu.Dispose();
        _gpu.Dispose();
    }
}
