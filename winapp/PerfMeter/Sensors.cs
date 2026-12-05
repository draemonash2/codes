using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using static PerfMeter.Native;

namespace PerfMeter;

/// <summary>
/// CPU usage and current clock, computed the way Task Manager does:
///   usage = \Processor Information(_Total)\% Processor Utility (capped at 100)
///   speed = Processor Frequency (nominal MHz) x % Processor Performance / 100
/// Falls back to GetSystemTimes (plain % processor time) if PDH is unavailable.
/// </summary>
internal sealed class CpuSensor : IDisposable
{
    private IntPtr _query, _cUtility, _cPerformance, _cFrequency;
    private readonly bool _pdh;
    private long _prevIdle, _prevTotal;

    /// <summary>0..100, or NaN until the second sample.</summary>
    public double Usage { get; private set; } = double.NaN;

    /// <summary>Current clock in GHz, or NaN if unknown.</summary>
    public double SpeedGHz { get; private set; } = double.NaN;

    public CpuSensor()
    {
        try
        {
            const string root = @"\Processor Information(_Total)\";
            if (PdhOpenQueryW(null, IntPtr.Zero, out _query) == 0 &&
                PdhAddEnglishCounterW(_query, root + "% Processor Utility", IntPtr.Zero, out _cUtility) == 0)
            {
                if (PdhAddEnglishCounterW(_query, root + "% Processor Performance", IntPtr.Zero, out _cPerformance) != 0)
                    _cPerformance = IntPtr.Zero;
                if (PdhAddEnglishCounterW(_query, root + "Processor Frequency", IntPtr.Zero, out _cFrequency) != 0)
                    _cFrequency = IntPtr.Zero;
                PdhCollectQueryData(_query); // first sample; rates need two
                _pdh = true;
            }
        }
        catch (DllNotFoundException) { }
        catch (EntryPointNotFoundException) { }

        if (!_pdh)
        {
            Dispose();
            if (GetSystemTimes(out long idle, out long kernel, out long user) != 0)
            {
                _prevIdle = idle;
                _prevTotal = kernel + user;
            }
        }
    }

    public void Update()
    {
        if (_pdh)
        {
            if (PdhCollectQueryData(_query) != 0) return;
            if (TryRead(_cUtility, out double util))
                Usage = Math.Clamp(util, 0, 100);
            if (TryRead(_cFrequency, out double mhz) && TryRead(_cPerformance, out double perf))
                SpeedGHz = mhz * perf / 100.0 / 1000.0;
            return;
        }

        // Fallback: % processor time from idle/kernel/user times (kernel includes idle).
        if (GetSystemTimes(out long idle, out long kernel, out long user) == 0) return;
        long total = kernel + user;
        long dTotal = total - _prevTotal, dIdle = idle - _prevIdle;
        if (_prevTotal != 0 && dTotal > 0)
            Usage = Math.Clamp(100.0 * (dTotal - dIdle) / dTotal, 0, 100);
        _prevTotal = total;
        _prevIdle = idle;
    }

    private static bool TryRead(IntPtr counter, out double value)
    {
        value = 0;
        if (counter == IntPtr.Zero) return false;
        if (PdhGetFormattedCounterValue(counter, PDH_FMT_DOUBLE | PDH_FMT_NOCAP100, out _, out var v) != 0)
            return false;
        if (v.CStatus > 1) return false; // PDH_CSTATUS_VALID_DATA (0) / NEW_DATA (1)
        value = v.doubleValue;
        return !double.IsNaN(value) && !double.IsInfinity(value);
    }

    public void Dispose()
    {
        if (_query != IntPtr.Zero)
        {
            PdhCloseQuery(_query);
            _query = IntPtr.Zero;
        }
    }
}

/// <summary>Physical memory in use (= total - available), as Task Manager shows it.</summary>
internal sealed unsafe class MemorySensor
{
    public double UsedGB { get; private set; }
    public double TotalGB { get; private set; }
    public double Percent { get; private set; } = double.NaN;

    public void Update()
    {
        MEMORYSTATUSEX m = default;
        m.dwLength = (uint)sizeof(MEMORYSTATUSEX);
        if (GlobalMemoryStatusEx(&m) == 0 || m.ullTotalPhys == 0) return;
        const double GB = 1024.0 * 1024.0 * 1024.0;
        ulong used = m.ullTotalPhys - m.ullAvailPhys;
        TotalGB = m.ullTotalPhys / GB;
        UsedGB = used / GB;
        Percent = 100.0 * used / m.ullTotalPhys;
    }
}

/// <summary>
/// GPU utilisation per physical adapter via D3DKMT (gdi32), the kernel graphics
/// statistics Task Manager is built on. Utilisation of an adapter = utilisation of its
/// busiest engine (node), which is what Task Manager's "GPU" figure shows.
/// </summary>
internal sealed unsafe class GpuSensor : IDisposable
{
    public sealed class Adapter
    {
        public uint Handle;
        public uint LuidLow;
        public int LuidHigh;
        public string Name = "GPU";
        public uint NodeCount;
        public long[] PrevRunning = Array.Empty<long>();
        public bool HasPrev;
        public bool HasTemperature;
        /// <summary>0..100, or NaN when unknown.</summary>
        public double Usage = double.NaN;
        /// <summary>°C, or NaN when the driver doesn't report it.</summary>
        public double TemperatureC = double.NaN;
    }

    // --- d3dkmthk.h values ---
    private const int KMTQAITYPE_ADAPTERREGISTRYINFO = 8;
    private const int KMTQAITYPE_ADAPTERTYPE = 15;
    private const int KMTQAITYPE_ADAPTERPERFDATA = 62;
    private const int KMTQAITYPE_DRIVER_DESCRIPTION = 65;
    private const int D3DKMT_QUERYSTATISTICS_ADAPTER = 0;
    private const int D3DKMT_QUERYSTATISTICS_NODE = 5;

    // D3DKMT_QUERYSTATISTICS (x64): Type@0, AdapterLuid@4, hProcess@16, QueryResult@24,
    // trailing query union@0x320, sizeof == 0x328 (C_ASSERT in d3dkmthk.h).
    private const int QS_Size = 0x328;
    private const int QS_ResultOffset = 24;
    private const int QS_QueryOffset = 0x320;

    [StructLayout(LayoutKind.Sequential)]
    private struct D3DKMT_ADAPTERINFO
    {
        public uint hAdapter;
        public uint LuidLow;
        public int LuidHigh;
        public uint NumOfSources;
        public int bPrecisePresentRegionsPreferred;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct D3DKMT_ENUMADAPTERS2
    {
        public uint NumAdapters;
        public D3DKMT_ADAPTERINFO* pAdapters;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct D3DKMT_QUERYADAPTERINFO
    {
        public uint hAdapter;
        public int Type;
        public void* pPrivateDriverData;
        public uint PrivateDriverDataSize;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct D3DKMT_ADAPTER_PERFDATA
    {
        public uint PhysicalAdapterIndex;
        public ulong MemoryFrequency, MaxMemoryFrequency, MaxMemoryFrequencyOC, MemoryBandwidth, PCIEBandwidth;
        public uint FanRPM, Power, Temperature; // Temperature: deci-Celsius
        public byte PowerStateOverride;
    }

    private readonly List<Adapter> _adapters = new();
    private readonly byte* _qs; // reusable D3DKMT_QUERYSTATISTICS buffer
    private long _prevStamp;

    public IReadOnlyList<Adapter> Adapters => _adapters;

    public GpuSensor()
    {
        _qs = (byte*)NativeMemory.AllocZeroed(1024);
        try { Enumerate(); }
        catch (EntryPointNotFoundException) { } // pre-Windows 10
    }

    private void Enumerate()
    {
        D3DKMT_ENUMADAPTERS2 e = default;
        if (D3DKMTEnumAdapters2(&e) != 0 || e.NumAdapters == 0) return;

        var infos = new D3DKMT_ADAPTERINFO[e.NumAdapters + 4];
        fixed (D3DKMT_ADAPTERINFO* p = infos)
        {
            e.NumAdapters = (uint)infos.Length;
            e.pAdapters = p;
            if (D3DKMTEnumAdapters2(&e) != 0) return;
        }

        for (int i = 0; i < e.NumAdapters; i++)
        {
            var info = infos[i];
            bool keep = false;
            try
            {
                keep = IsHardwareRenderAdapter(info.hAdapter) &&
                       !_adapters.Exists(a => a.LuidLow == info.LuidLow && a.LuidHigh == info.LuidHigh);
                if (keep)
                {
                    var a = new Adapter
                    {
                        Handle = info.hAdapter,
                        LuidLow = info.LuidLow,
                        LuidHigh = info.LuidHigh,
                        Name = QueryName(info.hAdapter),
                        NodeCount = QueryNodeCount(info.LuidLow, info.LuidHigh),
                    };
                    a.PrevRunning = new long[a.NodeCount];
                    a.HasTemperature = QueryTemperature(a.Handle, out double t);
                    if (a.HasTemperature) a.TemperatureC = t;
                    _adapters.Add(a);
                }
            }
            finally
            {
                if (!keep) Close(info.hAdapter);
            }
        }
    }

    /// <summary>Render-capable, non-software adapters (skips Basic Render Driver, NPUs, IDDs).</summary>
    private static bool IsHardwareRenderAdapter(uint handle)
    {
        uint type = 0;
        if (!QueryInfo(handle, KMTQAITYPE_ADAPTERTYPE, &type, sizeof(uint))) return false;
        bool render = (type & 0x1) != 0;    // RenderSupported
        bool software = (type & 0x4) != 0;  // SoftwareDevice
        bool indirect = (type & 0x40) != 0; // IndirectDisplayDevice
        return render && !software && !indirect;
    }

    private static string QueryName(uint handle)
    {
        // D3DKMT_ADAPTERREGISTRYINFO: 4 x WCHAR[MAX_PATH]; AdapterString comes first.
        const int regInfoChars = 4 * 260;
        char* reg = stackalloc char[regInfoChars];
        new Span<char>(reg, regInfoChars).Clear();
        if (QueryInfo(handle, KMTQAITYPE_ADAPTERREGISTRYINFO, reg, regInfoChars * sizeof(char)))
        {
            var s = new string(reg).Trim();
            if (s.Length > 0) return s;
        }

        // D3DKMT_DRIVER_DESCRIPTION: WCHAR[4096]
        const int descChars = 4096;
        char* desc = (char*)NativeMemory.AllocZeroed(descChars * sizeof(char));
        try
        {
            if (QueryInfo(handle, KMTQAITYPE_DRIVER_DESCRIPTION, desc, descChars * sizeof(char)))
            {
                var s = new string(desc).Trim();
                if (s.Length > 0) return s;
            }
        }
        finally { NativeMemory.Free(desc); }
        return "GPU";
    }

    private uint QueryNodeCount(uint luidLow, int luidHigh)
    {
        PrepareStats(D3DKMT_QUERYSTATISTICS_ADAPTER, luidLow, luidHigh, 0);
        if (D3DKMTQueryStatistics(_qs) != 0) return 0;
        // D3DKMT_QUERYSTATISTICS_ADAPTER_INFORMATION: NbSegments, NodeCount, ...
        uint n = *(uint*)(_qs + QS_ResultOffset + 4);
        return Math.Min(n, 64u);
    }

    private static bool QueryTemperature(uint handle, out double celsius)
    {
        celsius = double.NaN;
        D3DKMT_ADAPTER_PERFDATA pd = default;
        pd.PhysicalAdapterIndex = 0;
        if (!QueryInfo(handle, KMTQAITYPE_ADAPTERPERFDATA, &pd, sizeof(D3DKMT_ADAPTER_PERFDATA)))
            return false;
        if (pd.Temperature == 0 || pd.Temperature > 2000) return false; // 0 = not reported
        celsius = pd.Temperature / 10.0;
        return true;
    }

    private static bool QueryInfo(uint handle, int type, void* data, int size)
    {
        D3DKMT_QUERYADAPTERINFO q = default;
        q.hAdapter = handle;
        q.Type = type;
        q.pPrivateDriverData = data;
        q.PrivateDriverDataSize = (uint)size;
        return D3DKMTQueryAdapterInfo(&q) == 0;
    }

    private void PrepareStats(int type, uint luidLow, int luidHigh, uint queryId)
    {
        new Span<byte>(_qs, QS_Size).Clear();
        *(int*)(_qs + 0) = type;
        *(uint*)(_qs + 4) = luidLow;
        *(int*)(_qs + 8) = luidHigh;
        // hProcess@16 stays NULL (global statistics)
        *(uint*)(_qs + QS_QueryOffset) = queryId; // QueryNode.NodeId etc.
    }

    public void Update()
    {
        long now = Stopwatch.GetTimestamp();
        // Elapsed time in 100 ns units, the unit of RunningTime.
        double elapsed = _prevStamp == 0 ? 0 : (now - _prevStamp) * 1e7 / Stopwatch.Frequency;
        _prevStamp = now;

        foreach (var a in _adapters)
        {
            double busiest = 0;
            bool ok = a.NodeCount > 0;
            for (uint n = 0; n < a.NodeCount; n++)
            {
                PrepareStats(D3DKMT_QUERYSTATISTICS_NODE, a.LuidLow, a.LuidHigh, n);
                if (D3DKMTQueryStatistics(_qs) != 0) { ok = false; break; }
                // NODE_INFORMATION.GlobalInformation.RunningTime (LARGE_INTEGER, 100 ns)
                long running = *(long*)(_qs + QS_ResultOffset);
                if (a.HasPrev && elapsed > 0)
                    busiest = Math.Max(busiest, (running - a.PrevRunning[n]) / elapsed);
                a.PrevRunning[n] = running;
            }

            if (!ok)
            {
                a.Usage = double.NaN;
                a.HasPrev = false;
            }
            else
            {
                if (a.HasPrev && elapsed > 0) a.Usage = Math.Clamp(busiest * 100.0, 0, 100);
                a.HasPrev = true;
            }

            if (a.HasTemperature)
                a.TemperatureC = QueryTemperature(a.Handle, out double t) ? t : double.NaN;
        }
    }

    private static void Close(uint handle)
    {
        uint h = handle; // D3DKMT_CLOSEADAPTER { D3DKMT_HANDLE hAdapter; }
        D3DKMTCloseAdapter(&h);
    }

    public void Dispose()
    {
        foreach (var a in _adapters) Close(a.Handle);
        _adapters.Clear();
        NativeMemory.Free(_qs);
    }
}
