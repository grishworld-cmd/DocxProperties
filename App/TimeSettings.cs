using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;

namespace DocxProperties;

/// <summary>Three whole-second Windows timestamps in strictly increasing chronological order.</summary>
public readonly record struct FileTimes(DateTimeOffset Created, DateTimeOffset Modified, DateTimeOffset Accessed)
{
    public static readonly TimeSpan Beijing = TimeSpan.FromHours(8);
    private static readonly DateTimeOffset WindowsEpoch = new(1601, 1, 1, 0, 0, 0, TimeSpan.Zero);

    internal bool IsValid => IsSupported(Created) && IsSupported(Modified) && IsSupported(Accessed)
        && Created < Modified && Modified < Accessed;

    /// <summary>True for whole-second instants that Windows file timestamps can represent.</summary>
    internal static bool IsSupported(DateTimeOffset time) => time >= WindowsEpoch && time.Ticks % TimeSpan.TicksPerSecond == 0;

    /// <summary>Samples three ordered times from the original default interval.</summary>
    public static FileTimes Random() => TimeSettings.Default.Generate();
}

/// <summary>Per-file timestamp policy and the draft values for both available modes.</summary>
public sealed record TimeSettings(bool Randomize, FileTimes Specified, DateTimeOffset RangeStart, DateTimeOffset RangeEnd)
{
    private static readonly DateTimeOffset DefaultStart = new(2025, 10, 1, 0, 0, 0, FileTimes.Beijing);
    private static readonly DateTimeOffset DefaultEnd = new(2026, 6, 30, 23, 59, 59, FileTimes.Beijing);

    public static TimeSettings Default { get; } = new(true,
        new FileTimes(DefaultStart, new DateTimeOffset(2026, 2, 15, 12, 0, 0, FileTimes.Beijing), DefaultEnd),
        DefaultStart, DefaultEnd);

    /// <summary>Checks the selected mode without selecting any random values.</summary>
    /// <exception cref="ArgumentException">The selected times cannot form three supported, ordered timestamps.</exception>
    internal void Validate()
    {
        if (!Randomize)
        {
            if (!Specified.IsValid)
                throw new ArgumentException("请按创建时间早于修改时间、修改时间早于访问时间的顺序填写，三个时间必须不同。");
            return;
        }

        if (!FileTimes.IsSupported(RangeStart) || !FileTimes.IsSupported(RangeEnd))
            throw new ArgumentException("请选择 Windows 支持的日期，时间精确到秒。");
        if (RangeEnd - RangeStart < TimeSpan.FromSeconds(2))
            throw new ArgumentException("结束时间必须比开始时间至少晚 2 秒，才能生成三个不同的时间。");
    }

    /// <summary>Returns the exact specified times or samples three distinct whole seconds from the inclusive range.</summary>
    public FileTimes Generate()
    {
        Validate();
        if (!Randomize)
            return Specified;

        long seconds = (RangeEnd - RangeStart).Ticks / TimeSpan.TicksPerSecond + 1;
        var choices = new HashSet<long>();
        using var rng = RandomNumberGenerator.Create();
        while (choices.Count < 3)
            choices.Add(RandomValues.Below(rng, seconds));

        long[] ordered = choices.OrderBy(value => value).ToArray();
        // Arithmetic in UTC also supports a caller supplying endpoints with different offsets.
        DateTimeOffset start = RangeStart.ToUniversalTime();
        return new(start.AddTicks(ordered[0] * TimeSpan.TicksPerSecond),
            start.AddTicks(ordered[1] * TimeSpan.TicksPerSecond),
            start.AddTicks(ordered[2] * TimeSpan.TicksPerSecond));
    }
}

/// <summary>Samples unbiased bounded integers for timestamps and edit durations.</summary>
internal static class RandomValues
{
    /// <summary>Returns a value from zero to exclusiveLimit minus one for a positive limit.</summary>
    internal static long Below(RandomNumberGenerator rng, long exclusiveLimit)
    {
        var buffer = new byte[8];
        ulong limit = checked((ulong)exclusiveLimit);
        // Discard the incomplete block of the 64-bit domain so every remainder is equally likely.
        ulong threshold = unchecked(0UL - limit) % limit;
        ulong draw;
        do
        {
            rng.GetBytes(buffer);
            draw = BitConverter.ToUInt64(buffer, 0);
        }
        while (draw < threshold);
        return (long)(draw % limit);
    }
}
