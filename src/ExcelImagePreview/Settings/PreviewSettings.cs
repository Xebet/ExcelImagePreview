using System;
using System.Runtime.Serialization;

namespace ExcelImagePreview.Settings;

internal enum PreviewMonitorMode
{
    ExcelWindow = 0,
    PrimaryScreen = 1,
    ActiveScreen = 2
}

[DataContract]
internal sealed class PreviewSettings
{
    internal static readonly double[] AllowedBackdropOpacities = { 0.70, 0.80, 0.90 };

    [DataMember(Order = 1)]
    public bool Enabled { get; set; } = true;

    [DataMember(Order = 2)]
    public PreviewMonitorMode MonitorMode { get; set; } = PreviewMonitorMode.ExcelWindow;

    [DataMember(Order = 3)]
    public double BackdropOpacity { get; set; } = 0.80;

    [DataMember(Order = 4)]
    public bool IncludeWpsDispImg { get; set; } = true;

    internal PreviewSettings Clone() => new PreviewSettings
    {
        Enabled = Enabled,
        MonitorMode = MonitorMode,
        BackdropOpacity = BackdropOpacity,
        IncludeWpsDispImg = IncludeWpsDispImg
    };

    internal void Normalize()
    {
        if (!Enum.IsDefined(typeof(PreviewMonitorMode), MonitorMode))
        {
            MonitorMode = PreviewMonitorMode.ExcelWindow;
        }

        var nearest = AllowedBackdropOpacities[1];
        var bestDistance = double.MaxValue;
        foreach (var candidate in AllowedBackdropOpacities)
        {
            var distance = Math.Abs(BackdropOpacity - candidate);
            if (distance < bestDistance)
            {
                bestDistance = distance;
                nearest = candidate;
            }
        }

        BackdropOpacity = nearest;
    }
}
