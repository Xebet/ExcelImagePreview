using System;
using System.IO;
using ExcelImagePreview.Settings;
using Xunit;

namespace ExcelImagePreview.Tests;

public sealed class SettingsStoreTests
{
    [Fact]
    public void SaveAndLoad_RoundTripsAndRecoversFromCorruptJson()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), "ExcelImagePreviewTests_" + Guid.NewGuid().ToString("N"));
        var settingsFile = Path.Combine(tempDir, "settings.json");

        try
        {
            var store = new JsonSettingsStore(settingsFile);
            var defaults = store.Load();
            Assert.True(defaults.Enabled);
            Assert.Equal(PreviewMonitorMode.ExcelWindow, defaults.MonitorMode);
            Assert.Equal(0.80, defaults.BackdropOpacity);

            var manager = new SettingsManager(store);
            manager.Update(s =>
            {
                s.Enabled = false;
                s.MonitorMode = PreviewMonitorMode.ActiveScreen;
                s.BackdropOpacity = 0.90;
            });

            var reloaded = new JsonSettingsStore(settingsFile).Load();
            Assert.False(reloaded.Enabled);
            Assert.Equal(PreviewMonitorMode.ActiveScreen, reloaded.MonitorMode);
            Assert.Equal(0.90, reloaded.BackdropOpacity);

            File.WriteAllText(settingsFile, "{ not-valid-json");
            var recovered = store.Load();
            Assert.True(recovered.Enabled);
            Assert.Equal(0.80, recovered.BackdropOpacity);
        }
        finally
        {
            if (Directory.Exists(tempDir))
            {
                Directory.Delete(tempDir, recursive: true);
            }
        }
    }
}
