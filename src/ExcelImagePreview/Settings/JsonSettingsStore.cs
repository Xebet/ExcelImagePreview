using System;
using System.IO;
using System.Runtime.Serialization.Json;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Threading;

namespace ExcelImagePreview.Settings;

internal sealed class JsonSettingsStore : ISettingsStore
{
    private const string SettingsMutexName = @"Local\ExcelImagePreview.Settings.v1";
    private readonly string _settingsPath;

    internal JsonSettingsStore(string? settingsPath = null)
    {
        _settingsPath = settingsPath ?? GetDefaultPath();
    }

    internal static string GetDefaultPath() => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "ExcelImagePreview",
        "settings.json");

    public PreviewSettings Load()
    {
        return WithSettingsMutex(() =>
        {
            if (!File.Exists(_settingsPath))
            {
                return new PreviewSettings();
            }

            try
            {
                using var stream = File.Open(_settingsPath, FileMode.Open, FileAccess.Read, FileShare.Read);
                var serializer = new DataContractJsonSerializer(typeof(PreviewSettings));
                if (serializer.ReadObject(stream) is PreviewSettings loaded)
                {
                    loaded.Normalize();
                    return loaded;
                }
            }
            catch
            {
                // Corrupt or unreadable settings fall back cleanly to defaults.
            }

            return new PreviewSettings();
        });
    }

    public void Save(PreviewSettings settings)
    {
        if (settings is null)
        {
            throw new ArgumentNullException(nameof(settings));
        }

        var normalized = settings.Clone();
        normalized.Normalize();

        WithSettingsMutex(() =>
        {
            var directory = Path.GetDirectoryName(_settingsPath);
            if (!string.IsNullOrEmpty(directory))
            {
                Directory.CreateDirectory(directory);
            }

            var stagePath = Path.Combine(
                directory ?? ".",
                ".settings-" + Guid.NewGuid().ToString("N") + ".tmp");

            try
            {
                using (var stream = File.Open(stagePath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    var serializer = new DataContractJsonSerializer(typeof(PreviewSettings));
                    serializer.WriteObject(stream, normalized);
                    stream.Flush();
                }

                if (File.Exists(_settingsPath))
                {
                    var backupPath = Path.Combine(
                        directory ?? ".",
                        ".settings-" + Guid.NewGuid().ToString("N") + ".bak");
                    try
                    {
                        File.Replace(stagePath, _settingsPath, backupPath, ignoreMetadataErrors: true);
                    }
                    finally
                    {
                        TryDelete(backupPath);
                    }
                }
                else
                {
                    File.Move(stagePath, _settingsPath);
                }
            }
            finally
            {
                TryDelete(stagePath);
            }

            return 0;
        });
    }

    private static T WithSettingsMutex<T>(Func<T> action)
    {
        using var mutex = CreateCurrentUserMutex();
        var acquired = false;
        try
        {
            try
            {
                acquired = mutex.WaitOne(TimeSpan.FromSeconds(5));
            }
            catch (AbandonedMutexException)
            {
                acquired = true;
            }

            if (!acquired)
            {
                throw new TimeoutException("Timed out waiting for settings lock.");
            }

            return action();
        }
        finally
        {
            if (acquired)
            {
                try
                {
                    mutex.ReleaseMutex();
                }
                catch
                {
                }
            }
        }
    }

    private static Mutex CreateCurrentUserMutex()
    {
        try
        {
            var user = WindowsIdentity.GetCurrent().User;
            if (user is not null)
            {
                var security = new MutexSecurity();
                security.AddAccessRule(new MutexAccessRule(
                    user,
                    MutexRights.FullControl,
                    AccessControlType.Allow));
                return new Mutex(false, SettingsMutexName, out _, security);
            }
        }
        catch
        {
        }

        return new Mutex(false, SettingsMutexName);
    }

    private static void TryDelete(string path)
    {
        try
        {
            if (File.Exists(path))
            {
                File.Delete(path);
            }
        }
        catch
        {
        }
    }
}
