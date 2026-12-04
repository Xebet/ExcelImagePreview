using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using ExcelDna.Integration.Extensibility;
using ExcelImagePreview.AddIn;
using ExcelImagePreview.Settings;

namespace ExcelImagePreview.Ribbon;

[ComVisible(true)]
[Guid("A731FEDE-B61C-400A-8571-03C04F8CA05E")]
public sealed class ExcelImagePreviewRibbon : ExcelRibbon
{
    private IRibbonUI? _ribbonUi;

    public override string GetCustomUI(string ribbonId) => @"
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnLoad'>
  <ribbon>
    <tabs>
      <tab idMso='TabAddIns'>
        <group id='ExcelImagePreview.Group' label='Image Preview'>
          <toggleButton id='ExcelImagePreview.Enabled'
                        label='Double-Click Preview'
                        screentip='Enable double-click image lightbox preview'
                        getPressed='GetEnabled'
                        onAction='OnEnabledChanged'/>
          <button id='ExcelImagePreview.PreviewSelection'
                  label='Preview Selected'
                  screentip='Preview the currently selected floating or in-cell image'
                  onAction='OnPreviewSelected'/>
          <dropDown id='ExcelImagePreview.Monitor'
                    label='Preview Area'
                    getSelectedItemIndex='GetSelectedMonitorIndex'
                    onAction='OnMonitorChanged'>
            <item id='ExcelImagePreview.AreaWindow' label='Excel Window (Excel 窗口内)'/>
            <item id='ExcelImagePreview.AreaPrimary' label='Primary Monitor (主屏全屏)'/>
            <item id='ExcelImagePreview.AreaActive' label='Active Monitor (当前屏全屏)'/>
          </dropDown>
          <dropDown id='ExcelImagePreview.Opacity'
                    label='Backdrop Dimming'
                    getSelectedItemIndex='GetSelectedOpacityIndex'
                    onAction='OnOpacityChanged'>
            <item id='ExcelImagePreview.Opacity70' label='70%'/>
            <item id='ExcelImagePreview.Opacity80' label='80%'/>
            <item id='ExcelImagePreview.Opacity90' label='90%'/>
          </dropDown>
          <button id='ExcelImagePreview.Reset'
                  label='Restore Defaults'
                  onAction='OnRestoreDefaults'/>
          <button id='ExcelImagePreview.About'
                  label='About'
                  onAction='OnAbout'/>
          <button id='ExcelImagePreview.Folder'
                  label='Open Add-in Folder'
                  onAction='OnOpenFolder'/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

    public void OnLoad(IRibbonUI ribbonUi)
    {
        _ribbonUi = AppServices.IsHostShuttingDown ? null : ribbonUi;
    }

    public override void OnBeginShutdown(ref Array custom)
    {
        _ribbonUi = null;
        AppServices.Shutdown(hostExit: true, allowJoin: true);
        base.OnBeginShutdown(ref custom);
    }

    public override void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
    {
        _ribbonUi = null;
        var isHostShutdown = removeMode == ext_DisconnectMode.ext_dm_HostShutdown;
        AppServices.Shutdown(hostExit: isHostShutdown, allowJoin: true);
        base.OnDisconnection(removeMode, ref custom);

        if (isHostShutdown)
        {
            try
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
            }
            catch
            {
            }
        }
    }

    public bool GetEnabled(IRibbonControl control) =>
        !AppServices.IsHostShuttingDown && AppServices.Settings.Current.Enabled;

    public int GetSelectedMonitorIndex(IRibbonControl control)
    {
        if (AppServices.IsHostShuttingDown)
        {
            return 0;
        }

        return AppServices.Settings.Current.MonitorMode switch
        {
            PreviewMonitorMode.PrimaryScreen => 1,
            PreviewMonitorMode.ActiveScreen => 2,
            _ => 0
        };
    }

    public int GetSelectedOpacityIndex(IRibbonControl control)
    {
        if (AppServices.IsHostShuttingDown)
        {
            return 1;
        }

        var opacity = AppServices.Settings.Current.BackdropOpacity;
        var index = Array.IndexOf(PreviewSettings.AllowedBackdropOpacities, opacity);
        return index >= 0 ? index : 1;
    }

    public void OnEnabledChanged(IRibbonControl control, bool pressed)
    {
        if (AppServices.IsHostShuttingDown)
        {
            return;
        }

        Update(settings => settings.Enabled = pressed);
    }

    public void OnPreviewSelected(IRibbonControl control)
    {
        if (AppServices.IsHostShuttingDown)
        {
            return;
        }

        if (!AppServices.PreviewCurrentSelection())
        {
            MessageBox.Show(
                "No floating or embedded image was found at the current selection.\n当前选中区域未检测到浮动图片或单元格嵌入图片。",
                "ExcelImagePreview",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
    }

    public void OnMonitorChanged(IRibbonControl control, string selectedId, int selectedIndex)
    {
        if (AppServices.IsHostShuttingDown)
        {
            return;
        }

        var mode = selectedIndex switch
        {
            1 => PreviewMonitorMode.PrimaryScreen,
            2 => PreviewMonitorMode.ActiveScreen,
            _ => PreviewMonitorMode.ExcelWindow
        };
        Update(settings => settings.MonitorMode = mode);
    }

    public void OnOpacityChanged(IRibbonControl control, string selectedId, int selectedIndex)
    {
        if (AppServices.IsHostShuttingDown)
        {
            return;
        }

        if (selectedIndex < 0 || selectedIndex >= PreviewSettings.AllowedBackdropOpacities.Length)
        {
            return;
        }

        var opacity = PreviewSettings.AllowedBackdropOpacities[selectedIndex];
        Update(settings => settings.BackdropOpacity = opacity);
    }

    public void OnRestoreDefaults(IRibbonControl control)
    {
        if (AppServices.IsHostShuttingDown)
        {
            return;
        }

        ApplySettingsChange(() => AppServices.Settings.Reset());
    }

    public void OnAbout(IRibbonControl control)
    {
        if (AppServices.IsHostShuttingDown)
        {
            return;
        }

        var settings = AppServices.Settings.Current;
        var opacityPercent = (int)Math.Round(settings.BackdropOpacity * 100);
        var monitorLabel = settings.MonitorMode switch
        {
            PreviewMonitorMode.PrimaryScreen => "Primary Monitor (主屏全屏)",
            PreviewMonitorMode.ActiveScreen => "Active Monitor (当前屏全屏)",
            _ => "Excel Window (Excel 窗口内)"
        };

        var message = string.Format(
            CultureInfo.CurrentCulture,
            "ExcelImagePreview {1}{0}{0}Status: {2}{0}Enabled: {3}{0}Preview Area: {4}{0}Backdrop Dimming: {5}%{0}Excel: {6}-bit{0}Loaded XLL: {7}{0}{0}All processing is local. No network access, telemetry, or workbook upload.",
            Environment.NewLine,
            VersionFunction.Version(),
            AppServices.Status,
            settings.Enabled,
            monitorLabel,
            opacityPercent,
            Environment.Is64BitProcess ? 64 : 32,
            ExcelDnaUtil.XllPath);

        MessageBox.Show(
            message,
            "About ExcelImagePreview",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
    }

    public void OnOpenFolder(IRibbonControl control)
    {
        if (AppServices.IsHostShuttingDown)
        {
            return;
        }
        try
        {
            var directory = Path.GetDirectoryName(ExcelDnaUtil.XllPath);
            if (directory is null || !Directory.Exists(directory))
            {
                return;
            }

            Process.Start(new ProcessStartInfo("explorer.exe", "\"" + directory + "\"")
            {
                UseShellExecute = true
            });
        }
        catch
        {
            MessageBox.Show(
                "Could not open the add-in folder. See About for the loaded XLL path.",
                "ExcelImagePreview",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
    }

    private void Update(Action<PreviewSettings> update)
    {
        ApplySettingsChange(() => AppServices.Settings.Update(update));
    }

    private void ApplySettingsChange(Action change)
    {
        if (AppServices.IsHostShuttingDown)
        {
            return;
        }

        try
        {
            change();
        }
        catch
        {
            MessageBox.Show(
                "Settings could not be saved. Previous settings are unchanged. Check folder permissions and try again.\n设置无法保存，原设置未改变。请检查配置目录权限后重试。",
                "ExcelImagePreview",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
        finally
        {
            if (!AppServices.IsHostShuttingDown)
            {
                _ribbonUi?.Invalidate();
            }
        }
    }
}
