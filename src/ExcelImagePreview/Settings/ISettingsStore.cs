namespace ExcelImagePreview.Settings;

internal interface ISettingsStore
{
    PreviewSettings Load();
    void Save(PreviewSettings settings);
}
