using System;

namespace ExcelImagePreview.Settings;

internal sealed class SettingsManager
{
    private readonly object _sync = new object();
    private readonly ISettingsStore _store;
    private PreviewSettings _current;

    internal SettingsManager(ISettingsStore store)
    {
        _store = store ?? throw new ArgumentNullException(nameof(store));
        _current = _store.Load();
        _current.Normalize();
    }

    internal event EventHandler? Changed;

    internal PreviewSettings Current
    {
        get
        {
            lock (_sync)
            {
                return _current.Clone();
            }
        }
    }

    internal void Update(Action<PreviewSettings> mutator)
    {
        if (mutator is null)
        {
            throw new ArgumentNullException(nameof(mutator));
        }

        lock (_sync)
        {
            var updated = _current.Clone();
            mutator(updated);
            updated.Normalize();
            _store.Save(updated);
            _current = updated;
        }

        Changed?.Invoke(this, EventArgs.Empty);
    }

    internal void Reset()
    {
        lock (_sync)
        {
            var defaults = new PreviewSettings();
            _store.Save(defaults);
            _current = defaults;
        }

        Changed?.Invoke(this, EventArgs.Empty);
    }
}
