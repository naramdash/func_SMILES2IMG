using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using ExcelDna.Logging;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Images;

/// <summary>
/// Thread-safe coalescing batch macro queue for Excel COM updates (latest update per cell wins).
/// Guarantees ScreenUpdating restoration on exceptions and automatically schedules a follow-up macro
/// whenever new updates arrive while a flush is in progress.
/// </summary>
internal sealed class CoalescedExcelMacroQueue<TUpdate>
{
    private readonly object _gate = new();
    private readonly Action<MSExcel.Application, Dictionary<string, TUpdate>> _flushBatch;
    private readonly string _logPrefix;
    private Dictionary<string, TUpdate> _pending = new(StringComparer.Ordinal);
    private bool _flushScheduled;

    public CoalescedExcelMacroQueue(
        string logPrefix,
        Action<MSExcel.Application, Dictionary<string, TUpdate>> flushBatch)
    {
        _logPrefix = logPrefix;
        _flushBatch = flushBatch;
    }

    public void Enqueue(ExcelReference caller, TUpdate item)
    {
        if (!AddIn.IsOpen) return;
        var cellKey = ExcelCallerResolver.GetCellKey(caller);

        bool shouldSchedule = false;
        lock (_gate)
        {
            _pending[cellKey] = item;
            if (!_flushScheduled)
            {
                _flushScheduled = true;
                shouldSchedule = true;
            }
        }

        if (shouldSchedule)
            ExcelAsyncUtil.QueueAsMacro(FlushPending);
    }

    public void Clear()
    {
        lock (_gate)
        {
            _pending.Clear();
            _flushScheduled = false;
        }
    }

    private void FlushPending()
    {
        Dictionary<string, TUpdate> batch;
        lock (_gate)
        {
            batch = _pending;
            _pending = new Dictionary<string, TUpdate>(StringComparer.Ordinal);
            _flushScheduled = false;
        }

        if (!AddIn.IsOpen || batch.Count == 0) return;

        try
        {
            var application = (MSExcel.Application)ExcelDnaUtil.Application;
            _flushBatch(application, batch);
        }
        catch (Exception error)
        {
            LogDisplay.WriteLine($"{_logPrefix}: {error.Message}");
        }
        finally
        {
            bool scheduleFollowUp = false;
            lock (_gate)
            {
                if (AddIn.IsOpen && _pending.Count > 0 && !_flushScheduled)
                {
                    _flushScheduled = true;
                    scheduleFollowUp = true;
                }
            }
            if (scheduleFollowUp)
                ExcelAsyncUtil.QueueAsMacro(FlushPending);
        }
    }
}
