using System;
using System.Threading;

namespace Smiles2Img.UI;

/// <summary>
/// Single-slot background preview worker with thread-safe monotonic sequence numbers and
/// deterministic disposal that never throws ObjectDisposedException on shutdown races.
/// </summary>
internal sealed class DebouncedPreviewWorker<TRequest> : IDisposable
{
    private readonly object _lock = new();
    private readonly ManualResetEventSlim _signal = new(false);
    private readonly Action<long, TRequest> _executeJob;
    private readonly Thread _workerThread;

    private bool _hasPending;
    private long _pendingSeq;
    private TRequest _pendingRequest = default!;
    private long _latestSeq;
    private volatile bool _disposing;

    public long LatestSeq => Interlocked.Read(ref _latestSeq);

    public DebouncedPreviewWorker(string threadName, Action<long, TRequest> executeJob)
    {
        _executeJob = executeJob ?? throw new ArgumentNullException(nameof(executeJob));
        _workerThread = new Thread(WorkerLoop)
        {
            IsBackground = true,
            Name = threadName
        };
        _workerThread.Start();
    }

    public long Enqueue(TRequest request)
    {
        if (_disposing) return LatestSeq;
        long seq = Interlocked.Increment(ref _latestSeq);
        lock (_lock)
        {
            if (_disposing) return seq;
            _pendingSeq = seq;
            _pendingRequest = request;
            _hasPending = true;
            try { _signal.Set(); } catch (ObjectDisposedException) { }
        }
        return seq;
    }

    private void WorkerLoop()
    {
        try
        {
            while (!_disposing)
            {
                try { _signal.Wait(250); }
                catch (ObjectDisposedException) { break; }

                if (_disposing) break;

                long seq;
                TRequest request;
                lock (_lock)
                {
                    if (!_hasPending)
                    {
                        try { _signal.Reset(); } catch (ObjectDisposedException) { break; }
                        continue;
                    }
                    seq = _pendingSeq;
                    request = _pendingRequest;
                    _pendingRequest = default!;
                    _hasPending = false;
                    try { _signal.Reset(); } catch (ObjectDisposedException) { break; }
                }

                try
                {
                    _executeJob(seq, request);
                }
                catch { }
            }
        }
        finally
        {
            // Dispose the wait event inside the worker's finally block so it can never be
            // disposed concurrently while WorkerLoop is still waiting on it.
            try { _signal.Dispose(); } catch { }
        }
    }

    public void Dispose()
    {
        if (_disposing) return;
        _disposing = true;
        lock (_lock)
        {
            _hasPending = false;
            _pendingRequest = default!;
            try { _signal.Set(); } catch (ObjectDisposedException) { }
        }
        try
        {
            if (Thread.CurrentThread != _workerThread && _workerThread.IsAlive)
                _workerThread.Join(1500);
        }
        catch { }
    }
}
