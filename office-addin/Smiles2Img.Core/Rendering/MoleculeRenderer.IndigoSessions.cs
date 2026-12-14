using System;
using System.Threading;
using com.epam.indigo;
using Smiles2Img.Common;

namespace Smiles2Img.Rendering;

public static partial class MoleculeRenderer
{
    /// <summary>
    /// Thread-affine Indigo native session holding reusable Indigo, IndigoRenderer, IndigoInchi,
    /// and a small thread-local LRU cache of compiled SMARTS/query objects.
    /// Eliminates per-call native session allocation and repeated SMARTS compilation while preserving strict thread isolation.
    /// </summary>
    internal sealed class IndigoSession
    {
        private readonly LruCache<string, IndigoObject?> _queryCache =
            new(capacity: 64, comparer: StringComparer.Ordinal, threadSafe: false, onEvict: obj => obj?.Dispose());
        private readonly LruCache<string, IndigoObject?> _scaffoldCache =
            new(capacity: 32, comparer: StringComparer.Ordinal, threadSafe: false, onEvict: obj => obj?.Dispose());

        private IndigoInchi? _inchi;
        private readonly object _lifetimeSync = new();
        private int _activeLeases;
        private bool _retired;
        private volatile bool _disposed;

        public bool IsDisposed => _disposed;
        public Indigo Indigo { get; }
        public IndigoRenderer Renderer { get; }
        public IndigoInchi Inchi => _inchi ??= new IndigoInchi(Indigo);

        public IndigoSession()
        {
            NativeIndigo.EnsureInitialized();
            Indigo = new Indigo();
            Indigo.setOption("aromaticity-model", "generic");
            Renderer = new IndigoRenderer(Indigo);
        }

        public void ResetAnalysisState()
        {
            Indigo.setSessionID();
            Indigo.setOption("aromaticity-model", "generic");
            try { Indigo.setOption("molfile-saving-mode", "auto"); } catch { }
        }

        /// <summary>
        /// Returns a borrowed, thread-affine compiled SMARTS/query object (do NOT dispose the returned object).
        /// </summary>
        public IndigoObject? GetOrLoadCachedQuery(string query)
        {
            if (string.IsNullOrWhiteSpace(query)) return null;
            var key = query.Trim();
            if (_queryCache.TryGet(key, out var cached))
                return cached;

            var compiled = TryLoadQueryForMatching(Indigo, key);
            _queryCache.Set(key, compiled);
            return compiled;
        }

        /// <summary>
        /// Returns a borrowed, thread-affine laid-out alignment scaffold query (do NOT dispose the returned object).
        /// </summary>
        public IndigoObject? GetOrLoadCachedScaffold(string scaffoldText)
        {
            if (string.IsNullOrWhiteSpace(scaffoldText)) return null;
            var key = scaffoldText.Trim();
            if (_scaffoldCache.TryGet(key, out var cached))
                return cached;

            var loaded = TryLoadScaffoldWithLayout(Indigo, key);
            _scaffoldCache.Set(key, loaded);
            return loaded;
        }

        internal bool TryAcquire()
        {
            lock (_lifetimeSync)
            {
                // Nested calls on the owning thread can finish using an active retired session.
                if (_retired && _activeLeases == 0) return false;
                _activeLeases++;
                return true;
            }
        }

        internal void Release()
        {
            lock (_lifetimeSync)
            {
                if (--_activeLeases == 0 && _retired)
                    DisposeNative();
            }
        }

        internal void Retire()
        {
            lock (_lifetimeSync)
            {
                if (_retired) return;
                _retired = true;
                if (_activeLeases == 0)
                    DisposeNative();
            }
        }

        private void DisposeNative()
        {
            _disposed = true;
            try { Indigo.setSessionID(); } catch { }
            try { _queryCache.Clear(); } catch { }
            try { _scaffoldCache.Clear(); } catch { }
            try { _inchi?.Dispose(); } catch { }
            try { Renderer.Dispose(); } catch { }
            try { Indigo.Dispose(); } catch { }
        }
    }

    private static readonly ThreadLocal<IndigoSession> ThreadSession = new(() => new IndigoSession(), trackAllValues: true);

    internal static void DisposeTrackedSessions()
    {
        try
        {
            foreach (var session in ThreadSession.Values)
            {
                try { session?.Retire(); } catch { }
            }
        }
        catch { }
    }

    internal readonly struct IndigoSessionLease : IDisposable
    {
        internal IndigoSessionLease(IndigoSession session) => Session = session;
        internal IndigoSession Session { get; }
        public void Dispose() => Session.Release();
    }

    internal static IndigoSessionLease BorrowSession()
    {
        var session = ThreadSession.Value;
        if (!session.TryAcquire())
        {
            session = new IndigoSession();
            if (!session.TryAcquire()) throw new InvalidOperationException("Could not acquire the new Indigo session.");
            ThreadSession.Value = session;
        }
        try
        {
            session.ResetAnalysisState();
            return new IndigoSessionLease(session);
        }
        catch
        {
            session.Release();
            throw;
        }
    }

    // Retained exclusively for Indigo 2D rendering helpers (hl:<SMARTS> highlighting and align:<SMARTS> depiction).
    private static IndigoObject? TryLoadQueryForMatching(Indigo indigo, string query)
    {
        try
        {
            return indigo.loadSmarts(query);
        }
        catch
        {
            try
            {
                var q = indigo.loadQueryMolecule(query);
                try { q.aromatize(); } catch { }
                return q;
            }
            catch
            {
                return null;
            }
        }
    }
}
