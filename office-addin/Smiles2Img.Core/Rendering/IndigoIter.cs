using System;
using System.Collections;
using com.epam.indigo;

namespace Smiles2Img.Rendering;

/// <summary>
/// Deterministically disposes native Indigo iterator handles returned by iterateAtoms(),
/// iterateBonds(), iterateMolecules(), iterateMatches(), and iterateSSSR() on the owning thread.
/// Indigo.Net's methods return IEnumerable backed by an IDisposable IndigoObject whose generated
/// IEnumerator.Dispose() is a no-op; raw foreach loops leak the outer iterator to the GC Finalizer thread.
/// </summary>
internal static class IndigoIter
{
    public static void ForEach(IEnumerable? iterator, Action<IndigoObject> action)
    {
        if (iterator == null) return;
        using (iterator as IDisposable)
        {
            foreach (object? raw in iterator)
            {
                if (raw is not IndigoObject item) continue;
                using (item)
                {
                    action(item);
                }
            }
        }
    }

    public static bool Any(IEnumerable? iterator, Func<IndigoObject, bool> predicate)
    {
        if (iterator == null) return false;
        using (iterator as IDisposable)
        {
            foreach (object? raw in iterator)
            {
                if (raw is not IndigoObject item) continue;
                using (item)
                {
                    if (predicate(item))
                        return true;
                }
            }
        }
        return false;
    }
}
