using System;
using System.Collections.Generic;

namespace Smiles2Img.Common;

/// <summary>
/// Bounded Least-Recently-Used (LRU) cache with optional thread safety and eviction callback
/// (e.g. for deterministically disposing native Indigo handles when evicted).
/// </summary>
internal sealed class LruCache<TKey, TValue> where TKey : notnull
{
    private readonly int _capacity;
    private readonly bool _threadSafe;
    private readonly object _sync = new();
    private readonly Dictionary<TKey, LinkedListNode<(TKey Key, TValue Value)>> _map;
    private readonly LinkedList<(TKey Key, TValue Value)> _lru = new();
    private readonly Action<TValue>? _onEvict;

    public LruCache(
        int capacity,
        IEqualityComparer<TKey>? comparer = null,
        bool threadSafe = true,
        Action<TValue>? onEvict = null)
    {
        if (capacity <= 0)
            throw new ArgumentOutOfRangeException(nameof(capacity));
        _capacity = capacity;
        _threadSafe = threadSafe;
        _onEvict = onEvict;
        _map = new Dictionary<TKey, LinkedListNode<(TKey, TValue)>>(Math.Min(capacity, 256), comparer);
    }

    public int Count
    {
        get
        {
            if (!_threadSafe) return _map.Count;
            lock (_sync) return _map.Count;
        }
    }

    public bool TryGet(TKey key, out TValue value)
    {
        if (!_threadSafe)
            return TryGetCore(key, out value);
        lock (_sync)
            return TryGetCore(key, out value);
    }

    private bool TryGetCore(TKey key, out TValue value)
    {
        if (_map.TryGetValue(key, out var node))
        {
            if (node != _lru.First)
            {
                _lru.Remove(node);
                _lru.AddFirst(node);
            }
            value = node.Value.Value;
            return true;
        }
        value = default!;
        return false;
    }

    public void Set(TKey key, TValue value)
    {
        TValue? evicted = default;
        bool hasEvicted = false;

        if (!_threadSafe)
        {
            SetCore(key, value, out evicted, out hasEvicted);
        }
        else
        {
            lock (_sync)
                SetCore(key, value, out evicted, out hasEvicted);
        }

        if (hasEvicted && _onEvict != null)
        {
            try { _onEvict(evicted!); } catch { }
        }
    }

    private void SetCore(TKey key, TValue value, out TValue? evicted, out bool hasEvicted)
    {
        evicted = default;
        hasEvicted = false;

        if (_map.TryGetValue(key, out var existing))
        {
            var previous = existing.Value.Value;
            existing.Value = (key, value);
            if (existing != _lru.First)
            {
                _lru.Remove(existing);
                _lru.AddFirst(existing);
            }
            if (_onEvict != null && !EqualityComparer<TValue>.Default.Equals(previous, value))
            {
                evicted = previous;
                hasEvicted = true;
            }
            return;
        }

        if (_map.Count >= _capacity && _lru.Last != null)
        {
            var oldest = _lru.Last;
            _lru.RemoveLast();
            _map.Remove(oldest.Value.Key);
            evicted = oldest.Value.Value;
            hasEvicted = true;
        }

        var node = new LinkedListNode<(TKey, TValue)>((key, value));
        _lru.AddFirst(node);
        _map[key] = node;
    }

    public bool Remove(TKey key)
    {
        TValue? removed = default;
        bool found;

        if (!_threadSafe)
        {
            found = RemoveCore(key, out removed);
        }
        else
        {
            lock (_sync)
                found = RemoveCore(key, out removed);
        }

        if (found && _onEvict != null)
        {
            try { _onEvict(removed!); } catch { }
        }
        return found;
    }

    private bool RemoveCore(TKey key, out TValue? removed)
    {
        if (_map.TryGetValue(key, out var node))
        {
            _map.Remove(key);
            _lru.Remove(node);
            removed = node.Value.Value;
            return true;
        }
        removed = default;
        return false;
    }

    public void Clear()
    {
        List<TValue>? toEvict = null;

        if (!_threadSafe)
        {
            toEvict = ClearCore();
        }
        else
        {
            lock (_sync)
                toEvict = ClearCore();
        }

        if (toEvict != null && _onEvict != null)
        {
            foreach (var v in toEvict)
            {
                try { _onEvict(v); } catch { }
            }
        }
    }

    private List<TValue>? ClearCore()
    {
        List<TValue>? toEvict = null;
        if (_onEvict != null && _lru.Count > 0)
        {
            toEvict = new List<TValue>(_lru.Count);
            foreach (var item in _lru)
                toEvict.Add(item.Value);
        }
        _lru.Clear();
        _map.Clear();
        return toEvict;
    }

    /// <summary>
    /// Returns a point-in-time snapshot ordered from most-recently-used to least-recently-used.
    /// </summary>
    public List<KeyValuePair<TKey, TValue>> Snapshot(int maxItems = int.MaxValue)
    {
        if (!_threadSafe)
            return SnapshotCore(maxItems);
        lock (_sync)
            return SnapshotCore(maxItems);
    }

    private List<KeyValuePair<TKey, TValue>> SnapshotCore(int maxItems)
    {
        int take = Math.Min(_lru.Count, maxItems);
        var list = new List<KeyValuePair<TKey, TValue>>(take);
        foreach (var entry in _lru)
        {
            if (list.Count >= take) break;
            list.Add(new KeyValuePair<TKey, TValue>(entry.Key, entry.Value));
        }
        return list;
    }
}
