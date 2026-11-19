using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace Rubberduck.Parsing.Symbols
{
    /// <summary>
    /// Thread-safe set of references held by a declaration, created on first use.
    /// </summary>
    /// <remarks>
    /// Most declarations (in particular the tens of thousands loaded from referenced type libraries) are never referenced.
    /// Eagerly creating a default <see cref="ConcurrentDictionary{TKey,TValue}"/> for each of them allocated a bucket array,
    /// a lock array and 4 x ProcessorCount lock objects per declaration. This set allocates nothing until the first
    /// reference is added and uses a small lock-striping level, since concurrent writers to one declaration are rare.
    /// The value of each entry is the key instance itself, so the stored instance for an equal key can be retrieved in O(1).
    /// </remarks>
    internal sealed class LazyReferenceSet<T> where T : class
    {
        private const int ConcurrencyLevel = 2;
        private const int InitialCapacity = 4;

        private ConcurrentDictionary<T, T> _items;

        /// <summary>Snapshot of the stored references (empty when none were ever added).</summary>
        public IEnumerable<T> Items
        {
            get
            {
                var items = Volatile.Read(ref _items);
                return items == null ? Enumerable.Empty<T>() : (IEnumerable<T>)items.Keys;
            }
        }

        public bool IsEmpty => Volatile.Read(ref _items)?.IsEmpty ?? true;

        /// <summary>Gets the stored instance equal to <paramref name="item"/>, if any.</summary>
        public bool TryGetStored(T item, out T stored)
        {
            var items = Volatile.Read(ref _items);
            if (items == null)
            {
                stored = null;
                return false;
            }
            return items.TryGetValue(item, out stored);
        }

        public bool TryRemove(T item)
        {
            var items = Volatile.Read(ref _items);
            return items != null && items.TryRemove(item, out _);
        }

        /// <summary>
        /// Adds <paramref name="item"/>; if an equal item is already stored, the stored instance is kept
        /// (same semantics as <c>AddOrUpdate(item, 1, (k, v) =&gt; 1)</c> on the previous dictionary).
        /// </summary>
        public void AddOrKeep(T item)
        {
            EnsureCreated().AddOrUpdate(item, item, (key, existing) => existing);
        }

        public void Clear()
        {
            Volatile.Write(ref _items, null);
        }

        /// <summary>Keeps only the items matching <paramref name="keep"/>.</summary>
        public void RetainWhere(Func<T, bool> keep)
        {
            var items = Volatile.Read(ref _items);
            if (items == null)
            {
                return;
            }

            var retained = items.Keys.Where(keep).ToList();
            if (retained.Count == 0)
            {
                Volatile.Write(ref _items, null);
                return;
            }

            var replacement = new ConcurrentDictionary<T, T>(ConcurrencyLevel, Math.Max(InitialCapacity, retained.Count));
            foreach (var item in retained)
            {
                replacement.TryAdd(item, item);
            }
            Volatile.Write(ref _items, replacement);
        }

        private ConcurrentDictionary<T, T> EnsureCreated()
        {
            var items = Volatile.Read(ref _items);
            if (items != null)
            {
                return items;
            }

            var created = new ConcurrentDictionary<T, T>(ConcurrencyLevel, InitialCapacity);
            return Interlocked.CompareExchange(ref _items, created, null) ?? created;
        }
    }
}
