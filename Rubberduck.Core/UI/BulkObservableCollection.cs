using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Linq;

namespace Rubberduck.UI
{
    /// <summary>
    /// <see cref="ObservableCollection{T}"/> with bulk operations that raise a single <see cref="NotifyCollectionChangedAction.Reset"/>
    /// instead of one notification per item.
    /// </summary>
    /// <remarks>
    /// A sorted/grouped/filtered <c>ListCollectionView</c> re-processes its view for every Add/Remove notification. For
    /// tens of thousands of items (e.g. inspection results of a large project) per-item notifications froze the VBE's UI
    /// thread for minutes; one Reset makes the view sort and group once.
    /// </remarks>
    public class BulkObservableCollection<T> : ObservableCollection<T>
    {
        /// <summary>Replaces the whole content with <paramref name="items"/> and raises one Reset.</summary>
        public void ReplaceAll(IEnumerable<T> items)
        {
            CheckReentrancy();
            Items.Clear();
            foreach (var item in items ?? Enumerable.Empty<T>())
            {
                Items.Add(item);
            }
            RaiseReset();
        }

        /// <summary>Removes every item contained in <paramref name="toRemove"/> and raises one Reset (if anything was removed).</summary>
        public int RemoveAll(IEnumerable<T> toRemove)
        {
            CheckReentrancy();
            var remove = new HashSet<T>(toRemove ?? Enumerable.Empty<T>());
            if (remove.Count == 0)
            {
                return 0;
            }

            var kept = Items.Where(item => !remove.Contains(item)).ToList();
            var removed = Items.Count - kept.Count;
            if (removed == 0)
            {
                return 0;
            }

            Items.Clear();
            foreach (var item in kept)
            {
                Items.Add(item);
            }
            RaiseReset();
            return removed;
        }

        private void RaiseReset()
        {
            OnPropertyChanged(new PropertyChangedEventArgs(nameof(Count)));
            OnPropertyChanged(new PropertyChangedEventArgs("Item[]"));
            OnCollectionChanged(new NotifyCollectionChangedEventArgs(NotifyCollectionChangedAction.Reset));
        }
    }
}
