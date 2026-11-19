using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using System.Windows.Data;
using NUnit.Framework;
using Rubberduck.UI;

namespace RubberduckTests.UI
{
    /// <summary>Regression tests for PERFORMANCE_REPORT.md finding P2 (inspection results froze the UI thread).</summary>
    [TestFixture]
    [Category("Performance")]
    public class BulkObservableCollectionTests
    {
        [Test]
        public void ReplaceAllRaisesASingleReset()
        {
            var collection = new BulkObservableCollection<int> { 1, 2, 3 };
            var events = new List<NotifyCollectionChangedAction>();
            collection.CollectionChanged += (s, e) => events.Add(e.Action);

            collection.ReplaceAll(Enumerable.Range(10, 1000));

            CollectionAssert.AreEqual(new[] { NotifyCollectionChangedAction.Reset }, events);
            Assert.AreEqual(1000, collection.Count);
            Assert.AreEqual(10, collection[0]);
        }

        [Test]
        public void ReplaceAllWithNullClears()
        {
            var collection = new BulkObservableCollection<int> { 1, 2 };

            collection.ReplaceAll(null);

            Assert.AreEqual(0, collection.Count);
        }

        [Test]
        public void RemoveAllRemovesOnlyGivenItemsWithOneReset()
        {
            var collection = new BulkObservableCollection<string>();
            collection.ReplaceAll(new[] { "a", "b", "c", "d" });
            var events = 0;
            collection.CollectionChanged += (s, e) => events++;

            var removed = collection.RemoveAll(new[] { "b", "d", "x" });

            Assert.AreEqual(2, removed);
            CollectionAssert.AreEqual(new[] { "a", "c" }, collection);
            Assert.AreEqual(1, events);
        }

        [Test]
        public void RemoveAllWithNothingToRemoveRaisesNothing()
        {
            var collection = new BulkObservableCollection<string>();
            collection.ReplaceAll(new[] { "a" });
            var events = 0;
            collection.CollectionChanged += (s, e) => events++;

            Assert.AreEqual(0, collection.RemoveAll(new[] { "z" }));
            Assert.AreEqual(0, collection.RemoveAll(new string[0]));
            Assert.AreEqual(0, events);
        }

        [Test]
        [Apartment(ApartmentState.STA)]
        public void SortedGroupedViewOverManyItemsIsRebuiltQuickly()
        {
            var collection = new BulkObservableCollection<Item>();
            var view = (ListCollectionView)CollectionViewSource.GetDefaultView(collection);
            view.CustomSort = new ItemComparer();
            view.Filter = item => ((Item)item).Value % 7 != 0;
            view.GroupDescriptions.Add(new PropertyGroupDescription(nameof(Item.Group)));
            var items = Enumerable.Range(0, 40000).Select(i => new Item { Value = (i * 7919) % 40000, Group = "G" + (i % 50) }).ToList();
            var watch = Stopwatch.StartNew();

            collection.ReplaceAll(items);
            view.Refresh();

            watch.Stop();
            Assert.AreEqual(40000 - 40000 / 7 - 1, view.Count);
            Assert.Less(watch.ElapsedMilliseconds, 5000, $"Rebuilding the view took {watch.ElapsedMilliseconds} ms.");
        }

        public sealed class Item
        {
            public int Value { get; set; }
            public string Group { get; set; }
        }

        private sealed class ItemComparer : IComparer
        {
            public int Compare(object x, object y) => ((Item)x).Value.CompareTo(((Item)y).Value);
        }
    }
}
