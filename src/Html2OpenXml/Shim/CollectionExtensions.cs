/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */

#if !NET8_0_OR_GREATER

namespace HtmlToOpenXml;

/// <summary>
/// Helper class that provide some extension methods to <see cref="IEnumerable{T}"/> API.
/// </summary>
static class CollectionExtensions
{
    /// <summary>
    /// Executes a <c>for-each</c> operation on an <see cref="IEnumerable{T}" /> in which iterations may run in parallelc.
    /// </summary>
    public static Task ForEachAsync<T>(this IEnumerable<T> source,
        ParallelOptions parallelOptions,
        Func<T, CancellationToken, Task> asyncAction)
    {
        var throttler = new SemaphoreSlim(initialCount: Math.Max(1, parallelOptions.MaxDegreeOfParallelism));
        var tasks = Enumerable.Select(source, async item =>
        {
            await throttler.WaitAsync(parallelOptions.CancellationToken).ConfigureAwait(false);
            if (parallelOptions.CancellationToken.IsCancellationRequested) return;

            try
            {
                await asyncAction(item, parallelOptions.CancellationToken).ConfigureAwait(false);
            }
            finally
            {
                throttler.Release();
            }
        });
        return Task.WhenAll(tasks);
    }

#if NET462
    /// <summary>
    /// Adds a value to the end of the sequence (fallback method for .Net 4.6.2).
    /// </summary>
    public static IEnumerable<TSource> Append<TSource>(this IEnumerable<TSource> source, TSource element)
    {
         if (source == null)
            throw new ArgumentNullException(nameof(source));

        var list = new List<TSource>(source) { element };
        return list;
    }
#endif

    /// <summary>
    /// Attempts to add the specified key and value to the dictionary.
    /// </summary>
    /// <param name="dictionary">The dictionary in which to insert the item.</param>
    /// <param name="key">The key of the element to add.</param>
    /// <param name="value">The value of the element to add. It can be <see langword="null"/>.</param>
    /// <returns><see langword="true"/> if the key/value pair was added to the dictionary successfully; otherwise, <see langword="false"/>.</returns>
    public static bool TryAdd<TKey,TValue>(this IDictionary<TKey, TValue> dictionary, TKey key, TValue value)
    {
        if (dictionary.ContainsKey(key))
            return false;
        dictionary.Add(key, value);
        return true;
    }

    /// <summary>
    /// Returns distinct elements from a sequence according to a specified key selector function.
    /// </summary>
    /// <typeparam name="TSource">The type of the elements of <paramref name="source" />.</typeparam>
    /// <typeparam name="TKey">The type of key to distinguish elements by.</typeparam>
    /// <param name="source">The sequence to remove duplicate elements from.</param>
    /// <param name="keySelector">A function to extract the key for each element.</param>
    /// <returns>An <see cref="IEnumerable{T}" /> that contains distinct elements from the source sequence.</returns>
    public static IEnumerable<TSource> DistinctBy<TSource, TKey>(
        this IEnumerable<TSource> source,
        Func<TSource, TKey> keySelector)
    {
        var seen = new HashSet<TKey>();

        foreach (var item in source)
        {
            if (seen.Add(keySelector(item)))
                yield return item;
        }
    }
}
#endif
