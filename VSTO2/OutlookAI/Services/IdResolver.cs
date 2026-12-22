using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Security.Cryptography;
using System.Text;

namespace OutlookAI.Services
{
    /// <summary>
    /// Maps Outlook EntryIDs (long hex strings, opaque, prompt-injection-friendly)
    /// to short stable IDs we hand to the model. Round-trips while the
    /// <see cref="IdResolver"/> instance is alive (process lifetime is fine
    /// because conversation state is per-Inspector and dies on close). Forged
    /// short IDs throw <see cref="KeyNotFoundException"/>.
    /// </summary>
    public sealed class IdResolver
    {
        private readonly ConcurrentDictionary<string, MailItemId> _shortToEntry =
            new ConcurrentDictionary<string, MailItemId>(StringComparer.Ordinal);
        private readonly ConcurrentDictionary<string, string> _entryToShort =
            new ConcurrentDictionary<string, string>(StringComparer.Ordinal);

        /// <param name="storeId">
        /// The mailbox the item lives in. Outlook needs it to reopen anything
        /// outside the default mailbox.
        /// </param>
        public string Shorten(string entryId, string storeId = null)
        {
            if (string.IsNullOrEmpty(entryId)) throw new ArgumentException(nameof(entryId));
            var shortId = _entryToShort.GetOrAdd(entryId, Hash);
            _shortToEntry.AddOrUpdate(shortId,
                new MailItemId(entryId, storeId),
                (_, known) => known.StoreId == null && storeId != null ? new MailItemId(entryId, storeId) : known);
            return shortId;
        }

        public string Resolve(string shortId)
        {
            MailItemId id;
            if (TryResolve(shortId, out id)) return id.EntryId;
            throw new KeyNotFoundException("Unknown OutlookAI message id: " + shortId);
        }

        internal bool TryResolve(string shortId, out MailItemId id)
        {
            id = default(MailItemId);
            return shortId != null && _shortToEntry.TryGetValue(shortId, out id);
        }

        private static string Hash(string entryId)
        {
            using (var sha = SHA256.Create())
            {
                var hash = sha.ComputeHash(Encoding.UTF8.GetBytes(entryId));
                return Convert.ToBase64String(hash, 0, 9).Replace('+', '-').Replace('/', '_');
            }
        }
    }

    internal struct MailItemId
    {
        public MailItemId(string entryId, string storeId)
        {
            EntryId = entryId;
            StoreId = storeId;
        }

        public string EntryId { get; }
        public string StoreId { get; }
    }
}
