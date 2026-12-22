using System;
using System.Collections.Generic;
using System.Threading;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Remembers the folder tree while one question is answered. Walking every
    /// mailbox takes seconds on profiles with many stores, and one question
    /// often needs several searches; the next question walks again, so folders
    /// made in between are found. Shared by all panes of the Outlook process.
    /// </summary>
    public sealed class MailFolderCache
    {
        internal static readonly TimeSpan Lifetime = TimeSpan.FromMinutes(5);

        private readonly object _lock = new object();
        private IReadOnlyList<MailFolder> _folders;
        private int _storeCount;
        private DateTime _readAt;

        /// <summary>Held while the tree is walked, so parallel searches walk it once.</summary>
        internal SemaphoreSlim Walking { get; } = new SemaphoreSlim(1, 1);

        internal IReadOnlyList<MailFolder> Get(int storeCount, DateTime now)
        {
            lock (_lock)
            {
                var age = now - _readAt;
                return _folders != null && _storeCount == storeCount && age >= TimeSpan.Zero && age < Lifetime
                    ? _folders
                    : null;
            }
        }

        internal void Set(int storeCount, IReadOnlyList<MailFolder> folders, DateTime now)
        {
            lock (_lock)
            {
                _folders = folders;
                _storeCount = storeCount;
                _readAt = now;
            }
        }

        internal void Clear()
        {
            lock (_lock) _folders = null;
        }
    }
}
