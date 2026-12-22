using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;

namespace OutlookAI.Services
{
    /// <summary>
    /// Cross-process lock for read-modify-write of a shared file (e.g. by
    /// several RDS sessions): an exclusive, delete-on-close lock file, released
    /// even if the holder's process dies, so it can never go stale.
    /// </summary>
    internal static class FileLock
    {
        private const int MissingRefusals = 5;

        /// <summary>Waits up to <paramref name="timeout"/>, then throws <see cref="TimeoutException"/>.</summary>
        public static FileStream Acquire(string lockPath, TimeSpan timeout)
        {
            var deadline = DateTime.UtcNow + timeout;
            FileStream held;
            while ((held = TryAcquire(lockPath, deadline)) == null) Thread.Sleep(50);
            return held;
        }

        /// <summary><see cref="Acquire"/> for long waits: holds no thread meanwhile.</summary>
        public static async Task<FileStream> AcquireAsync(string lockPath, TimeSpan timeout)
        {
            var deadline = DateTime.UtcNow + timeout;
            FileStream held;
            while ((held = TryAcquire(lockPath, deadline)) == null) await Task.Delay(50).ConfigureAwait(false);
            return held;
        }

        private static FileStream TryAcquire(string lockPath, DateTime deadline)
        {
            for (var refused = 1; ; refused++)
            {
                try
                {
                    return new FileStream(lockPath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None, 1, FileOptions.DeleteOnClose);
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    // Held by another writer, or its delete still pending (which
                    // surfaces as access denied). A missing file that we may not
                    // create is a real permission problem, but a delete that
                    // ends right here looks the same once, so ask again first.
                    if (ex is UnauthorizedAccessException && !File.Exists(lockPath))
                    {
                        if (refused == MissingRefusals) throw;
                        Thread.Sleep(10);
                        continue;
                    }
                    if (DateTime.UtcNow >= deadline) throw new TimeoutException("Timed out waiting for " + lockPath, ex);
                    return null;
                }
            }
        }
    }
}
