using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Runs long Outlook work on the UI thread as a sequence of small steps, in
    /// short slices with a gap between them. Outlook stays responsive and Stop
    /// takes effect.
    /// </summary>
    internal sealed class UiSlices
    {
        private const int SliceMs = 40;
        private const int GapMs = 5;

        private readonly OutlookThreadMarshaller _marshaller;

        public UiSlices(OutlookThreadMarshaller marshaller)
        {
            _marshaller = marshaller;
        }

        public bool OnUiThread => Thread.CurrentThread.ManagedThreadId == _marshaller.UiThreadId;

        public T Get<T>(Func<T> read, CancellationToken ct) => _marshaller.RunAsync(read, ct).GetAwaiter().GetResult();

        public void Run(IEnumerable<bool> steps, CancellationToken ct)
        {
            var step = steps.GetEnumerator();
            try
            {
                while (Get(() => RunSlice(step, ct), ct))
                {
                    if (ct.WaitHandle.WaitOne(GapMs)) ct.ThrowIfCancellationRequested();
                }
            }
            finally
            {
                Get(() => { step.Dispose(); return true; }, CancellationToken.None);
            }
        }

        private static bool RunSlice(IEnumerator<bool> step, CancellationToken ct)
        {
            var clock = Stopwatch.StartNew();
            do
            {
                ct.ThrowIfCancellationRequested();
                if (!step.MoveNext()) return false;
            }
            while (clock.ElapsedMilliseconds < SliceMs);
            return true;
        }
    }
}
