using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using NAudio.Wave;

namespace OutlookAI.Services
{
    /// <summary>
    /// One microphone recording, kept in memory as mono PCM16. It ends by Stop,
    /// after <see cref="MaxSeconds"/>, or by Cancel, which discards the audio.
    /// <see cref="Completion"/> delivers it once the device has handed over its
    /// last buffer, so the final word isn't cut off.
    /// </summary>
    internal sealed class DictationRecorder
    {
        internal const int MaxSeconds = 120;
        internal const int BytesPerSecond = RealtimeVoiceService.SampleRate * 2;
        private const int LastBufferMs = 1000;

        private readonly IWaveIn _device;
        private readonly MemoryStream _audio = new MemoryStream();
        private readonly TaskCompletionSource<byte[]> _done =
            new TaskCompletionSource<byte[]>(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly object _sync = new object();
        private Timer _lastBuffer;
        private Timer _limit;
        private bool _stopping;
        private bool _discard;
        private bool _finished;

        public Task<byte[]> Completion => _done.Task;

        private DictationRecorder(IWaveIn device)
        {
            _device = device;
            _device.DataAvailable += OnData;
            _device.RecordingStopped += OnStopped;
        }

        public static DictationRecorder Start()
        {
            if (WaveInEvent.DeviceCount == 0)
                throw new InvalidOperationException("No microphone found. In a remote desktop session, "
                    + "turn on audio recording in the connection's Local Resources settings.");
            return Start(new WaveInEvent
            {
                WaveFormat = new WaveFormat(RealtimeVoiceService.SampleRate, 16, 1),
                BufferMilliseconds = 50
            });
        }

        internal static DictationRecorder Start(IWaveIn device, int limitMs = (MaxSeconds + 1) * 1000)
        {
            var recorder = new DictationRecorder(device);
            try
            {
                device.StartRecording();
                // The audio can't show the limit when the device stalls, such as
                // a remote session's microphone after a disconnect.
                lock (recorder._sync)
                    if (!recorder._finished) recorder._limit = new Timer(_ => recorder.Stop(), null, limitMs, Timeout.Infinite);
                return recorder;
            }
            catch
            {
                recorder.Cancel();
                throw;
            }
        }

        public void Stop()
        {
            lock (_sync)
            {
                if (_stopping || _finished) return;
                _stopping = true;
                // A device that never reports back must not leave the caller waiting.
                _lastBuffer = new Timer(_ => Finish(null), null, LastBufferMs, Timeout.Infinite);
            }
            try { _device.StopRecording(); }
            catch (Exception ex) { Finish(ex); }
        }

        public void Cancel()
        {
            lock (_sync) _discard = true;
            _done.TrySetCanceled();
            Stop();
        }

        private void OnData(object sender, WaveInEventArgs e)
        {
            lock (_sync)
            {
                if (_finished || _discard) return;
                var room = MaxSeconds * BytesPerSecond - _audio.Length;
                _audio.Write(e.Buffer, 0, (int)Math.Min(room, e.BytesRecorded));
                if (e.BytesRecorded < room) return;
            }
            Stop();
        }

        private void OnStopped(object sender, StoppedEventArgs e)
        {
            bool expected;
            lock (_sync) expected = _stopping;
            Finish(e.Exception ?? (expected ? null
                : new InvalidOperationException("The microphone stopped unexpectedly. Please try again.")));
        }

        private void Finish(Exception error)
        {
            byte[] audio;
            lock (_sync)
            {
                if (_finished) return;
                _finished = true;
                audio = _audio.ToArray();
                _audio.Dispose();
                _lastBuffer?.Dispose();
                _limit?.Dispose();
            }
            _device.DataAvailable -= OnData;
            _device.RecordingStopped -= OnStopped;
            try { _device.Dispose(); }
            catch (Exception) { /* the recording is over either way */ }

            if (error != null) _done.TrySetException(error);
            else _done.TrySetResult(audio);
        }
    }
}
