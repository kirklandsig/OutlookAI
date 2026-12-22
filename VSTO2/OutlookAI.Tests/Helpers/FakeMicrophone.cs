using System;
using NAudio.Wave;

namespace OutlookAI.Tests.Helpers
{
    /// <summary>A microphone that delivers its last buffer after StopRecording, as a real one does.</summary>
    internal sealed class FakeMicrophone : IWaveIn
    {
        public WaveFormat WaveFormat { get; set; }
        public bool Recording { get; private set; }
        public bool Disposed { get; private set; }
        public Exception StartFails { get; set; }
        public event EventHandler<WaveInEventArgs> DataAvailable;
        public event EventHandler<StoppedEventArgs> RecordingStopped;

        public void StartRecording()
        {
            if (StartFails != null) throw StartFails;
            Recording = true;
        }

        public void StopRecording() => Recording = false;
        public void Dispose() => Disposed = true;

        public void Hear(params byte[] audio) => DataAvailable?.Invoke(this, new WaveInEventArgs(audio, audio.Length));
        public void ReportStopped(Exception error = null) => RecordingStopped?.Invoke(this, new StoppedEventArgs(error));
    }
}
