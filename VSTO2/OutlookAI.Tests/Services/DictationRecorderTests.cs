using System;
using System.Threading.Tasks;
using OutlookAI.Services;
using OutlookAI.Tests.Helpers;
using Xunit;

namespace OutlookAI.Tests.Services
{
    public class DictationRecorderTests
    {
        private readonly FakeMicrophone _mic = new FakeMicrophone();

        [Fact]
        public async Task Stop_KeepsTheLastBufferTheDeviceStillHandsOver()
        {
            var recorder = DictationRecorder.Start(_mic);
            _mic.Hear(1, 2);
            recorder.Stop();
            Assert.False(_mic.Recording);
            Assert.False(recorder.Completion.IsCompleted);
            _mic.Hear(3, 4);
            _mic.ReportStopped();

            Assert.Equal(new byte[] { 1, 2, 3, 4 }, await recorder.Completion);
            Assert.True(_mic.Disposed);
        }

        [Fact]
        public async Task Stop_DoesNotWaitForeverForADeviceThatNeverReports()
        {
            var recorder = DictationRecorder.Start(_mic);
            _mic.Hear(1, 2);
            recorder.Stop();

            Assert.Same(recorder.Completion, await Task.WhenAny(recorder.Completion, Task.Delay(10000)));
            Assert.Equal(new byte[] { 1, 2 }, await recorder.Completion);
        }

        [Fact]
        public async Task Cancel_TurnsTheMicrophoneOffAndDiscardsTheAudio()
        {
            var recorder = DictationRecorder.Start(_mic);
            _mic.Hear(1, 2);
            recorder.Cancel();

            Assert.False(_mic.Recording);
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => recorder.Completion);
            _mic.ReportStopped();
            Assert.True(_mic.Disposed);
        }

        [Fact]
        public async Task TimeLimit_TurnsTheMicrophoneOffByItself()
        {
            var recorder = DictationRecorder.Start(_mic);
            for (int second = 0; second < DictationRecorder.MaxSeconds; second++)
            {
                Assert.True(_mic.Recording);
                _mic.Hear(new byte[DictationRecorder.BytesPerSecond]);
            }
            Assert.False(_mic.Recording);
            _mic.Hear(new byte[DictationRecorder.BytesPerSecond]);
            _mic.ReportStopped();

            Assert.Equal(DictationRecorder.MaxSeconds * DictationRecorder.BytesPerSecond, (await recorder.Completion).Length);
        }

        [Fact]
        public async Task TimeLimit_AlsoEndsARecordingWhoseDeviceStalls()
        {
            var recorder = DictationRecorder.Start(_mic, limitMs: 50);
            _mic.Hear(1, 2);

            Assert.Same(recorder.Completion, await Task.WhenAny(recorder.Completion, Task.Delay(10000)));
            Assert.Equal(new byte[] { 1, 2 }, await recorder.Completion);
            Assert.False(_mic.Recording);
        }

        [Fact]
        public async Task ADeviceThatStopsByItself_IsAnError()
        {
            var recorder = DictationRecorder.Start(_mic);
            _mic.ReportStopped();
            await Assert.ThrowsAsync<InvalidOperationException>(() => recorder.Completion);

            var unplugged = new FakeMicrophone();
            recorder = DictationRecorder.Start(unplugged);
            unplugged.ReportStopped(new TimeoutException("unplugged"));
            await Assert.ThrowsAsync<TimeoutException>(() => recorder.Completion);
        }

        [Fact]
        public void AMicrophoneThatDoesNotStart_Throws()
        {
            _mic.StartFails = new InvalidOperationException("in use");
            Assert.Equal("in use", Assert.Throws<InvalidOperationException>(() => DictationRecorder.Start(_mic)).Message);
        }
    }
}
