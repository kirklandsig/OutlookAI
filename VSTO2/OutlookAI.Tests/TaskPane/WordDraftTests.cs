using System;
using System.Runtime.InteropServices;
using OutlookAI.TaskPane;
using Xunit;

namespace OutlookAI.Tests.TaskPane
{
    public class WordDraftTests
    {
        // Only the Word members used for a plain paragraph at the start of a reply.
        public sealed class Editor
        {
            public Editor Application => this;
            public Editor UndoRecord => this;
            public bool UndoOpen;
            public void StartCustomRecord(string name) => UndoOpen = true;
            public void EndCustomRecord() => UndoOpen = false;

            public int TrackingError;
            public bool Tracking;
            public bool TrackRevisions
            {
                get
                {
                    if (TrackingError != 0) throw new COMException("Unavailable", TrackingError);
                    return Tracking;
                }
                set
                {
                    Assert.Equal(0, TrackingError);
                    Tracking = value;
                }
            }

            public Editor Range(int start, int end) => this;
            public bool[] Information { get; } = new bool[13];
            public Editor ListFormat => this;
            public void RemoveNumbers() { }
            public string Body = "Existing reply";
            public Exception InsertError;
            public int InsertAttempts;
            public void InsertBefore(string text)
            {
                InsertAttempts++;
                Assert.True(UndoOpen);
                Assert.False(Tracking);
                if (InsertError != null) throw InsertError;
                Body = text + Body;
            }
        }

        [Fact]
        public void PlainTextReply_InsertsOnceWithoutSettingUnavailableTracking()
        {
            var editor = new Editor { TrackingError = unchecked((int)0x800A11FD) };

            WordDraft.InsertAtStart(editor, "Hello\r\nthere");

            Assert.Equal("Hello\rthere\r\rExisting reply", editor.Body);
            Assert.False(editor.UndoOpen);
        }

        [Fact]
        public void OtherTrackingErrors_StopBeforeEditing()
        {
            var editor = new Editor { TrackingError = unchecked((int)0x80004005) };

            var error = Assert.Throws<COMException>(() => WordDraft.InsertAtStart(editor, "Hello"));

            Assert.Equal(editor.TrackingError, error.ErrorCode);
            Assert.Equal("Existing reply", editor.Body);
            Assert.False(editor.UndoOpen);
        }

        [Fact]
        public void FailedInsert_RestoresTrackingAndEndsUndoWithoutRetrying()
        {
            var error = new COMException("Insert failed", unchecked((int)0x800A11FD));
            var editor = new Editor { Tracking = true, InsertError = error };

            Assert.Same(error, Assert.Throws<COMException>(() => WordDraft.InsertAtStart(editor, "Hello")));
            Assert.Equal(1, editor.InsertAttempts);
            Assert.True(editor.Tracking);
            Assert.False(editor.UndoOpen);
        }
    }
}
