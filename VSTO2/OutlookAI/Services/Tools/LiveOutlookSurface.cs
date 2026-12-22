using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using OutlookAI.Services;
using OutlookAI.Services.Export;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Production <see cref="IOutlookSurface"/> implementation. Wraps Outlook
    /// OOM with explicit STA marshalling via <see cref="OutlookThreadMarshaller"/>.
    /// Every public method blocks the calling thread (which is typically the
    /// chat-service task thread) while the OOM call runs on the Outlook UI
    /// thread. Each method catches <see cref="COMException"/> and returns
    /// graceful defaults (null/empty) so the tool layer can surface a
    /// structured <c>{"error":...}</c> back to the model.
    /// </summary>
    public sealed class LiveOutlookSurface : IOutlookSurface
    {
        private readonly Outlook.Application _application;
        private readonly OutlookThreadMarshaller _marshaller;
        private readonly IdResolver _ids;
        private readonly Outlook.Inspector _composeInspector;
        private readonly Outlook.Explorer _explorer;     // Phase 3a
        private readonly MailQueryEngine _mail;
        private readonly OutlookCalendarReader _calendarReader;
        private readonly CalendarEngine _calendar;
        private const int MaxAppointmentWindows = 5;
        private int _appointmentWindows;
        // 32 KB hard cap on body bytes (in characters; close enough for ASCII).
        private const int MaxBodyChars = 32 * 1024;

        public LiveOutlookSurface(
            Outlook.Application application,
            OutlookThreadMarshaller marshaller,
            IdResolver ids,
            Outlook.Inspector composeInspector,
            Outlook.Explorer explorer,
            MailFolderCache folderCache,
            IFolderClassifier classifier = null)
        {
            _application = application ?? throw new ArgumentNullException(nameof(application));
            _marshaller = marshaller ?? throw new ArgumentNullException(nameof(marshaller));
            _ids = ids ?? throw new ArgumentNullException(nameof(ids));
            _composeInspector = composeInspector;
            _explorer = explorer;
            _mail = new MailQueryEngine(
                marshaller, new OutlookMailReader(application, explorer), ids,
                folderCache ?? throw new ArgumentNullException(nameof(folderCache)),
                classifier ?? new FolderClassifier());
            _calendarReader = new OutlookCalendarReader(application, explorer, ids);
            _calendar = new CalendarEngine(new UiSlices(marshaller), _calendarReader);
        }

        public ComposeStateResult GetCurrentComposeState(bool includeFullBody) =>
            Run(() =>
            {
                if (_composeInspector == null) return EmptyCompose();
                var item = _composeInspector.CurrentItem as Outlook.MailItem;
                if (item == null) return EmptyCompose();

                var body = item.Body ?? "";
                bool truncated = false;
                if (!includeFullBody && body.Length > 1000)
                {
                    body = body.Substring(0, 1000);
                    truncated = true;
                }
                else if (body.Length > MaxBodyChars)
                {
                    body = body.Substring(0, MaxBodyChars);
                    truncated = true;
                }

                var attachments = new List<AttachmentSummary>();
                try
                {
                    foreach (Outlook.Attachment att in item.Attachments)
                    {
                        attachments.Add(new AttachmentSummary
                        {
                            Filename = att.FileName,
                            SizeBytes = att.Size,
                        });
                    }
                }
                catch (COMException) { /* ignore */ }

                InReplyTo reply = null;
                try
                {
                    var conv = item.GetConversation();
                    if (conv != null)
                    {
                        var msgs = new List<ThreadMessage>();
                        var table = conv.GetTable();
                        while (!table.EndOfTable)
                        {
                            var row = table.GetNextRow();
                            var entry = row["EntryID"]?.ToString();
                            if (string.IsNullOrEmpty(entry)) continue;
                            var threadItem = _application.Session.GetItemFromID(entry) as Outlook.MailItem;
                            if (threadItem == null) continue;
                            msgs.Add(new ThreadMessage
                            {
                                From = threadItem.SenderName ?? threadItem.SenderEmailAddress ?? "",
                                ReceivedAt = ToOffset(threadItem.ReceivedTime),
                                Snippet = MailText.Snippet(threadItem.Body),
                            });
                            if (msgs.Count >= 5) break;
                        }
                        reply = new InReplyTo
                        {
                            ThreadTopic = item.ConversationTopic ?? "",
                            LastNMessages = msgs,
                        };
                    }
                }
                catch (COMException) { /* ignore */ }
                catch (Exception) { /* defensive */ }

                Outlook.AddressEntry sender = null;
                try { sender = _application.Session.CurrentUser?.AddressEntry; } catch (COMException) { }

                return new ComposeStateResult
                {
                    Subject = item.Subject ?? "",
                    ToRecipients = SplitAddresses(item.To),
                    CcRecipients = SplitAddresses(item.CC),
                    BccRecipients = SplitAddresses(item.BCC),
                    SenderName = sender?.Name ?? _application.Session.CurrentUser?.Name ?? "",
                    SenderEmail = TryGetSmtp(sender) ?? "",
                    BodyPlaintext = body,
                    BodyTruncated = truncated,
                    Attachments = attachments,
                    InReplyTo = reply,
                };
            }) ?? EmptyCompose();

        public void BeginTurn()
        {
            _mail.ForgetFolders();
            Interlocked.Exchange(ref _appointmentWindows, 0);
        }

        public CalendarResult ReadCalendar(CalendarQuery query, CancellationToken ct = default(CancellationToken))
            => _calendar.Read(query, ct);

        public AppointmentDetail ReadAppointment(string appointmentId, CancellationToken ct = default(CancellationToken))
            => _marshaller.RunAsync(() => _calendarReader.ReadDetail(appointmentId), ct).GetAwaiter().GetResult();

        public void OpenNewAppointment(NewAppointment appointment, CancellationToken ct = default(CancellationToken))
        {
            if (Interlocked.Increment(ref _appointmentWindows) > MaxAppointmentWindows)
                throw new MailAccessException("too_many_windows",
                    MaxAppointmentWindows + " appointments are open already. Ask the user to save those, then offer the rest.");
            _marshaller.RunAsync(() => { _calendarReader.OpenNew(appointment); return true; }, ct).GetAwaiter().GetResult();
        }

        public FolderListResult ListFolders(CancellationToken ct = default(CancellationToken)) => _mail.ListFolders(ct);

        public SearchResult SearchMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken))
            => _mail.Search(args, ct);

        public CountResult CountMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken))
            => _mail.Count(args, ct);

        public AggregationResult AggregateMessages(AggregateMessagesArgs args, CancellationToken ct = default(CancellationToken))
            => _mail.Aggregate(args, ct);

        public RecentThreadsResult ListRecentThreadsWith(string recipientEmail, int maxThreads, CancellationToken ct = default(CancellationToken))
            => _mail.RecentThreads(recipientEmail, maxThreads, ct);

        public MessageDetail ReadMessage(string messageId, bool includeFullBody) =>
            Run(() =>
            {
                try
                {
                    var item = OpenItem(messageId) as Outlook.MailItem;
                    if (item == null) return null;

                    var body = item.Body ?? "";
                    bool truncated = false;
                    if (body.Length > MaxBodyChars)
                    {
                        body = body.Substring(0, MaxBodyChars);
                        truncated = true;
                    }
                    if (!includeFullBody && body.Length > 1000)
                    {
                        body = body.Substring(0, 1000);
                        truncated = true;
                    }

                    var attachments = new List<AttachmentSummary>();
                    try
                    {
                        foreach (Outlook.Attachment att in item.Attachments)
                        {
                            attachments.Add(new AttachmentSummary
                            {
                                Filename = att.FileName,
                                SizeBytes = att.Size,
                            });
                        }
                    }
                    catch (COMException) { }

                    return new MessageDetail
                    {
                        Id = messageId,
                        Subject = item.Subject ?? "",
                        From = item.SenderName ?? item.SenderEmailAddress ?? "",
                        To = SplitAddresses(item.To),
                        Cc = SplitAddresses(item.CC),
                        ReceivedAt = ToOffset(item.ReceivedTime),
                        BodyPlaintext = body,
                        BodyTruncated = truncated,
                        Attachments = attachments,
                        InReplyToMessageId = null,
                        ConversationTopic = item.ConversationTopic ?? "",
                    };
                }
                catch (COMException) { return null; }
                catch (KeyNotFoundException) { return null; }
            });

        public IReadOnlyList<MessageDetail> ReadMessages(string[] ids, bool includeBody, int maxItems, CancellationToken ct = default(CancellationToken))
        {
            if (ids == null || ids.Length == 0) return new MessageDetail[0];
            if (maxItems < 1) maxItems = 1;
            if (maxItems > 100) maxItems = 100;

            var capped = ids.Take(maxItems).ToArray();
            var results = new List<MessageDetail>(capped.Length);

            // One UI-thread call per message, so Outlook stays usable in between.
            foreach (var shortId in capped)
            {
                var message = Run(() =>
                {
                    try
                    {
                        var item = OpenItem(shortId) as Outlook.MailItem;
                        return item == null ? null : BuildMessageDetail(shortId, item, includeBody);
                    }
                    catch (COMException ex)
                    {
                        OutlookAI.Diagnostics.TraceLog.Write("ReadMessages COMException id=" + shortId + ": " + ex.Message, "LiveOutlookSurface");
                        return null;
                    }
                }, ct);
                if (message != null) results.Add(message);
            }

            return results;
        }

        // Builds a MessageDetail for a single MailItem. Mirrors ReadMessage's
        // projection so the bulk and single tools return identical shapes.
        private MessageDetail BuildMessageDetail(string shortId, Outlook.MailItem item, bool includeBody)
        {
            var body = "";
            bool truncated = false;
            if (includeBody)
            {
                try { body = item.Body ?? ""; } catch (COMException) { }
                if (body.Length > MaxBodyChars)
                {
                    body = body.Substring(0, MaxBodyChars);
                    truncated = true;
                }
            }

            var attachments = new List<AttachmentSummary>();
            try
            {
                foreach (Outlook.Attachment att in item.Attachments)
                {
                    attachments.Add(new AttachmentSummary
                    {
                        Filename = att.FileName,
                        SizeBytes = att.Size,
                    });
                }
            }
            catch (COMException) { }

            string subject = ""; try { subject = item.Subject ?? ""; } catch (COMException) { }
            string sender = ""; try { sender = item.SenderName ?? item.SenderEmailAddress ?? ""; } catch (COMException) { }
            string to = ""; try { to = item.To ?? ""; } catch (COMException) { }
            string cc = ""; try { cc = item.CC ?? ""; } catch (COMException) { }
            DateTimeOffset receivedAt = DateTimeOffset.MinValue;
            try { receivedAt = ToOffset(item.ReceivedTime); } catch (COMException) { }
            string conversationTopic = ""; try { conversationTopic = item.ConversationTopic ?? ""; } catch (COMException) { }

            return new MessageDetail
            {
                Id = shortId,
                Subject = subject,
                From = sender,
                To = SplitAddresses(to),
                Cc = SplitAddresses(cc),
                ReceivedAt = receivedAt,
                BodyPlaintext = body,
                BodyTruncated = truncated,
                Attachments = attachments,
                InReplyToMessageId = null,
                ConversationTopic = conversationTopic,
            };
        }

        public FileSavedResult ExportExcel(ExportExcelArgs args, CancellationToken ct = default(CancellationToken))
        {
            if (args == null) throw new ArgumentNullException(nameof(args));

            ct.ThrowIfCancellationRequested();
            var pathResolver = new ExportPathResolver();
            var baseDir = pathResolver.ResolveBaseDir();
            try
            {
                pathResolver.EnsureExists();
            }
            catch (Exception ex) when (IsExpectedPathUnavailable(ex))
            {
                throw new ExportException("path_unavailable", ex.Message, ex);
            }

            var filename = ExportFilenameSanitizer.Build(args.FilenameHint, ".xlsx", DateTimeOffset.Now, candidate => File.Exists(Path.Combine(baseDir, candidate)));
            var fullPath = Path.Combine(baseDir, filename);

            try
            {
                var typedRows = new List<object[]>();
                for (var r = 0; r < args.Rows.Count; r++)
                {
                    ct.ThrowIfCancellationRequested();
                    var row = new object[args.Columns.Count];
                    for (var c = 0; c < args.Columns.Count; c++)
                    {
                        ct.ThrowIfCancellationRequested();
                        row[c] = ExcelCellCoercer.Coerce(args.Rows[r][c], args.Columns[c].Type);
                    }
                    typedRows.Add(row);
                }

                using (var workbook = ExcelWorkbookBuilder.Build(args.SheetName, args.Columns, typedRows))
                {
                    using (var stream = new MemoryStream())
                    {
                        workbook.SaveAs(stream);
                        ct.ThrowIfCancellationRequested();
                        stream.Position = 0;
                        try
                        {
                            SaveNewFile(stream, fullPath);
                        }
                        catch (IOException ex) when (IsSharingViolation(ex) || IsAlreadyExists(ex))
                        {
                            filename = ExportFilenameSanitizer.Build(args.FilenameHint + "-2", ".xlsx", DateTimeOffset.Now, candidate => File.Exists(Path.Combine(baseDir, candidate)));
                            fullPath = Path.Combine(baseDir, filename);
                            ct.ThrowIfCancellationRequested();
                            stream.Position = 0;
                            try
                            {
                                SaveNewFile(stream, fullPath);
                            }
                            catch (IOException retryEx) when (IsSharingViolation(retryEx))
                            {
                                throw new ExportException("file_locked", retryEx.Message, retryEx);
                            }
                            catch (IOException retryEx) when (IsDiskFull(retryEx))
                            {
                                throw new ExportException("disk_full", retryEx.Message, retryEx);
                            }
                            catch (IOException retryEx)
                            {
                                throw new ExportException("excel_build_failed", retryEx.Message, retryEx);
                            }
                        }
                    }
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (ExportException) { throw; }
            catch (IOException ex) when (IsDiskFull(ex))
            {
                throw new ExportException("disk_full", ex.Message, ex);
            }
            catch (IOException ex) when (IsSharingViolation(ex))
            {
                throw new ExportException("file_locked", ex.Message, ex);
            }
            catch (Exception ex)
            {
                throw new ExportException("excel_build_failed", ex.Message, ex);
            }

            var info = new FileInfo(fullPath);
            return new FileSavedResult
            {
                Path = fullPath,
                FileUrl = new Uri(fullPath).AbsoluteUri,
                Format = "xlsx",
                Bytes = info.Length,
                Filename = filename,
            };
        }

        public FileSavedResult ExportPdf(ExportPdfArgs args, CancellationToken ct = default(CancellationToken))
        {
            if (args == null) throw new ArgumentNullException(nameof(args));

            ct.ThrowIfCancellationRequested();
            var pathResolver = Globals.ThisAddIn?.ExportPathResolver ?? new ExportPathResolver();
            string baseDir;
            try
            {
                baseDir = pathResolver.ResolveBaseDir();
                pathResolver.EnsureExists();
            }
            catch (Exception ex) when (IsExpectedPathUnavailable(ex))
            {
                throw new ExportException("path_unavailable", ex.Message, ex);
            }

            var generatedAt = DateTimeOffset.Now;
            var filename = ExportFilenameSanitizer.Build(args.FilenameHint, ".pdf", generatedAt, candidate => File.Exists(Path.Combine(baseDir, candidate)));
            var fullPath = Path.Combine(baseDir, filename);
            var tempPath = Path.Combine(baseDir, "." + Guid.NewGuid().ToString("N") + ".tmp.pdf");

            try
            {
                ct.ThrowIfCancellationRequested();
                var template = LoadPrintTemplateHtml();
                var html = new PrintTemplateRenderer(template).Render(args.Title ?? args.FilenameHint, args.Subtitle, args.ContentMarkdown, generatedAt);

                ct.ThrowIfCancellationRequested();
                var pdfRenderer = Globals.ThisAddIn?.PdfRenderer;
                if (pdfRenderer == null)
                {
                    throw new ExportException("pdf_render_failed", "PdfRenderer not initialized");
                }

                pdfRenderer.RenderAsync(html, tempPath, ct).GetAwaiter().GetResult();
                ct.ThrowIfCancellationRequested();

                try
                {
                    File.Move(tempPath, fullPath);
                }
                catch (IOException ex) when (IsSharingViolation(ex) || IsAlreadyExists(ex))
                {
                    filename = ExportFilenameSanitizer.Build(args.FilenameHint + "-2", ".pdf", DateTimeOffset.Now, candidate => File.Exists(Path.Combine(baseDir, candidate)));
                    fullPath = Path.Combine(baseDir, filename);
                    ct.ThrowIfCancellationRequested();
                    File.Move(tempPath, fullPath);
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (ExportException) { throw; }
            catch (IOException ex) when (IsDiskFull(ex))
            {
                throw new ExportException("disk_full", ex.Message, ex);
            }
            catch (IOException ex) when (IsSharingViolation(ex))
            {
                throw new ExportException("file_locked", ex.Message, ex);
            }
            catch (Exception ex)
            {
                throw new ExportException("pdf_render_failed", ex.Message, ex);
            }
            finally
            {
                TryDeleteTempFile(tempPath);
            }

            var info = new FileInfo(fullPath);
            return new FileSavedResult
            {
                Path = fullPath,
                FileUrl = new Uri(fullPath).AbsoluteUri,
                Format = "pdf",
                Bytes = info.Length,
                Filename = filename,
            };
        }

        public CreatedDraft CreateDraft(CreateDraftArgs args, CancellationToken ct = default(CancellationToken)) =>
            Run(() =>
            {
                try
                {
                    Outlook.MailItem draft;
                    if (!string.IsNullOrEmpty(args.InReplyToMessageId))
                    {
                        draft = OpenMessage(args.InReplyToMessageId).Reply();
                    }
                    else
                    {
                        draft = (Outlook.MailItem)_application.CreateItem(Outlook.OlItemType.olMailItem);
                    }

                    draft.Subject = args.Subject ?? "";
                    if (string.IsNullOrEmpty(args.InReplyToMessageId))
                        draft.Body = args.BodyPlaintext ?? "";
                    else if (draft.BodyFormat == Outlook.OlBodyFormat.olFormatPlain)
                        draft.Body = (args.BodyPlaintext ?? "").Trim() + "\r\n\r\n" + draft.Body;
                    else
                        draft.HTMLBody = MailHtml.InsertAtStart(draft.HTMLBody, args.BodyPlaintext);
                    if (args.To != null && args.To.Count > 0)
                        draft.To = string.Join("; ", args.To);
                    if (args.Cc != null && args.Cc.Count > 0)
                        draft.CC = string.Join("; ", args.Cc);
                    draft.Save();
                    return new CreatedDraft
                    {
                        DraftId = _ids.Shorten(draft.EntryID),
                        Location = "Drafts",
                    };
                }
                catch (COMException ex)
                {
                    throw new InvalidOperationException("CreateDraft failed: " + ex.Message, ex);
                }
            }, ct);

        public void MarkAsRead(string messageId, bool read, CancellationToken ct = default(CancellationToken))
            => ChangeMessage(messageId, item => item.UnRead = !read, ct);

        public void FlagMessage(string messageId, string flag, CancellationToken ct = default(CancellationToken))
            => ChangeMessage(messageId, item =>
            {
                switch (flag)
                {
                    case "todo": item.FlagStatus = Outlook.OlFlagStatus.olFlagMarked; break;
                    case "complete": item.FlagStatus = Outlook.OlFlagStatus.olFlagComplete; break;
                    default: item.FlagStatus = Outlook.OlFlagStatus.olNoFlag; break;
                }
            }, ct);

        public void SetCategory(string messageId, string category, CancellationToken ct = default(CancellationToken))
            => ChangeMessage(messageId, item => item.Categories = category ?? "", ct);

        // Runs with the caller's token, so a change still queued for the
        // Outlook UI thread when the user presses Stop is dropped.
        private void ChangeMessage(string messageId, Action<Outlook.MailItem> change, CancellationToken ct) =>
            Run(() =>
            {
                var item = OpenMessage(messageId);
                try
                {
                    change(item);
                    item.Save();
                }
                catch (Exception ex)
                {
                    throw new MailAccessException("change_not_saved", "Outlook did not save the change: " + ex.Message, ex);
                }
                return true;
            }, ct);

        // Message ids carry their mailbox: without it Outlook looks only in
        // the default store and misses shared mailboxes and PST files.
        private object OpenItem(string messageId)
        {
            MailItemId id;
            if (!_ids.TryResolve(messageId, out id)) return null;
            return _application.Session.GetItemFromID(id.EntryId, OutlookMailReader.Store(id.StoreId));
        }

        private Outlook.MailItem OpenMessage(string messageId)
        {
            object item;
            try { item = OpenItem(messageId); }
            catch (COMException ex)
            {
                throw new MailAccessException("message_not_found",
                    "Outlook could not open that message; it may have been moved or deleted. Search again for its current id. (" + ex.Message + ")", ex);
            }
            if (item == null) throw new MailAccessException("message_not_found", "Unknown message_id. Use an id returned by a search.");
            return item as Outlook.MailItem
                ?? throw new MailAccessException("not_an_email", "That item is not an email message.");
        }

        public CurrentSelectionResult GetCurrentSelection(bool includeFullBodies, int maxItems) =>
            Run(() =>
            {
                if (_explorer == null)
                {
                    return new CurrentSelectionResult
                    {
                        Folder = "",
                        FolderId = "",
                        Count = 0,
                        Messages = new MessageDetail[0],
                    };
                }

                string folderName = "";
                string folderId = "";
                try
                {
                    var folder = _explorer.CurrentFolder;
                    if (folder != null)
                    {
                        folderName = folder.Name ?? "";
                        folderId = _ids.Shorten(folder.EntryID ?? "", folder.StoreID);
                    }
                }
                catch (COMException) { }

                var selection = _explorer.Selection;
                int totalCount = 0;
                try { totalCount = selection.Count; } catch (COMException) { }

                var picked = new List<MessageDetail>();
                try
                {
                    int taken = 0;
                    // Outlook Selection is 1-based.
                    for (int i = 1; i <= totalCount && taken < maxItems; i++)
                    {
                        object item = null;
                        try { item = selection[i]; } catch (COMException) { continue; }
                        var mi = item as Outlook.MailItem;
                        if (mi == null) continue;

                        var body = mi.Body ?? "";
                        bool truncated = false;
                        if (!includeFullBodies && body.Length > 1000)
                        {
                            body = body.Substring(0, 1000);
                            truncated = true;
                        }
                        else if (body.Length > MaxBodyChars)
                        {
                            body = body.Substring(0, MaxBodyChars);
                            truncated = true;
                        }

                        var atts = new List<AttachmentSummary>();
                        try
                        {
                            foreach (Outlook.Attachment att in mi.Attachments)
                            {
                                atts.Add(new AttachmentSummary
                                {
                                    Filename = att.FileName,
                                    SizeBytes = att.Size,
                                });
                            }
                        }
                        catch (COMException) { }

                        picked.Add(new MessageDetail
                        {
                            Id = _ids.Shorten(mi.EntryID ?? "", StoreIdOf(mi)),
                            Subject = mi.Subject ?? "",
                            From = (mi.SenderName ?? "") +
                                   (string.IsNullOrEmpty(mi.SenderEmailAddress) ? "" :
                                    " <" + mi.SenderEmailAddress + ">"),
                            To = SplitAddresses(mi.To),
                            Cc = SplitAddresses(mi.CC),
                            ReceivedAt = ToOffset(mi.ReceivedTime),
                            BodyPlaintext = body,
                            BodyTruncated = truncated,
                            Attachments = atts,
                            InReplyToMessageId = null,
                            ConversationTopic = mi.ConversationTopic ?? "",
                        });
                        taken++;
                    }
                }
                catch (COMException) { }

                return new CurrentSelectionResult
                {
                    Folder = folderName,
                    FolderId = folderId,
                    Count = totalCount,
                    Messages = picked,
                };
            });

        // ---------- helpers ----------

        private T Run<T>(Func<T> fn, CancellationToken ct = default(CancellationToken))
            => _marshaller.RunAsync(fn, ct).GetAwaiter().GetResult();

        private static void SaveNewFile(Stream source, string fullPath)
        {
            using (var file = new FileStream(fullPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                source.CopyTo(file);
            }
        }

        private static string LoadPrintTemplateHtml()
        {
            var assembly = Assembly.GetExecutingAssembly();
            using (var stream = assembly.GetManifestResourceStream("OutlookAI.WebUI.print-template.html"))
            {
                if (stream == null)
                {
                    throw new ExportException("pdf_render_failed", "print-template.html resource missing");
                }

                using (var reader = new StreamReader(stream))
                {
                    return reader.ReadToEnd();
                }
            }
        }

        private static void TryDeleteTempFile(string path)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch { }
        }

        private static bool IsExpectedPathUnavailable(Exception ex)
        {
            return ex is IOException
                || ex is UnauthorizedAccessException
                || ex is NotSupportedException
                || ex is ArgumentException;
        }

        private static bool IsSharingViolation(IOException ex)
        {
            return ((uint)ex.HResult & 0xFFFF) == 32;
        }

        private static bool IsAlreadyExists(IOException ex)
        {
            var code = (uint)ex.HResult & 0xFFFF;
            return code == 80 || code == 183;
        }

        private static bool IsDiskFull(IOException ex)
        {
            var code = (uint)ex.HResult & 0xFFFF;
            return code == 39 || code == 112;
        }

        private static ComposeStateResult EmptyCompose() => new ComposeStateResult
        {
            Subject = "",
            ToRecipients = new string[0],
            CcRecipients = new string[0],
            BccRecipients = new string[0],
            SenderName = "",
            SenderEmail = "",
            BodyPlaintext = "",
            BodyTruncated = false,
            Attachments = new AttachmentSummary[0],
        };

        private static IReadOnlyList<string> SplitAddresses(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return new string[0];
            return raw.Split(';')
                .Select(s => s.Trim())
                .Where(s => s.Length > 0)
                .ToList();
        }

        private static DateTimeOffset ToOffset(DateTime dt)
        {
            try
            {
                if (dt.Kind == DateTimeKind.Utc) return new DateTimeOffset(dt, TimeSpan.Zero);
                if (dt.Kind == DateTimeKind.Local) return new DateTimeOffset(dt);
                return new DateTimeOffset(DateTime.SpecifyKind(dt, DateTimeKind.Local));
            }
            catch { return DateTimeOffset.MinValue; }
        }

        private static string StoreIdOf(Outlook.MailItem item)
        {
            try { return (item.Parent as Outlook.MAPIFolder)?.StoreID; }
            catch (COMException) { return null; }
        }

        private static string TryGetSmtp(Outlook.AddressEntry entry)
        {
            if (entry == null) return null;
            try { return entry.GetExchangeUser()?.PrimarySmtpAddress ?? entry.Address; }
            catch (COMException) { return null; }
        }
    }
}
