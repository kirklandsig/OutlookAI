using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using OutlookAI.Services;
using OutlookAI.Services.Tools;

namespace OutlookAI.Tests.Services.Tools
{
    /// <summary>
    /// An in-memory mailbox behind <see cref="IMailReader"/>. It applies no
    /// filter: a folder holds exactly the messages that would match.
    /// </summary>
    internal sealed class FakeMailbox : IMailReader
    {
        public sealed class Message
        {
            public string Id = Guid.NewGuid().ToString("N");
            public string Subject = "";
            public string From = "Alice";
            public string To = "bob@example.com; carol@example.com";
            public DateTime Received = new DateTime(2026, 5, 1);
            public string Preview = "preview";
            public byte[] Conversation;
        }

        public sealed class Folder
        {
            public MailFolder Info;
            public List<Message> Messages = new List<Message>();
            public Exception OpenFails;
            public Exception ReadFails;
            public bool CannotSort;
        }

        public List<Folder> Folders { get; } = new List<Folder>();
        public List<MailFolder> Broken { get; } = new List<MailFolder>();
        public List<string> PrimaryNames { get; } = new List<string>();
        public Dictionary<string, string> Bodies { get; } = new Dictionary<string, string>();
        public Dictionary<MailField, string> FullTexts { get; } = new Dictionary<MailField, string>();
        public string Current { get; set; }
        public int Stores { get; set; } = 1;

        public int Walks { get; private set; }
        public int BodiesOpened { get; private set; }
        public int RowsRead { get; private set; }
        public int OpenTables { get; private set; }
        public List<string> Opened { get; } = new List<string>();
        public List<string> Filters { get; } = new List<string>();
        public List<MailField> LastFields { get; private set; }
        public Action<MailFolder> OnOpen { get; set; }

        public Folder Add(string name, string parent = null, bool mail = true, string store = "store-1", params Message[] messages)
        {
            var parentFolder = parent == null ? null : Folders.Single(f => f.Info.Name == parent);
            var folder = new Folder
            {
                Info = new MailFolder
                {
                    EntryId = "folder-" + name,
                    StoreId = store,
                    Name = name,
                    IsMail = mail,
                    ParentEntryId = parentFolder?.Info.EntryId,
                    ParentName = parentFolder?.Info.Name,
                    Depth = parentFolder == null ? 1 : parentFolder.Info.Depth + 1,
                },
                Messages = messages.ToList(),
            };
            Folders.Add(folder);
            return folder;
        }

        public static Message Mail(string subject, int day, string from = "Alice", string preview = "preview")
            => new Message { Id = "msg-" + subject, Subject = subject, Received = new DateTime(2026, 5, 1).AddDays(day), From = from, Preview = preview };

        public MailQueryEngine Engine(IdResolver ids = null, MailFolderCache cache = null)
            => new MailQueryEngine(
                new OutlookThreadMarshaller(new SynchronizationContext(), Thread.CurrentThread.ManagedThreadId),
                this, ids ?? new IdResolver(), cache ?? new MailFolderCache(), new FolderClassifier());

        public int StoreCount() => Stores;

        public IEnumerable<MailFolder> AllFolders()
        {
            Walks++;
            foreach (var folder in Folders) yield return folder.Info;
            foreach (var folder in Broken) yield return folder;
        }

        public IEnumerable<MailFolder> OwnMailbox() => Folders.Where(f => f.Info.StoreId == "store-1").Select(f => f.Info);

        public IEnumerable<MailFolder> Subtree(string entryId, string storeId)
        {
            var root = Folders.FirstOrDefault(f => f.Info.EntryId == entryId);
            if (root == null) throw new InvalidOperationException("no such folder");
            var inside = new HashSet<string> { entryId };
            yield return root.Info;
            foreach (var folder in Folders)
            {
                if (folder.Info.ParentEntryId == null || !inside.Contains(folder.Info.ParentEntryId)) continue;
                inside.Add(folder.Info.EntryId);
                yield return folder.Info;
            }
        }

        public MailFolder CurrentFolder() => Folders.FirstOrDefault(f => f.Info.Name == Current)?.Info;

        public IReadOnlyList<MailFolder> PrimaryFolders()
            => Folders.Where(f => PrimaryNames.Contains(f.Info.Name)).Select(f => f.Info).ToList();

        public IMailTable OpenTable(MailFolder folder, string filter, IReadOnlyList<MailField> fields, bool? newestFirst)
        {
            Opened.Add(folder.Name);
            Filters.Add(filter);
            LastFields = fields.ToList();
            OnOpen?.Invoke(folder);
            var source = Folders.Single(f => f.Info.EntryId == folder.EntryId);
            if (source.OpenFails != null) throw source.OpenFails;
            OpenTables++;
            return new Table(this, source, fields, newestFirst);
        }

        public int CountItems(MailFolder folder) => Folders.Single(f => f.Info.EntryId == folder.EntryId).Messages.Count;

        public string ReadText(string entryId, string storeId, MailField field)
        {
            BodiesOpened++;
            return field == MailField.BodyPreview ? Bodies[entryId] : FullTexts[field];
        }

        private sealed class Table : IMailTable
        {
            private readonly FakeMailbox _mailbox;
            private readonly Folder _folder;
            private readonly IReadOnlyList<MailField> _fields;
            private readonly List<Message> _rows;
            private int _next;

            public Table(FakeMailbox mailbox, Folder folder, IReadOnlyList<MailField> fields, bool? newestFirst)
            {
                _mailbox = mailbox;
                _folder = folder;
                _fields = fields;
                Sorted = newestFirst.HasValue && !folder.CannotSort;
                _rows = !Sorted ? folder.Messages
                    : newestFirst.Value ? folder.Messages.OrderByDescending(m => m.Received).ToList()
                    : folder.Messages.OrderBy(m => m.Received).ToList();
            }

            public bool Sorted { get; }

            public int CountRows() => _rows.Count;

            public IReadOnlyList<object[]> ReadRows(int max)
            {
                if (_folder.ReadFails != null) throw _folder.ReadFails;
                var page = _rows.Skip(_next).Take(max).Select(m => _fields.Select(f => Value(m, f)).ToArray()).ToList();
                _next += page.Count;
                _mailbox.RowsRead += page.Count;
                return page;
            }

            public void Dispose() => _mailbox.OpenTables--;

            private static object Value(Message message, MailField field)
            {
                switch (field)
                {
                    case MailField.EntryId: return message.Id;
                    case MailField.Subject: return message.Subject;
                    case MailField.ConversationTopic: return message.Subject;
                    case MailField.SenderName: return message.From;
                    case MailField.SenderEmail: return "sender@example.com";
                    case MailField.To: return message.To;
                    case MailField.ReceivedTime: return message.Received;
                    case MailField.HasAttachments: return true;
                    case MailField.BodyPreview: return message.Preview;
                    case MailField.ConversationId: return message.Conversation;
                    default: throw new ArgumentOutOfRangeException(nameof(field));
                }
            }
        }
    }
}
