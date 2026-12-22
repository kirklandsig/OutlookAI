using System;
using System.Linq;
using OutlookAI.Services.Tools;
using Xunit;

namespace OutlookAI.Tests.Services.Tools
{
    /// <summary>
    /// Locks the DASL @SQL= filter syntax built from a SearchMessagesArgs.
    /// The Codex backend never sees this filter - it's the bridge between
    /// the model's structured request and Outlook's MAPI restrict API. If
    /// these clauses regress, search returns wrong results silently.
    /// </summary>
    public class MailFilterTests
    {
        [Fact]
        public void EmptyArgs_FilterOnlyForMail()
        {
            // Without this clause Outlook's row counts include meeting
            // requests and delivery reports.
            var filter = MailFilter.Build(new SearchMessagesArgs());
            Assert.Equal(MailOnly, filter);
        }

        private const string MailOnly =
            "@SQL=\"http://schemas.microsoft.com/mapi/proptag/0x001A001F\" LIKE 'IPM.Note%'";

        [Fact]
        public void DateTo_IsExclusive_DateFromInclusive()
        {
            var midnight = new DateTimeOffset(2026, 2, 1, 0, 0, 0, TimeSpan.Zero);
            var january = MailFilter.Build(new SearchMessagesArgs { DateTo = midnight });
            var february = MailFilter.Build(new SearchMessagesArgs { DateFrom = midnight });
            Assert.EndsWith("\"urn:schemas:httpmail:datereceived\" < '2/1/2026 12:00:00 AM'", january);
            Assert.EndsWith("\"urn:schemas:httpmail:datereceived\" >= '2/1/2026 12:00:00 AM'", february);
        }

        [Fact]
        public void Dates_AreConvertedToUtc()
        {
            var f = MailFilter.Build(new SearchMessagesArgs
            {
                DateFrom = new DateTimeOffset(2026, 5, 1, 0, 0, 0, TimeSpan.FromHours(-4)),
            });
            Assert.Contains("'5/1/2026 4:00:00 AM'", f);
        }

        [Fact]
        public void BodyTests_ComeLast()
        {
            var f = MailFilter.Build(new SearchMessagesArgs
            {
                Query = "lease",
                BodyContains = "rent",
                From = "alice",
                ReadStatus = "unread",
                DateFrom = new DateTimeOffset(2026, 5, 1, 0, 0, 0, TimeSpan.Zero),
            });
            var order = new[] { "0x001A001F", "datereceived", "httpmail:read", "fromemail", "'%lease%'", "'%rent%'" }
                .Select(part => f.IndexOf(part, StringComparison.Ordinal)).ToArray();
            Assert.DoesNotContain(-1, order);
            Assert.Equal(order.OrderBy(i => i), order);
        }

        [Fact]
        public void Aggregate_UsesTheSameClausesAsSearch()
        {
            var from = new DateTimeOffset(2026, 5, 1, 0, 0, 0, TimeSpan.Zero);
            Assert.Equal(
                MailFilter.Build(new SearchMessagesArgs { From = "a", SubjectContains = "b", BodyContains = "c", DateFrom = from, DateTo = from.AddDays(1) }),
                MailFilter.Build(new AggregateMessagesArgs { From = "a", SubjectContains = "b", BodyContains = "c", DateFrom = from, DateTo = from.AddDays(1) }));
        }

        [Fact]
        public void PropertyNamesAreQuoted_ForGetTableCompatibility()
        {
            // folder.GetTable() requires DASL property names to be wrapped
            // in double quotes; Items.Restrict() is forgiving and accepts
            // unquoted names. Phase 3b switched the iterative fallback to
            // folder.GetTable() (CollectFolderInputs + AccumulateFolderBuckets),
            // which silently matched zero rows when the filter contained
            // unquoted property URNs like
            //   urn:schemas:httpmail:subject LIKE '%X%'.
            // The user's IT Creations smoke surfaced this: Outlook's UI
            // search found 75 matching emails, every one of our DASL
            // searches returned 0. Quoted property names work for BOTH
            // Restrict and GetTable, so the fix is universal.
            var f = MailFilter.Build(
                new SearchMessagesArgs { SubjectContains = "IT Creations" });
            Assert.Contains("\"urn:schemas:httpmail:subject\"", f);
            Assert.Contains("LIKE '%IT Creations%'", f);
        }

        [Fact]
        public void QueryOnly_BuildsSubjectOrBodyLike()
        {
            var f = MailFilter.Build(new SearchMessagesArgs { Query = "Q4" });
            Assert.StartsWith("@SQL=", f);
            Assert.Contains("\"urn:schemas:httpmail:subject\" LIKE '%Q4%'", f);
            Assert.Contains("\"urn:schemas:httpmail:textdescription\" LIKE '%Q4%'", f);
        }

        [Fact]
        public void From_MatchesFromHeaderEmailAndSmtp_NoTransportHeadersBlob()
        {
            // The 'from' clause matches three sender-related properties:
            //   urn:schemas:httpmail:from        (RFC 822 From header: "Name" <addr>)
            //   urn:schemas:httpmail:fromemail   (PR_SENDER_EMAIL_ADDRESS; X500 DN for Exchange)
            //   proptag 0x5D01001F               (PR_SENDER_SMTP_ADDRESS; not always populated)
            //
            // Real smoke evidence (2026-05-18): user had 75 UI-search hits
            // for "itcreations" but our from= filter returned 0 across all
            // 200 folders. Root cause: we previously used 'fromname' which
            // is NOT a valid HTTPMAIL URN (canonical is 'from'). The strict
            // folder.GetTable DASL parser silently evaluated that clause as
            // FALSE, then the X500-formatted fromemail and empty SMTP
            // tag killed the other two legs.
            //
            // We intentionally do NOT include PR_TRANSPORT_MESSAGE_HEADERS
            // (proptag 0x007D001F) in this filter even though it always
            // contains the SMTP From line. That property is a multi-KB
            // raw blob, server-NOT-indexed; LIKE-filtering it forces a full
            // per-message read across every folder, which froze Outlook
            // for 10+ minutes on a real mailbox and tripped "trouble
            // connecting to server". The 'from' URN above already exposes
            // the resolved SMTP segment.
            var f = MailFilter.Build(new SearchMessagesArgs { From = "jane" });
            Assert.Contains("\"urn:schemas:httpmail:from\" LIKE '%jane%'", f);
            Assert.Contains("\"urn:schemas:httpmail:fromemail\" LIKE '%jane%'", f);
            Assert.Contains("\"http://schemas.microsoft.com/mapi/proptag/0x5D01001F\" LIKE '%jane%'", f);
            // The OLD bogus URN must be gone.
            Assert.DoesNotContain("\"urn:schemas:httpmail:fromname\"", f);
            // And the expensive headers blob must NOT be in the filter.
            Assert.DoesNotContain("0x007D001F", f);
        }

        [Fact]
        public void To_MatchesDisplayToAndEscapesSingleQuotes()
        {
            var f = MailFilter.Build(new SearchMessagesArgs { To = "Susan O'Neil" });

            Assert.Contains("\"urn:schemas:httpmail:displayto\" LIKE '%Susan O''Neil%'", f);
        }

        [Fact]
        public void Unflagged_IncludesMailThatWasNeverFlagged()
        {
            var f = MailFilter.Build(new SearchMessagesArgs { FlagStatus = "unflagged" });

            const string flag = "\"http://schemas.microsoft.com/mapi/proptag/0x10900003\"";
            Assert.EndsWith("(" + flag + " IS NULL OR " + flag + " <> 2)", f);
        }

        [Fact]
        public void SubjectContains_AddsSubjectLikeClause()
        {
            var f = MailFilter.Build(new SearchMessagesArgs { SubjectContains = "plan" });
            Assert.Contains("\"urn:schemas:httpmail:subject\" LIKE '%plan%'", f);
            Assert.DoesNotContain("textdescription", f);
        }

        [Fact]
        public void BodyContains_AddsBodyLikeClause()
        {
            var f = MailFilter.Build(new SearchMessagesArgs { BodyContains = "draft" });
            Assert.Contains("\"urn:schemas:httpmail:textdescription\" LIKE '%draft%'", f);
            Assert.DoesNotContain("subject\" LIKE", f);
        }

        [Fact]
        public void HasAttachment_TrueMapsToAttachmentClause()
        {
            var f = MailFilter.Build(new SearchMessagesArgs { HasAttachment = true });
            Assert.Contains("\"urn:schemas:httpmail:hasattachment\" = 1", f);
        }

        [Fact]
        public void IsUnread_TrueMapsToUnreadClause()
        {
            var f = MailFilter.Build(new SearchMessagesArgs { IsUnread = true });
            Assert.Contains("\"urn:schemas:httpmail:read\" = 0", f);
        }

        [Fact]
        public void IsFlagged_TrueUsesFlagStatusProperty()
        {
            var f = MailFilter.Build(new SearchMessagesArgs { IsFlagged = true });
            Assert.Contains("0x10900003", f);
            Assert.Contains("= 2", f);
        }

        [Theory]
        [InlineData("low",    "= 0")]
        [InlineData("normal", "= 1")]
        [InlineData("high",   "= 2")]
        public void Importance_MapsToMapiPropertyValues(string ui, string expected)
        {
            var f = MailFilter.Build(new SearchMessagesArgs { Importance = ui });
            Assert.Contains("0x00170003", f);
            Assert.Contains(expected, f);
        }

        [Fact]
        public void Importance_UnknownValue_IsIgnored()
        {
            var f = MailFilter.Build(new SearchMessagesArgs { Importance = "Extreme" });
            Assert.Equal(MailOnly, f);
        }

        [Fact]
        public void Compound_AllFieldsAndedTogether()
        {
            var f = MailFilter.Build(new SearchMessagesArgs
            {
                Query = "Q4",
                From = "jane",
                To = "susan",
                IsUnread = true,
                HasAttachment = true,
                Importance = "high",
                DateFrom = new DateTimeOffset(2026, 5, 10, 0, 0, 0, TimeSpan.Zero),
            });
            Assert.StartsWith("@SQL=", f);
            // 7 clauses (query, from, to, unread, attachment, importance, datefrom)
            // joined by AND -> 6 separators.
            var ands = System.Text.RegularExpressions.Regex.Matches(f, " AND ").Count;
            Assert.Equal(7, ands);
        }

        [Fact]
        public void DateFrom_UsesGetTableCompatibleDateLiteral()
        {
            var f = MailFilter.Build(new SearchMessagesArgs
            {
                DateFrom = new DateTimeOffset(2026, 5, 10, 14, 30, 0, TimeSpan.Zero),
            });
            Assert.Contains("'5/10/2026 2:30:00 PM'", f);
            Assert.DoesNotContain("'2026-05-10T14:30:00'", f);
        }

        [Fact]
        public void DateTo_UsesGetTableCompatibleDateLiteral()
        {
            var f = MailFilter.Build(new SearchMessagesArgs
            {
                DateTo = new DateTimeOffset(2026, 5, 18, 23, 59, 59, TimeSpan.Zero),
            });
            Assert.Contains("'5/18/2026 11:59:59 PM'", f);
            Assert.DoesNotContain("'2026-05-18T23:59:59'", f);
        }

        [Fact]
        public void DateRange_BothBoundsPresent_UsesGetTableCompatibleDateLiterals()
        {
            var f = MailFilter.Build(new SearchMessagesArgs
            {
                From = "itcreations",
                DateFrom = new DateTimeOffset(1900, 1, 1, 0, 0, 0, TimeSpan.Zero),
                DateTo = new DateTimeOffset(2026, 5, 18, 0, 0, 0, TimeSpan.Zero),
            });
            Assert.Contains("'1/1/1900 12:00:00 AM'", f);
            Assert.Contains("'5/18/2026 12:00:00 AM'", f);
        }

        [Fact]
        public void EscapesSingleQuotes()
        {
            var f = MailFilter.Build(new SearchMessagesArgs { Query = "Jane's Q4" });
            // Single quote inside DASL string is escaped by doubling.
            Assert.Contains("'%Jane''s Q4%'", f);
        }

        [Theory]
        [InlineData("any", null)]
        [InlineData("with", "\"urn:schemas:httpmail:hasattachment\" = 1")]
        [InlineData("without", "\"urn:schemas:httpmail:hasattachment\" = 0")]
        public void AttachmentFilter_MapsTriState(string value, string expected)
        {
            var f = MailFilter.Build(new SearchMessagesArgs { AttachmentFilter = value });
            if (expected == null)
                Assert.Equal(MailOnly, f);
            else
                Assert.Contains(expected, f);
        }

        [Theory]
        [InlineData("any", null)]
        [InlineData("unread", "\"urn:schemas:httpmail:read\" = 0")]
        [InlineData("read", "\"urn:schemas:httpmail:read\" = 1")]
        public void ReadStatus_MapsTriState(string value, string expected)
        {
            var f = MailFilter.Build(new SearchMessagesArgs { ReadStatus = value });
            if (expected == null)
                Assert.Equal(MailOnly, f);
            else
                Assert.Contains(expected, f);
        }

        [Theory]
        [InlineData("any", null)]
        [InlineData("flagged", "= 2")]
        [InlineData("unflagged", "<> 2")]
        public void FlagStatus_MapsTriState(string value, string expected)
        {
            var f = MailFilter.Build(new SearchMessagesArgs { FlagStatus = value });
            if (expected == null)
                Assert.Equal(MailOnly, f);
            else
            {
                Assert.Contains("0x10900003", f);
                Assert.Contains(expected, f);
            }
        }

        [Theory]
        [InlineData("any", null)]
        [InlineData("low", "= 0")]
        [InlineData("normal", "= 1")]
        [InlineData("high", "= 2")]
        public void ImportanceFilter_MapsTriState(string value, string expected)
        {
            var f = MailFilter.Build(new SearchMessagesArgs { ImportanceFilter = value });
            if (expected == null)
                Assert.Equal(MailOnly, f);
            else
            {
                Assert.Contains("0x00170003", f);
                Assert.Contains(expected, f);
            }
        }

        [Fact]
        public void OldDefaultFalseFields_DoNotCreateClauses()
        {
            var f = MailFilter.Build(new SearchMessagesArgs
            {
                HasAttachment = null,
                IsUnread = null,
                IsFlagged = null,
                Importance = null,
                AttachmentFilter = "any",
                ReadStatus = "any",
                FlagStatus = "any",
                ImportanceFilter = "any",
            });
            Assert.Equal(MailOnly, f);
        }

        [Fact]
        public void FirstEmailEverArgs_DoNotContainDefaultFilterClauses()
        {
            var f = MailFilter.Build(new SearchMessagesArgs
            {
                Scope = "all_mail",
                SortOrder = "oldest",
                MaxResults = 1,
                AttachmentFilter = "any",
                ReadStatus = "any",
                FlagStatus = "any",
                ImportanceFilter = "any",
            });

            Assert.Equal(MailOnly, f);
        }
    }
}
