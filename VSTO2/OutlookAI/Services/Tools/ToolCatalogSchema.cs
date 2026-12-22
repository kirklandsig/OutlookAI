using Newtonsoft.Json.Linq;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Static JSON schema definitions for every Phase 2 tool. Same schema is
    /// (a) sent to the model in the Responses request as <c>tools[]</c>
    /// entries, and (b) used by <c>ToolDispatcher</c> to validate arguments
    /// before dispatch.
    /// </summary>
    public static class ToolCatalogSchema
    {
        public static JArray BuildResponsesToolsArray(bool includeWriteTools)
        {
            var arr = new JArray
            {
                BuildToolEntry("outlook_get_current_compose_state",
                    "Read the current compose-window state (subject, recipients, body, thread, attachments). Set include_full_body=true for the full body instead of a 1000-char summary.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("properties", new JObject(
                            new JProperty("include_full_body", new JObject(
                                new JProperty("type", "boolean"))))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_list_folders",
                    "List the mail folders of every mailbox, those nearest the top first (max depth 6, max 200). If truncated is true, more folders exist than are listed: do not say a folder does not exist. Ask the user to open it in Outlook, then use the folder_id from outlook_get_current_selection. If complete is false, tell the user what is missing.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("properties", new JObject()),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_search_messages",
                    "Search messages. Combine any subset of filters via AND. Returns id+metadata+snippet for up to max_results (default 25, hard cap 100). "
                    + "ALWAYS translate the user's natural-language query into the structured fields below; do NOT dump the whole user sentence into 'query'. "
                    + "PRESERVE the user's exact spelling and whitespace for company / vendor / brand names - 'IT Creations' is one phrase with a space; do NOT compact it to 'ITCreations'. Whitespace is a literal character in the Outlook LIKE match. "
                    + "Examples: "
                    + "User says 'what was my first email ever' -> {scope:'all_mail', sort_order:'oldest', max_results:1}. "
                    + "User says 'emails from Alice last week' -> {from:'Alice', date_from:<7d ago ISO>, date_to:<today ISO>}. "
                    + "User says 'messages I sent to Susan about servers' -> first use outlook_list_folders to find Sent Items/Outbound, then {to:'Susan', query:'servers', folder_id:<sent folder id>, max_results:25}; do not put recipient in query or from. For multiple recipients, make separate precise searches. "
                    + "User says 'quotes from IT Creations' (vendor lookup) -> {from:'IT Creations', scope:'all_mail'}. Put the vendor name in 'from', not 'query'; 'from' matches both display name and email address case-insensitively. "
                    + "User says 'email from before 2020 with the EIN' -> {query:'EIN', date_to:'2020-01-01T00:00:00Z'}. "
                    + "User says 'find an email with EIN' -> {query:'EIN', scope:'auto'}; if zero, try {query:'Employer Identification Number', scope:'auto'}. "
                    + "User says 'unread invoices' -> {body_contains:'invoice', read_status:'unread'}. "
                    + "User says 'flagged messages with attachments' -> {flag_status:'flagged', attachment_filter:'with'}. "
                    + "Zero-result fallback ladder: if a search returns 0 hits, do NOT report 'no emails' immediately - try at least three variations: "
                    + "(1) drop any AND filters you added beyond what the user explicitly asked for (e.g. body_contains:'quote' if they said 'quotes from X', try without it first); "
                    + "(2) move the company name from 'query' to 'from' (or vice versa) - vendors usually match 'from'; "
                    + "(3) try a compact spelling without spaces only AFTER the user's exact spelling fails (e.g. 'IT Creations' first, then 'itcreations'); "
                    + "(4) drop folder_id or scope:'current_folder' if you used one. "
                    + "Never send default false filters such as has_attachment:false or is_unread:false; use attachment_filter/read_status/flag_status/importance_filter and use 'any' when not requested. "
                    + "For 'I sent' / sent / outgoing report requests, prefer outlook_list_folders to discover Sent Items or Outbound and pass folder_id rather than scope:'all_mail' when possible. "
                    + "The result includes total_matches and truncated. If truncated is true you did NOT get all matches - the array is capped at max_results (hard cap 100). When the user wants a COMPLETE list or spreadsheet, do NOT try to raise max_results past 100; instead call outlook_export_search_results, which collects the full set server-side. "
                    + "If complete is false, part of the mailbox was not searched: tell the user what is missing, using incomplete_reason, and do not present the result as everything. "
                    + "If you pass NO filters, the tool returns the newest 25 messages across all mail - almost never what the user asked for. "
                    + "When the user names a time frame, sender or folder, pass it: Outlook checks those first, while a search on body text alone has to read every message. "
                    + "Prefer one precise call over many. After search, use outlook_read_message on the most-relevant id for full body. "
                    + "For tabular Excel exports over many messages, prefer metadata-only synthesis: the snippet field already contains the first ~200 chars of each match, so build Excel rows directly from search results and only call outlook_read_messages when a column genuinely requires full body content. Reading full bodies for 100+ messages will exceed the context window. "
                    + "When body content really is required for an Excel/PDF report over many matches, page by date window: do separate searches per quarter / month, read up to 25 bodies per window, extract rows, accumulate across turns, then call the export tool once at the end.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("properties", new JObject(
                            new JProperty("query",            new JObject(new JProperty("type","string"),
                                                              new JProperty("description","Free-form keyword(s) matched against subject + body (e.g. 'EIN', 'invoice', 'contract'). Do NOT put dates, sender names, recipient names, or other structured info here - use the dedicated fields."))),
                            new JProperty("from",             new JObject(new JProperty("type","string"),
                                                              new JProperty("description","Sender substring; matches display name OR email (case-insensitive). Example: 'Alice' or 'alice@example.com'."))),
                            new JProperty("to",               new JObject(new JProperty("type","string"),
                                                              new JProperty("description","Recipient display name (substring). Outlook lists recipients by name, so use the name rather than the email address; for multiple recipients, make separate precise searches."))),
                            new JProperty("subject_contains", new JObject(new JProperty("type","string"),
                                                              new JProperty("description","Substring match on subject only."))),
                            new JProperty("body_contains",    new JObject(new JProperty("type","string"),
                                                              new JProperty("description","Substring match on body only."))),
                            new JProperty("scope",            new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("current_folder","my_mailbox","all_mail","auto")),
                                                              new JProperty("description","Default auto, which searches all mail in every mailbox except system folders such as Deleted Items and Junk. my_mailbox is the user's own mailbox without shared mailboxes, archives or other data files, and much faster when there are many. current_folder is the folder open in Outlook, without its subfolders. folder_id overrides scope."))),
                            new JProperty("sort_order",       new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("newest","oldest")),
                                                              new JProperty("description","Default newest. Use oldest for 'first', 'earliest', or 'oldest'."))),
                            new JProperty("attachment_filter", new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("any","with","without")),
                                                              new JProperty("description","Use with only when the user asks for attachments; without only when they ask for no attachments; otherwise any."))),
                            new JProperty("read_status",      new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("any","read","unread")),
                                                              new JProperty("description","Use unread/read only when explicitly requested; otherwise any."))),
                            new JProperty("flag_status",      new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("any","flagged","unflagged")),
                                                              new JProperty("description","Use flagged/unflagged only when explicitly requested; otherwise any."))),
                            new JProperty("importance_filter", new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("any","low","normal","high")),
                                                              new JProperty("description","Use low/normal/high only when explicitly requested; otherwise any."))),
                            new JProperty("folder_id",        new JObject(new JProperty("type","string"),
                                                              new JProperty("description","Search only this folder and all its subfolders; for a whole mailbox that includes Deleted Items and Junk. Use outlook_list_folders to discover folder ids."))),
                            new JProperty("date_from",        new JObject(new JProperty("type","string"),
                                                                          new JProperty("format","date-time"),
                                                                          new JProperty("description","Inclusive lower bound, ISO-8601 UTC. For 'last week' compute 7 days ago. For 'this year' use Jan 1 of current year."))),
                            new JProperty("date_to",          new JObject(new JProperty("type","string"),
                                                                          new JProperty("format","date-time"),
                                                                          new JProperty("description","Exclusive upper bound, ISO-8601 UTC. For 'before 2020' use '2020-01-01T00:00:00Z'. For 'older than 2 years' use today minus 2y."))),
                            new JProperty("max_results",      new JObject(new JProperty("type","integer"),
                                                                          new JProperty("minimum",1),
                                                                          new JProperty("maximum",100),
                                                                          new JProperty("description","Default 25. Raise to 100 only when summarizing a folder; never for a targeted lookup."))))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_read_message",
                    "Fetch one message by id. Body always plaintext; truncated at 32 KB.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("required", new JArray("message_id")),
                        new JProperty("properties", new JObject(
                            new JProperty("message_id", new JObject(new JProperty("type","string"))),
                            new JProperty("include_full_body", new JObject(new JProperty("type","boolean"))))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_count_messages",
                    "Count messages matching the given filters without returning bodies. Same filter fields as outlook_search_messages; same rule: translate the user's intent into structured fields, do NOT put everything in 'query'. Examples: 'how many unread from Bob' -> {from:'Bob', read_status:'unread'}; 'how many emails this year' -> {date_from:<Jan 1 ISO>}. Without filters it counts all mail; pass scope:'current_folder' or folder_id (which includes subfolders) for less. If complete is false the count is a minimum: say so and why.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("properties", new JObject(
                            new JProperty("query",            new JObject(new JProperty("type","string"))),
                            new JProperty("from",             new JObject(new JProperty("type","string"))),
                            new JProperty("to",               new JObject(new JProperty("type","string"),
                                                              new JProperty("description","Recipient display name (substring). Outlook lists recipients by name, so use the name rather than the email address; for multiple recipients, make separate precise searches."))),
                            new JProperty("subject_contains", new JObject(new JProperty("type","string"))),
                            new JProperty("body_contains",    new JObject(new JProperty("type","string"))),
                            new JProperty("scope",            new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("current_folder","my_mailbox","all_mail","auto")))),
                            new JProperty("sort_order",       new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("newest","oldest")))),
                            new JProperty("attachment_filter", new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("any","with","without")))),
                            new JProperty("read_status",      new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("any","read","unread")))),
                            new JProperty("flag_status",      new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("any","flagged","unflagged")))),
                            new JProperty("importance_filter", new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("any","low","normal","high")))),
                            new JProperty("folder_id",        new JObject(new JProperty("type","string"))),
                            new JProperty("date_from",        new JObject(new JProperty("type","string"),
                                                                          new JProperty("format","date-time"))),
                            new JProperty("date_to",          new JObject(new JProperty("type","string"),
                                                                          new JProperty("format","date-time"))))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_read_messages",
                    "Bulk-read message details by short ID array. Returns subject/sender/date/body/attachments per id. Use this instead of multiple outlook_read_message calls; 5-10x faster when you have many IDs from a prior outlook_search_messages and you need bodies (action items, topic-status, conversation summary reports). Avoid calling on more than ~25 IDs when each body is long. For large result sets you intend to export, work from search metadata + snippet instead of bulk-reading bodies.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("required", new JArray("ids")),
                        new JProperty("properties", new JObject(
                            new JProperty("ids", new JObject(
                                new JProperty("type", "array"),
                                new JProperty("items", new JObject(new JProperty("type", "string"))),
                                new JProperty("description", "Short message IDs from a prior outlook_search_messages."))),
                            new JProperty("include_body", new JObject(
                                new JProperty("type", "boolean"),
                                new JProperty("description", "Default true. Set false for a lightweight metadata-only read."))),
                            new JProperty("max_items", new JObject(
                                new JProperty("type", "integer"),
                                new JProperty("minimum", 1),
                                new JProperty("maximum", 100),
                                new JProperty("description", "Default 25, hard cap 100."))))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_aggregate_messages",
                    "Group matching messages by sender, day and/or folder and return the top-N buckets of each by count. Ask for every group you need in ONE call, e.g. group_by:['sender','day','folder']: each call reads all the mail again. For the user's own recent statistics use scope:'my_mailbox', and say so; use all_mail for every mailbox, or for older mail that may be in an archive. Use this instead of calling outlook_count_messages many times when the user wants statistics ('top 10 senders this month', 'busiest days last week', 'breakdown by folder'). total counts every matching message, including buckets beyond top_n. If complete is false, tell the user what was not covered.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("required", new JArray("group_by")),
                        new JProperty("properties", new JObject(
                            new JProperty("scope", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("enum", new JArray("auto", "current_folder", "my_mailbox", "all_mail")),
                                new JProperty("description", "Default auto (all mail). my_mailbox is the user's own mailbox without shared mailboxes, archives or other data files, and much faster when there are many. current_folder is the folder open in Outlook, without its subfolders."))),
                            new JProperty("folder_id", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("description", "Optional folder id; covers its subfolders too. Overrides scope when provided."))),
                            new JProperty("date_from", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("format", "date-time"),
                                new JProperty("description", "Optional inclusive lower bound on ReceivedTime, ISO-8601 UTC."))),
                            new JProperty("date_to", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("format", "date-time"),
                                new JProperty("description", "Optional exclusive upper bound on ReceivedTime, ISO-8601 UTC."))),
                            new JProperty("from", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("description", "Optional sender name or email substring."))),
                            new JProperty("subject_contains", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("description", "Optional subject substring."))),
                            new JProperty("body_contains", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("description", "Optional body substring."))),
                            new JProperty("group_by", new JObject(
                                new JProperty("type", "array"),
                                new JProperty("items", new JObject(
                                    new JProperty("type", "string"),
                                    new JProperty("enum", new JArray("sender", "day", "folder")))),
                                new JProperty("description", "How to bucket matching messages; one or more."))),
                            new JProperty("top_n", new JObject(
                                new JProperty("type", "integer"),
                                new JProperty("minimum", 1),
                                new JProperty("maximum", 100),
                                new JProperty("description", "Default 10, hard cap 100."))))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_export_excel",
                    "Create a spreadsheet Excel .xlsx tabular export. Use when the user asks for spreadsheet, Excel, xlsx, or tabular export; pass typed columns and rows. Produces a styled workbook with bold/frozen header, autofilter, and per-column formatting. Best for vendor lists, message tables, aggregations by sender/day, and structured search-result exports. Do NOT use for prose, narrative reports, or arbitrary text; choose outlook_export_pdf for those. Maximum 10000 rows; aggregate or filter first if more. Example flow: search messages first, then export projected rows. File is saved to ~\\Documents\\OutlookAI\\Reports\\; the UI surfaces Open/Show-in-folder later. For exports over 50+ messages, prefer projecting columns (subject, from, to, received_at, snippet) from outlook_search_messages results without reading full bodies; this is metadata-only synthesis and stays within the context window. Reading full bodies for 100+ messages will exceed context. For exports that genuinely require body-derived columns over a large result set, page by date window across multiple turns (search Q1 -> read 25 -> extract rows; search Q2 -> read 25 -> extract rows; ... -> outlook_export_excel once with all accumulated rows).",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("required", new JArray("columns", "rows")),
                        new JProperty("properties", new JObject(
                            new JProperty("filename_hint", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("description", "Optional base filename; sanitized and timestamped, with a safe default when omitted."))),
                            new JProperty("sheet_name", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("description", "Optional worksheet name; defaults to filename_hint."))),
                            new JProperty("columns", new JObject(
                                new JProperty("type", "array"),
                                new JProperty("description", "Column definitions in display order. Type controls Excel formatting: date/datetime for ISO dates, number/currency for numeric cells, boolean for true/false, text otherwise."),
                                new JProperty("items", new JObject(
                                    new JProperty("type", "object"),
                                    new JProperty("required", new JArray("name", "type")),
                                    new JProperty("properties", new JObject(
                                        new JProperty("name", new JObject(
                                            new JProperty("type", "string"),
                                            new JProperty("description", "Column header text."))),
                                        new JProperty("type", new JObject(
                                            new JProperty("type", "string"),
                                            new JProperty("enum", new JArray("text", "date", "datetime", "number", "currency", "boolean")),
                                            new JProperty("description", "Cell type used for validation and per-column Excel formatting."))))),
                                    new JProperty("additionalProperties", false))))),
                            new JProperty("rows", new JObject(
                                new JProperty("type", "array"),
                                new JProperty("description", "Row arrays; each row length must equal columns.length. Cells may be strings, numbers, ISO dates, or booleans matching the column type."),
                                new JProperty("items", new JObject(
                                    new JProperty("type", "array"))))))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_export_pdf",
                    "Save a polished, printable PDF report. Use when the user asks for PDF, printable, document, or a shareable report. Pass polished markdown with a clear title, headings, tables, and lists; the tool renders a clean A4 document with a header bar and no chat UI chrome. Prefer outlook_export_excel for tabular structured data, real spreadsheets, Excel workbooks, and rows/columns users may sort or analyze; use PDF for narrative reports, summaries, action items, digest-style outputs, and client-ready documents. You may compose fresh markdown specifically for the PDF rather than reusing chat text. Example flow: search/read messages for a weekly or customer report, synthesize sections and action items as markdown, then export the PDF. File is saved to ~\\Documents\\OutlookAI\\Reports\\; the UI surfaces an Open/Show-in-folder card. Max content_markdown length: 250000 chars.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("required", new JArray("content_markdown")),
                        new JProperty("properties", new JObject(
                            new JProperty("filename_hint", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("description", "Optional base filename; sanitized and timestamped. Defaults to title or OutlookAI-Report when omitted."))),
                            new JProperty("title", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("maxLength", 200),
                                new JProperty("description", "Optional but recommended report title, max 200 chars."))),
                            new JProperty("subtitle", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("maxLength", 400),
                                new JProperty("description", "Optional report subtitle, max 400 chars."))),
                            new JProperty("content_markdown", new JObject(
                                new JProperty("type", "string"),
                                new JProperty("maxLength", 250000),
                                 new JProperty("description", "Required markdown body, max 250000 chars. Supports headings, GFM tables, lists, blockquotes, code blocks, bold/italic, and links; inline images are stripped."))))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_export_search_results",
                    "Export a COMPLETE list of messages matching a search filter to a styled Excel .xlsx, up to a server-configured ceiling (default 2000 rows). "
                    + "Use this whenever the user wants 'all', 'every', 'a list of', or 'a spreadsheet of' messages matching criteria and completeness matters - e.g. 'Excel of every email from IT Creations', 'list all messages I sent to Susan in 2025'. "
                    + "Unlike calling outlook_search_messages then outlook_export_excel (which caps at 100 results and silently drops the rest), this tool counts the true total and collects up to the ceiling server-side in one call, then reports how many it exported vs the true total. "
                    + "Pass the SAME filter fields as outlook_search_messages (from, to, query, subject_contains, body_contains, scope, date_from, date_to, folder_id) plus a 'columns' array choosing from: subject, from, to, received_at, snippet, has_attachments, folder. Columns default to received_at/from/to/subject/snippet when omitted. "
                    + "This tool projects only those mechanical fields (it does NOT read full bodies and cannot summarize or synthesize). For a report that needs per-message AI summaries, instead page outlook_search_messages by date window, read up to 25 bodies per window, accumulate, and call outlook_export_pdf once. "
                    + "If the result says truncated:true, tell the user you exported N of M and suggest narrowing the date range to capture the rest. If it says complete:false, also tell them which part of the mailbox could not be read (incomplete_reason): the file is missing those messages.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("properties", new JObject(
                            new JProperty("query",            new JObject(new JProperty("type","string"),
                                                              new JProperty("description","Free-form keyword(s) matched against subject + body. Use dedicated fields for sender/recipient/dates."))),
                            new JProperty("from",             new JObject(new JProperty("type","string"),
                                                              new JProperty("description","Sender substring; matches display name OR email (case-insensitive)."))),
                            new JProperty("to",               new JObject(new JProperty("type","string"),
                                                              new JProperty("description","Recipient display name (substring). Outlook lists recipients by name, so use the name rather than the email address."))),
                            new JProperty("subject_contains", new JObject(new JProperty("type","string"))),
                            new JProperty("body_contains",    new JObject(new JProperty("type","string"))),
                            new JProperty("scope",            new JObject(new JProperty("type","string"),
                                                              new JProperty("enum", new JArray("current_folder","my_mailbox","all_mail","auto")),
                                                              new JProperty("description","Default auto, which searches all mail in every mailbox except system folders such as Deleted Items and Junk. my_mailbox is the user's own mailbox without shared mailboxes, archives or other data files, and much faster when there are many. current_folder is the folder open in Outlook, without its subfolders. folder_id overrides scope."))),
                            new JProperty("folder_id",        new JObject(new JProperty("type","string"),
                                                              new JProperty("description","Export only this folder and all its subfolders; for a whole mailbox that includes Deleted Items and Junk. Use outlook_list_folders to discover ids."))),
                            new JProperty("date_from",        new JObject(new JProperty("type","string"),
                                                              new JProperty("format","date-time"),
                                                              new JProperty("description","Inclusive lower bound, ISO-8601 UTC."))),
                            new JProperty("date_to",          new JObject(new JProperty("type","string"),
                                                              new JProperty("format","date-time"),
                                                              new JProperty("description","Exclusive upper bound, ISO-8601 UTC."))),
                            new JProperty("columns",          new JObject(new JProperty("type","array"),
                                                              new JProperty("items", new JObject(new JProperty("type","string"),
                                                                  new JProperty("enum", new JArray("subject","from","to","received_at","snippet","has_attachments","folder")))),
                                                              new JProperty("description","Mechanical columns to include. Defaults to received_at, from, to, subject, snippet. 'folder' is the folder the message lives in."))),
                            new JProperty("filename_hint",    new JObject(new JProperty("type","string"),
                                                              new JProperty("description","Optional base filename, e.g. 'IT-Creations-quotes'."))))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_get_current_selection",
                    "Read the messages currently selected in the user's active Explorer (e.g. messages they highlighted in the reading pane). Useful for 'reply to this', 'summarize this thread', etc. Returns empty when nothing is selected or when there is no active Explorer (e.g. the chat is anchored to a compose window).",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("properties", new JObject(
                            new JProperty("include_full_bodies", new JObject(
                                new JProperty("type","boolean"),
                                new JProperty("description","If true, returns full message body per item (up to 32 KB). Default false: 200-char snippet only."))),
                            new JProperty("max_items", new JObject(
                                new JProperty("type","integer"),
                                new JProperty("minimum",1),
                                new JProperty("maximum",20),
                                new JProperty("description","Hard cap on items returned. Default 5."))))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_list_recent_threads_with",
                    "List the most recent conversation threads with one person (Inbox + Sent), grouped by ConversationID. If complete is false, tell the user what may be missing.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("required", new JArray("recipient_email")),
                        new JProperty("properties", new JObject(
                            new JProperty("recipient_email", new JObject(new JProperty("type","string"),
                                                                         new JProperty("description","The person's display name as Outlook shows it, or their email address. Mail sent to them is matched by display name, so the name finds more."))),
                            new JProperty("max_threads", new JObject(new JProperty("type","integer"),
                                                                     new JProperty("minimum",1),
                                                                     new JProperty("maximum",20))))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_search_calendar",
                    "List the user's appointments in a period, each occurrence of a recurring one by itself. Use it for 'what's on today', 'am I free Friday at 3', 'when is the closing'. "
                    + "To look for one event without a date, search the coming year; for 'when did I last meet X' search back a year with sort_order:'latest'. "
                    + "Notes are not searched. For a person use their name, not their address. If complete is false, tell the user appointments may be missing.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("required", new JArray("date_from", "date_to")),
                        new JProperty("properties", new JObject(
                            new JProperty("date_from", Text(CalendarFrom)),
                            new JProperty("date_to", Text(CalendarTo)),
                            new JProperty("query", Text("Optional word or name in the subject, location, organizer or attendees.")),
                            new JProperty("sort_order", Choice("Default earliest first.", "earliest", "latest")),
                            new JProperty("max_results", Number("Default 50.", 1, 200)),
                            new JProperty("calendar", Choice(CalendarChoice, "default", "open_in_outlook")))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_read_appointment",
                    "Read one appointment in full: notes, attendees, reminder. Takes an id from outlook_search_calendar.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("required", new JArray("appointment_id")),
                        new JProperty("properties", new JObject(new JProperty("appointment_id", Text(null)))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_find_free_time",
                    "Find the gaps in the user's calendar that are long enough, within working hours. Use this instead of working gaps out yourself. "
                    + "Tentative appointments count as busy. not_counted_as_busy lists what Outlook shows as free, as it does with new all-day events: always mention those next to the days you suggest, since a trial or vacation may be among them. "
                    + "It looks at one calendar, not at those of the other attendees. If complete is false, a time may not be free after all: say so.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("required", new JArray("date_from", "date_to", "duration_minutes")),
                        new JProperty("properties", new JObject(
                            new JProperty("date_from", Text(CalendarFrom)),
                            new JProperty("date_to", Text(CalendarTo)),
                            new JProperty("duration_minutes", Number("How long the gap must be at least.", 5, 1440)),
                            new JProperty("day_start", Text("Earliest time of day, like 09:00 (the default).")),
                            new JProperty("day_end", Text("Latest time of day, like 17:00 (the default).")),
                            new JProperty("include_weekends", new JObject(new JProperty("type", "boolean"))),
                            new JProperty("calendar", Choice(CalendarChoice, "default", "open_in_outlook")))),
                        new JProperty("additionalProperties", false))),

                BuildToolEntry("outlook_new_appointment",
                    "Open a filled-in appointment window for the user to check and save. It does NOT save it and invites nobody; one call per event. "
                    + "When the event comes from an email, read the whole email first and use its time zone: write start and end with that zone's UTC offset on that date. "
                    + "Put links, dial-in and registration details in notes. If the date or time isn't stated, ask instead of guessing. "
                    + "Existing appointments can't be changed or deleted; the user does that in Outlook.",
                    new JObject(
                        new JProperty("type", "object"),
                        new JProperty("required", new JArray("subject", "start")),
                        new JProperty("properties", new JObject(
                            new JProperty("subject", Text(null)),
                            new JProperty("start", Text("Like 2026-05-04T14:00 for the user's own local time, or 2026-05-04T14:00:00-07:00 when the event states another time zone. For an all-day event only the first day, like 2026-05-04.")),
                            new JProperty("end", Text("Same form. For an all-day event the last day. Leave out to use duration_minutes.")),
                            new JProperty("duration_minutes", Number("Used without end. Default 30.", 1, 10080)),
                            new JProperty("all_day", new JObject(new JProperty("type", "boolean"))),
                            new JProperty("location", Text("Address, room, or the meeting link.")),
                            new JProperty("notes", Text("Plain text.")),
                            new JProperty("show_as", Choice("Leave out unless the user says.", "busy", "free", "tentative", "out_of_office", "working_elsewhere")),
                            new JProperty("category", Text("One Outlook category, only if the user names it.")),
                            new JProperty("reminder_minutes", Number("Minutes before the start, only if the user says.", 0, 40320)))),
                        new JProperty("additionalProperties", false))),
            };

            if (includeWriteTools)
            {
                // Per-tool gate against Config.EnabledWriteTools so an admin
                // can disable just one or two of the safe-writes without
                // losing the others. Default = all four enabled.
                var enabled = Config.EnabledWriteTools ?? new System.Collections.Generic.HashSet<string>(Config.AllWriteTools);

                if (enabled.Contains("outlook_create_draft"))
                {
                    arr.Add(BuildToolEntry("outlook_create_draft",
                        "Create a draft in the Drafts folder. Never sends. With in_reply_to_message_id it is a reply: body_plaintext goes above the quoted email, so don't repeat that.",
                        new JObject(
                            new JProperty("type", "object"),
                            new JProperty("required", new JArray("subject","body_plaintext")),
                            new JProperty("properties", new JObject(
                                new JProperty("subject", new JObject(new JProperty("type","string"))),
                                new JProperty("body_plaintext", new JObject(new JProperty("type","string"))),
                                new JProperty("to", new JObject(new JProperty("type","array"),
                                                                new JProperty("items", new JObject(new JProperty("type","string"))))),
                                new JProperty("cc", new JObject(new JProperty("type","array"),
                                                                new JProperty("items", new JObject(new JProperty("type","string"))))),
                                new JProperty("in_reply_to_message_id", new JObject(new JProperty("type","string"))))),
                            new JProperty("additionalProperties", false))));
                }

                if (enabled.Contains("outlook_mark_as_read"))
                {
                    arr.Add(BuildToolEntry("outlook_mark_as_read",
                        "Set or clear the UnRead flag on a message.",
                        new JObject(
                            new JProperty("type", "object"),
                            new JProperty("required", new JArray("message_id","read")),
                            new JProperty("properties", new JObject(
                                new JProperty("message_id", new JObject(new JProperty("type","string"))),
                                new JProperty("read", new JObject(new JProperty("type","boolean"))))),
                            new JProperty("additionalProperties", false))));
                }

                if (enabled.Contains("outlook_flag_message"))
                {
                    arr.Add(BuildToolEntry("outlook_flag_message",
                        "Set follow-up flag status: none | todo | complete.",
                        new JObject(
                            new JProperty("type", "object"),
                            new JProperty("required", new JArray("message_id","flag")),
                            new JProperty("properties", new JObject(
                                new JProperty("message_id", new JObject(new JProperty("type","string"))),
                                new JProperty("flag", new JObject(new JProperty("type","string"),
                                                                  new JProperty("enum", new JArray("none","todo","complete")))))),
                            new JProperty("additionalProperties", false))));
                }

                if (enabled.Contains("outlook_set_category"))
                {
                    arr.Add(BuildToolEntry("outlook_set_category",
                        "Replace a message's Categories with the single given value.",
                        new JObject(
                            new JProperty("type", "object"),
                            new JProperty("required", new JArray("message_id","category")),
                            new JProperty("properties", new JObject(
                                new JProperty("message_id", new JObject(new JProperty("type","string"))),
                                new JProperty("category", new JObject(new JProperty("type","string"))))),
                            new JProperty("additionalProperties", false))));
                }
            }

            return arr;
        }

        private const string CalendarFrom = "First day or time, ISO-8601, like 2026-05-04 or 2026-05-04T13:00:00-04:00; for the user's own local time leave the offset out, since it changes with daylight saving time.";
        private const string CalendarTo = "Last day (included) like 2026-05-08, or an end time. For the user's own times leave the offset out.";
        private const string CalendarChoice = "default is the user's own calendar. open_in_outlook is the calendar open in Outlook's main window, for example a shared one; the result says in which mailbox it is, so name that in your answer.";

        private static JObject Text(string description) => Field("string", description);

        private static JObject Choice(string description, params string[] values)
        {
            var field = Field("string", description);
            field["enum"] = new JArray(values);
            return field;
        }

        private static JObject Number(string description, int min, int max)
        {
            var field = Field("integer", description);
            field["minimum"] = min;
            field["maximum"] = max;
            return field;
        }

        private static JObject Field(string type, string description)
        {
            var field = new JObject(new JProperty("type", type));
            if (description != null) field["description"] = description;
            return field;
        }

        private static JObject BuildToolEntry(string name, string description, JObject parameters)
        {
            return new JObject(
                new JProperty("type", "function"),
                new JProperty("name", name),
                new JProperty("description", description),
                new JProperty("parameters", parameters));
        }
    }
}
