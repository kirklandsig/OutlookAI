using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Tool: outlook_list_folders. Returns the mail folders (max depth 6, max 200).
    /// </summary>
    public sealed class OutlookListFoldersTool : IOutlookTool
    {
        public string Name => "outlook_list_folders";

        public Task<string> ExecuteAsync(string argsJson, IOutlookSurface surface, CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();
            var folders = surface.ListFolders(ct) ?? new FolderListResult();
            var json = new JObject(
                new JProperty("folders", new JArray(folders.Folders.Select(f =>
                    new JObject(
                        new JProperty("id", f.Id ?? ""),
                        new JProperty("name", f.Name ?? ""),
                        new JProperty("parent_id", f.ParentId),
                        new JProperty("item_count", f.ItemCount))))),
                new JProperty("total_folders", folders.Total),
                new JProperty("truncated", folders.Total > folders.Folders.Count));
            folders.Coverage.WriteTo(json);
            return Task.FromResult(json.ToString(Newtonsoft.Json.Formatting.None));
        }
    }
}
