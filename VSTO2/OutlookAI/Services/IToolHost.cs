using System.Threading;
using System.Threading.Tasks;

namespace OutlookAI.Services
{
    /// <summary>
    /// Seam between CodexChatService and Outlook tool execution. Production
    /// implementation is OutlookToolHost (Task 20). Tests use FakeToolHost.
    /// </summary>
    public interface IToolHost
    {
        /// <summary>Called once per user message, before any tool runs for it.</summary>
        void BeginTurn();

        Task<string> DispatchAsync(string toolName, string argsJson, CancellationToken ct);
    }
}
