using System;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// A mailbox operation that could not be done. <see cref="Code"/> is the
    /// error code the model sees, <see cref="Exception.Message"/> what to do next.
    /// </summary>
    public sealed class MailAccessException : Exception
    {
        public MailAccessException(string code, string message, Exception inner = null)
            : base(message, inner)
        {
            Code = code;
        }

        public string Code { get; }
    }
}
