using System;
using System.Collections.Generic;
using System.Text;

namespace Topr.Core
{
    public enum Severity
    {
        Info = 0,
        Warning = 1,
        Error = 2
    }

    /// <summary>Structured problem record. Every unresolved item ends up here and in the CSV protocol.</summary>
    public sealed class Issue
    {
        public Severity Severity;
        public string Code;
        public string Message;
        public string Where;

        /// <summary>Physical place in the file when the reader knows it; null for file-level issues.</summary>
        public SourceRef Source;

        public Issue(Severity severity, string code, string message, string where)
        {
            Severity = severity;
            Code = code;
            Message = message;
            Where = where ?? string.Empty;
        }

        public static Issue Error(string code, string message, string where)
        {
            return new Issue(Severity.Error, code, message, where);
        }

        public static Issue Warning(string code, string message, string where)
        {
            return new Issue(Severity.Warning, code, message, where);
        }

        public static Issue Info(string code, string message, string where)
        {
            return new Issue(Severity.Info, code, message, where);
        }

        public override string ToString()
        {
            return Severity.ToString().ToUpperInvariant() + " [" + Code + "] " + Message +
                   (string.IsNullOrEmpty(Where) ? string.Empty : " @ " + Where);
        }

        public static string FormatAll(IEnumerable<Issue> issues)
        {
            StringBuilder sb = new StringBuilder();
            if (issues == null) return sb.ToString();
            foreach (Issue i in issues) sb.AppendLine(i.ToString());
            return sb.ToString();
        }
    }

    public sealed class IssueList : List<Issue>
    {
        public void Add(Severity severity, string code, string message, string where)
        {
            Add(new Issue(severity, code, message, where));
        }

        public void Add(Severity severity, string code, string message, string where, SourceRef source)
        {
            Issue issue = new Issue(severity, code, message, where);
            issue.Source = source;
            Add(issue);
        }

        public bool HasErrors
        {
            get
            {
                for (int i = 0; i < Count; i++) if (this[i].Severity == Severity.Error) return true;
                return false;
            }
        }

        public int CountOf(Severity severity)
        {
            int n = 0;
            for (int i = 0; i < Count; i++) if (this[i].Severity == severity) n++;
            return n;
        }
    }
}
