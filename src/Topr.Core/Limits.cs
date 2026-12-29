namespace Topr.Core
{
    /// <summary>
    /// Hard limits against zip bombs and hostile documents. The pilot only ever reads
    /// word/document.xml and never extracts entries to disk by name.
    /// </summary>
    public static class Limits
    {
        public const int MaxZipEntries = 4096;
        public const long MaxTotalUncompressed = 128L * 1024 * 1024;
        public const long MaxPartBytes = 32L * 1024 * 1024;
        public const long MaxFileBytes = 64L * 1024 * 1024;
        public const int MaxTableRows = 5000;
        public const int MaxTableColumns = 200;
        public const int MaxReports = 20;
    }
}
