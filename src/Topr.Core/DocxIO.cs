using System;
using System.IO;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;

namespace Topr.Core
{
    /// <summary>
    /// Secure DOCX access: reads only word/document.xml, never resolves DTDs or external
    /// entities, never extracts entries by path, never executes anything from the input.
    /// </summary>
    public static class DocxIO
    {
        public static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        public static readonly XNamespace Xml = XNamespace.Xml;

        public const string DocumentPart = "word/document.xml";

        public static XDocument LoadDocument(string path, out string error)
        {
            error = null;
            try
            {
                FileInfo fi = new FileInfo(path);
                if (!fi.Exists) { error = "файл не найден"; return null; }
                if (fi.Length > Limits.MaxFileBytes) { error = "файл больше " + Limits.MaxFileBytes + " байт"; return null; }

                byte[] bytes;
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read, false))
                {
                    ZipArchiveEntry entry = zip.GetEntry(DocumentPart);
                    if (entry == null) { error = "в пакете нет " + DocumentPart; return null; }
                    if (entry.Length > Limits.MaxPartBytes)
                    {
                        error = "word/document.xml больше " + Limits.MaxPartBytes + " байт";
                        return null;
                    }
                    using (Stream s = entry.Open())
                    {
                        bytes = ReadAll(s, Limits.MaxPartBytes);
                    }
                }

                if (bytes == null || bytes.Length == 0) { error = "word/document.xml пуст"; return null; }

                XmlReaderSettings settings = new XmlReaderSettings();
                settings.DtdProcessing = DtdProcessing.Prohibit; // no DTD, therefore no entity expansion
                settings.XmlResolver = null;                    // no external resolution, no network, no file access
                settings.MaxCharactersInDocument = Limits.MaxPartBytes;
                settings.MaxCharactersFromEntities = 64;
                settings.CheckCharacters = false;
                settings.CloseInput = true;

                using (MemoryStream ms = new MemoryStream(bytes, false))
                using (XmlReader reader = XmlReader.Create(ms, settings))
                {
                    return XDocument.Load(reader, LoadOptions.None);
                }
            }
            catch (XmlException xe)
            {
                error = "document.xml повреждён: " + xe.Message;
                return null;
            }
            catch (InvalidDataException ide)
            {
                error = "ZIP-контейнер повреждён: " + ide.Message;
                return null;
            }
            catch (Exception ex)
            {
                error = ex.GetType().Name + ": " + ex.Message;
                return null;
            }
        }

        /// <summary>
        /// Writes a NEW docx: every part of <paramref name="sourceDocx"/> is copied verbatim
        /// except word/document.xml, which is replaced. The source file is never modified.
        /// </summary>
        public static bool SaveAsNewDocument(string sourceDocx, XDocument document, string outPath, out string error)
        {
            error = null;
            string temp = outPath + ".partial";
            try
            {
                if (string.Equals(Path.GetFullPath(sourceDocx), Path.GetFullPath(outPath), StringComparison.OrdinalIgnoreCase))
                {
                    error = "запись поверх исходного файла запрещена";
                    return false;
                }

                string dir = Path.GetDirectoryName(Path.GetFullPath(outPath));
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
                if (File.Exists(temp)) File.Delete(temp);

                using (FileStream src = new FileStream(sourceDocx, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (ZipArchive inZip = new ZipArchive(src, ZipArchiveMode.Read, false))
                using (FileStream dst = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                using (ZipArchive outZip = new ZipArchive(dst, ZipArchiveMode.Create))
                {
                    foreach (ZipArchiveEntry entry in inZip.Entries)
                    {
                        if (entry.FullName == DocumentPart) continue;
                        if (entry.FullName.EndsWith("/", StringComparison.Ordinal)) continue;

                        ZipArchiveEntry copy = outZip.CreateEntry(entry.FullName, CompressionLevel.Optimal);
                        try { copy.LastWriteTime = entry.LastWriteTime; }
                        catch (ArgumentOutOfRangeException) { /* zip timestamps are not our data */ }

                        using (Stream rs = entry.Open())
                        using (Stream ws = copy.Open())
                        {
                            rs.CopyTo(ws);
                        }
                    }

                    ZipArchiveEntry part = outZip.CreateEntry(DocumentPart, CompressionLevel.Optimal);
                    XmlWriterSettings ws2 = new XmlWriterSettings();
                    ws2.Encoding = new System.Text.UTF8Encoding(false);
                    ws2.Indent = false;
                    ws2.OmitXmlDeclaration = false;
                    ws2.CheckCharacters = false;
                    using (Stream s = part.Open())
                    using (XmlWriter writer = XmlWriter.Create(s, ws2))
                    {
                        document.Save(writer);
                    }
                }

                if (File.Exists(outPath)) File.Delete(outPath);
                File.Move(temp, outPath);
                return true;
            }
            catch (Exception ex)
            {
                error = ex.GetType().Name + ": " + ex.Message;
                try { if (File.Exists(temp)) File.Delete(temp); }
                catch (Exception) { /* best effort cleanup */ }
                return false;
            }
        }

        private static byte[] ReadAll(Stream stream, long limit)
        {
            using (MemoryStream ms = new MemoryStream())
            {
                byte[] buffer = new byte[81920];
                long total = 0;
                int n;
                while ((n = stream.Read(buffer, 0, buffer.Length)) > 0)
                {
                    total += n;
                    if (total > limit) throw new InvalidDataException("часть документа превышает лимит " + limit + " байт");
                    ms.Write(buffer, 0, n);
                }
                return ms.ToArray();
            }
        }
    }
}
