using System;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace Topr.Core
{
    public enum FormatKind
    {
        Unreadable = 0,
        Empty = 1,
        Docx = 2,
        LegacyDoc = 3,
        Rtf = 4,
        Html = 5,
        Mht = 6,
        OtherZip = 7,
        OtherBinary = 8
    }

    public sealed class FormatProbeResult
    {
        public FormatKind Kind;
        public string Detail;
        public string ExtensionSeen;

        /// <summary>True only for OOXML WordprocessingML, which the pilot can actually process.</summary>
        public bool IsWordprocessing
        {
            get { return Kind == FormatKind.Docx; }
        }

        public string KindText
        {
            get
            {
                switch (Kind)
                {
                    case FormatKind.Empty: return "пустой файл";
                    case FormatKind.Docx: return "DOCX (OOXML WordprocessingML)";
                    case FormatKind.LegacyDoc: return "DOC 97-2003 (бинарный CFB, не OOXML)";
                    case FormatKind.Rtf: return "RTF";
                    case FormatKind.Html: return "HTML под видом документа";
                    case FormatKind.Mht: return "MHTML (веб-архив)";
                    case FormatKind.OtherZip: return "ZIP без word/document.xml";
                    case FormatKind.OtherBinary: return "неизвестный/повреждённый";
                    default: return "не читается";
                }
            }
        }

        public string Advice
        {
            get
            {
                switch (Kind)
                {
                    case FormatKind.LegacyDoc:
                        return "Это настоящий .doc 97-2003. Пилот его не разбирает и НЕ имитирует поддержку: " +
                               "откройте файл в своём Word и сохраните как «Документ Word (*.docx)», затем добавьте .docx.";
                    case FormatKind.Rtf:
                        return "Файл на самом деле RTF. Пересохраните в Word как «Документ Word (*.docx)».";
                    case FormatKind.Html:
                    case FormatKind.Mht:
                        return "Файл на самом деле веб-документ, а не Word. Пересохраните из Word в .docx.";
                    case FormatKind.OtherZip:
                        return "ZIP-контейнер без word/document.xml: это не документ Word.";
                    case FormatKind.OtherBinary:
                        return "Формат не опознан или файл повреждён. Проверьте, что это DOCX из Word.";
                    case FormatKind.Empty:
                        return "Файл нулевого размера.";
                    default:
                        return string.Empty;
                }
            }
        }
    }

    /// <summary>
    /// Diagnoses the REAL container format by content, not by file extension.
    /// Never throws on hostile input; never executes anything found inside.
    /// </summary>
    public static class FormatProbe
    {
        public static FormatProbeResult Probe(string path)
        {
            FormatProbeResult result = new FormatProbeResult();
            try
            {
                if (string.IsNullOrEmpty(path)) { result.Kind = FormatKind.Unreadable; result.Detail = "пустой путь"; return result; }
                FileInfo fi = new FileInfo(path);
                result.ExtensionSeen = fi.Extension;
                if (!fi.Exists) { result.Kind = FormatKind.Unreadable; result.Detail = "файл не найден"; return result; }
                if (fi.Length == 0) { result.Kind = FormatKind.Empty; result.Detail = "0 байт"; return result; }

                byte[] head = new byte[8];
                int read;
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    read = fs.Read(head, 0, head.Length);
                }

                if (read >= 8 && head[0] == 0xD0 && head[1] == 0xCF && head[2] == 0x11 && head[3] == 0xE0 &&
                    head[4] == 0xA1 && head[5] == 0xB1 && head[6] == 0x1A && head[7] == 0xE1)
                {
                    result.Kind = FormatKind.LegacyDoc;
                    result.Detail = "сигнатура OLE2/CFB (D0CF11E0...)";
                    return result;
                }

                if (read >= 4 && head[0] == 0x50 && head[1] == 0x4B && (head[2] == 0x03 || head[2] == 0x05))
                {
                    return ProbeZip(path);
                }

                string ascii = ReadHeadText(path, 512);
                string trimmed = ascii.TrimStart('\uFEFF', ' ', '\t', '\r', '\n');

                if (trimmed.StartsWith("{\\rtf", StringComparison.OrdinalIgnoreCase))
                {
                    result.Kind = FormatKind.Rtf;
                    result.Detail = "сигнатура {\\rtf";
                    return result;
                }
                if (trimmed.StartsWith("MIME-Version", StringComparison.OrdinalIgnoreCase))
                {
                    result.Kind = FormatKind.Mht;
                    result.Detail = "MIME-заголовок";
                    return result;
                }
                if (trimmed.StartsWith("<", StringComparison.Ordinal))
                {
                    string low = trimmed.ToLowerInvariant();
                    if (low.Contains("<html") || low.Contains("<!doctype") || low.Contains("<?xml"))
                    {
                        result.Kind = FormatKind.Html;
                        result.Detail = "разметка HTML/XML";
                        return result;
                    }
                }

                result.Kind = FormatKind.OtherBinary;
                result.Detail = "первые байты: " + BitConverter.ToString(head, 0, read);
                return result;
            }
            catch (Exception ex)
            {
                result.Kind = FormatKind.Unreadable;
                result.Detail = ex.GetType().Name + ": " + ex.Message;
                return result;
            }
        }

        private static FormatProbeResult ProbeZip(string path)
        {
            FormatProbeResult result = new FormatProbeResult();
            try
            {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read, false))
                {
                    bool hasDocument = false;
                    bool hasContentTypes = false;
                    int entries = 0;
                    foreach (ZipArchiveEntry e in zip.Entries)
                    {
                        entries++;
                        if (e.FullName == "word/document.xml") hasDocument = true;
                        if (e.FullName == "[Content_Types].xml") hasContentTypes = true;
                        if (entries > Limits.MaxZipEntries) break;
                    }

                    if (hasDocument)
                    {
                        result.Kind = FormatKind.Docx;
                        result.Detail = "OOXML, word/document.xml найден";
                    }
                    else
                    {
                        result.Kind = FormatKind.OtherZip;
                        result.Detail = hasContentTypes
                            ? "OOXML-пакет без word/document.xml"
                            : "ZIP-архив без OOXML-разметки";
                    }
                    return result;
                }
            }
            catch (InvalidDataException ide)
            {
                result.Kind = FormatKind.OtherBinary;
                result.Detail = "повреждённый ZIP: " + ide.Message;
                return result;
            }
            catch (Exception ex)
            {
                result.Kind = FormatKind.Unreadable;
                result.Detail = ex.GetType().Name + ": " + ex.Message;
                return result;
            }
        }

        private static string ReadHeadText(string path, int maxBytes)
        {
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                byte[] buffer = new byte[maxBytes];
                int n = fs.Read(buffer, 0, buffer.Length);
                return Encoding.UTF8.GetString(buffer, 0, n);
            }
        }
    }
}
