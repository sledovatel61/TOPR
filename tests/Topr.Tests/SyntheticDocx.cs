using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace Topr.Tests
{
    public sealed class CellSpec
    {
        public string Text = string.Empty;
        public int Span = 1;
        /// <summary>null, "restart" or "cont".</summary>
        public string Merge;

        /// <summary>"#" means: this is a numeric data cell, the value provider decides.</summary>
        public bool IsValue
        {
            get { return Text == "#"; }
        }

        /// <summary>True for any cell of the data area (including empty merged ones).</summary>
        public bool IsData;
    }

    public sealed class RowSpec
    {
        public readonly List<CellSpec> Cells = new List<CellSpec>();
    }

    public sealed class TableSpec
    {
        public int Columns;
        public readonly List<RowSpec> Rows = new List<RowSpec>();
    }

    /// <summary>
    /// Builds synthetic DOCX packages from scratch. No real forms, no downloaded documents:
    /// the tests generate everything they need at run time and delete it afterwards.
    /// </summary>
    public static class SyntheticDocx
    {
        public static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        public static CellSpec C(string text)
        {
            CellSpec cell = new CellSpec();
            cell.Text = text;
            return cell;
        }

        public static CellSpec C(string text, int span)
        {
            CellSpec cell = new CellSpec();
            cell.Text = text;
            cell.Span = span;
            return cell;
        }

        public static CellSpec C(string text, int span, string merge)
        {
            CellSpec cell = new CellSpec();
            cell.Text = text;
            cell.Span = span;
            cell.Merge = merge;
            return cell;
        }

        public static CellSpec V()
        {
            CellSpec cell = C("#");
            cell.IsData = true;
            return cell;
        }

        /// <summary>An (usually empty) data cell that is not a number, e.g. a merged region.</summary>
        public static CellSpec D(string text, int span, string merge)
        {
            CellSpec cell = C(text, span, merge);
            cell.IsData = true;
            return cell;
        }

        public static RowSpec R(params CellSpec[] cells)
        {
            RowSpec row = new RowSpec();
            for (int i = 0; i < cells.Length; i++) row.Cells.Add(cells[i]);
            return row;
        }

        public static RowSpec Band(string text, int columns)
        {
            return R(C(text, columns));
        }

        public static void Save(string path, string title, List<TableSpec> tables, Func<int, int, int, string> valueAt)
        {
            XDocument document = BuildDocument(title, tables, valueAt);
            string dir = Path.GetDirectoryName(Path.GetFullPath(path));
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            if (File.Exists(path)) File.Delete(path);

            using (FileStream fs = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                WriteEntry(zip, "[Content_Types].xml", ContentTypes());
                WriteEntry(zip, "_rels/.rels", RootRels());
                MemoryStream ms = new MemoryStream();
                document.Save(ms);
                WriteEntry(zip, "word/document.xml", Encoding.UTF8.GetString(ms.ToArray()));
            }
        }

        public static XDocument BuildDocument(string title, List<TableSpec> tables, Func<int, int, int, string> valueAt)
        {
            XElement body = new XElement(W + "body");

            if (!string.IsNullOrEmpty(title))
            {
                XElement p = new XElement(W + "p",
                    new XElement(W + "r", new XElement(W + "t", title)));
                body.Add(p);
            }

            for (int t = 0; t < tables.Count; t++)
            {
                body.Add(BuildTable(tables[t], t, valueAt));
                body.Add(new XElement(W + "p"));
            }

            body.Add(new XElement(W + "sectPr",
                new XElement(W + "pgSz", new XAttribute(W + "w", "16838"), new XAttribute(W + "h", "11906"),
                             new XAttribute(W + "orient", "landscape")),
                new XElement(W + "pgMar", new XAttribute(W + "top", "851"), new XAttribute(W + "right", "992"),
                             new XAttribute(W + "bottom", "1134"), new XAttribute(W + "left", "992"))));

            return new XDocument(
                new XDeclaration("1.0", "UTF-8", "yes"),
                new XElement(W + "document", body));
        }

        private static XElement BuildTable(TableSpec table, int tableIndex, Func<int, int, int, string> valueAt)
        {
            XElement tbl = new XElement(W + "tbl");

            tbl.Add(new XElement(W + "tblPr",
                new XElement(W + "tblW", new XAttribute(W + "w", "0"), new XAttribute(W + "type", "auto")),
                new XElement(W + "tblBorders",
                    new XElement(W + "top", new XAttribute(W + "val", "single"), new XAttribute(W + "sz", "4")),
                    new XElement(W + "left", new XAttribute(W + "val", "single"), new XAttribute(W + "sz", "4")),
                    new XElement(W + "bottom", new XAttribute(W + "val", "single"), new XAttribute(W + "sz", "4")),
                    new XElement(W + "right", new XAttribute(W + "val", "single"), new XAttribute(W + "sz", "4")),
                    new XElement(W + "insideH", new XAttribute(W + "val", "single"), new XAttribute(W + "sz", "4")),
                    new XElement(W + "insideV", new XAttribute(W + "val", "single"), new XAttribute(W + "sz", "4")))));

            XElement grid = new XElement(W + "tblGrid");
            for (int c = 0; c < table.Columns; c++)
            {
                grid.Add(new XElement(W + "gridCol", new XAttribute(W + "w", (9000 / Math.Max(1, table.Columns)).ToString())));
            }
            tbl.Add(grid);

            for (int r = 0; r < table.Rows.Count; r++)
            {
                XElement tr = new XElement(W + "tr");
                int valueOrdinal = 0;

                for (int c = 0; c < table.Rows[r].Cells.Count; c++)
                {
                    CellSpec spec = table.Rows[r].Cells[c];
                    string text = spec.Text;

                    if (spec.IsValue)
                    {
                        text = valueAt == null ? "0" : valueAt(tableIndex, r, valueOrdinal);
                        valueOrdinal++;
                        if (text == null) text = string.Empty;
                    }

                    XElement tcPr = new XElement(W + "tcPr");
                    if (spec.Span > 1)
                    {
                        tcPr.Add(new XElement(W + "gridSpan", new XAttribute(W + "val", spec.Span.ToString())));
                    }
                    if (spec.Merge == "restart")
                    {
                        tcPr.Add(new XElement(W + "vMerge", new XAttribute(W + "val", "restart")));
                    }
                    else if (spec.Merge == "cont")
                    {
                        tcPr.Add(new XElement(W + "vMerge"));
                    }

                    XElement tc = new XElement(W + "tc");
                    if (tcPr.HasElements) tc.Add(tcPr);

                    XElement p = new XElement(W + "p");
                    if (text.Length > 0)
                    {
                        p.Add(new XElement(W + "r", new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text)));
                    }
                    tc.Add(p);
                    tr.Add(tc);
                }

                tbl.Add(tr);
            }

            return tbl;
        }

        private static void WriteEntry(ZipArchive zip, string name, string content)
        {
            ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.Optimal);
            using (Stream s = entry.Open())
            {
                byte[] bytes = new UTF8Encoding(false).GetBytes(content);
                s.Write(bytes, 0, bytes.Length);
            }
        }

        private static string ContentTypes()
        {
            return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                   "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                   "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                   "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                   "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
                   "</Types>";
        }

        private static string RootRels()
        {
            return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                   "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                   "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
                   "</Relationships>";
        }
    }
}
