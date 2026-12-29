using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace Topr.Core
{
    public sealed class ExportResult
    {
        public bool Ok;
        public string Error = string.Empty;
        public int Written;
        public string Path = string.Empty;
        public readonly IssueList Issues = new IssueList();
    }

    /// <summary>
    /// Writes results into a COPY of the approved template. Service rows, headers, block titles
    /// and section 3.2 are never modified; only numeric data cells receive values.
    /// </summary>
    public static class DocxExporter
    {
        public static ExportResult ExportSummary(string templatePath, PilotSummary summary, string outPath)
        {
            return ExportSummary(templatePath, summary, outPath, null);
        }

        public static ExportResult ExportSummary(string templatePath, PilotSummary summary, string outPath,
                                                 IList<string> protectedPaths)
        {
            ExportResult result = new ExportResult();
            result.Path = outPath;

            if (summary == null) { result.Error = "нет свода для экспорта"; return result; }
            if (IsProtected(outPath, templatePath, protectedPaths))
            {
                result.Error = "запись поверх исходного файла запрещена: " + outPath +
                               ". Итог всегда пишется в новый файл.";
                return result;
            }

            string error;
            XDocument document = DocxIO.LoadDocument(templatePath, out error);
            if (document == null) { result.Error = "шаблон не читается: " + error; return result; }

            TemplateModel model = TemplateExtractor.ExtractFromDocument(document, templatePath);
            if (!model.IsValid)
            {
                result.Error = "шаблон в момент экспорта не прошёл проверку: " + Issue.FormatAll(model.Issues);
                return result;
            }

            if (!string.Equals(model.Signature, summary.TemplateSignature, StringComparison.Ordinal))
            {
                result.Error = "свод построен по другому шаблону; экспорт остановлен, чтобы не записать числа не в те поля";
                return result;
            }

            for (int i = 0; i < summary.Fields.Count; i++)
            {
                FieldAggregate field = summary.Fields[i];
                if (!field.HasSum) continue;
                if (field.StructuralNa) continue;

                CellModel cell = FindCell(model, field.TableKey, field.RowKey, field.ColumnKey);
                if (cell == null)
                {
                    result.Issues.Add(Severity.Error, "export-cell-missing",
                        "позиция свода не найдена в шаблоне: " + field.FieldKey, field.RowDisplay);
                    continue;
                }

                SetCellText(cell.Node, field.Sum.ToString(CultureInfo.InvariantCulture));
                result.Written++;
            }

            AddMarker(document, summary.MarkerLine + ". " + summary.Describe());

            result.Issues.Add(Severity.Info, "export-untouched",
                "служебные строки, шапки, заголовки блоков и раздел 3.2 не изменялись", outPath);

            if (!DocxIO.SaveAsNewDocument(templatePath, document, outPath, out error))
            {
                result.Error = error;
                return result;
            }

            result.Ok = true;
            return result;
        }

        /// <summary>
        /// Writes what was actually read from one report back into a copy of the template.
        /// Used for the round-trip check and for showing a zone's numbers in the form layout.
        /// </summary>
        public static ExportResult ExportZone(string templatePath, ZoneReading zone, string outPath,
                                              string zoneLabel, string version)
        {
            return ExportZone(templatePath, zone, outPath, zoneLabel, version, null);
        }

        public static ExportResult ExportZone(string templatePath, ZoneReading zone, string outPath,
                                              string zoneLabel, string version, IList<string> protectedPaths)
        {
            ExportResult result = new ExportResult();
            result.Path = outPath;

            if (zone == null || !zone.Readable) { result.Error = "зона не прочитана"; return result; }
            if (IsProtected(outPath, templatePath, protectedPaths))
            {
                result.Error = "запись поверх исходного файла запрещена: " + outPath;
                return result;
            }

            string error;
            XDocument document = DocxIO.LoadDocument(templatePath, out error);
            if (document == null) { result.Error = "шаблон не читается: " + error; return result; }

            TemplateModel model = TemplateExtractor.ExtractFromDocument(document, templatePath);
            if (!model.IsValid)
            {
                result.Error = "шаблон не прошёл проверку: " + Issue.FormatAll(model.Issues);
                return result;
            }

            for (int i = 0; i < zone.Cells.Count; i++)
            {
                CellReading reading = zone.Cells[i];
                if (!reading.Countable) continue;

                CellModel cell = FindCell(model, reading.TableKey, reading.RowKey, reading.ColumnKey);
                if (cell == null || cell.StructuralNa) continue;

                SetCellText(cell.Node, reading.Number.ToString(CultureInfo.InvariantCulture));
                result.Written++;
            }

            AddMarker(document, "КОПИЯ ЗОНЫ (пилот): " + (zoneLabel ?? string.Empty) +
                                (string.IsNullOrEmpty(version) ? string.Empty : ", версия " + version) +
                                "; файл " + zone.FileName + "; sha256 " + Hashing.Short(zone.Sha256, 12) +
                                ". Пустые и изолированные позиции оставлены как в бланке. Это не официальный отчёт.");

            if (!DocxIO.SaveAsNewDocument(templatePath, document, outPath, out error))
            {
                result.Error = error;
                return result;
            }

            result.Ok = true;
            return result;
        }

        /// <summary>True when the target path is the template or any of the source reports.</summary>
        public static bool IsProtected(string outPath, string templatePath, IList<string> protectedPaths)
        {
            if (string.IsNullOrEmpty(outPath)) return true;

            string target;
            try { target = System.IO.Path.GetFullPath(outPath); }
            catch (Exception) { return true; }

            if (!string.IsNullOrEmpty(templatePath) && SamePath(target, templatePath)) return true;

            if (protectedPaths != null)
            {
                for (int i = 0; i < protectedPaths.Count; i++)
                {
                    if (SamePath(target, protectedPaths[i])) return true;
                }
            }
            return false;
        }

        private static bool SamePath(string fullTarget, string candidate)
        {
            if (string.IsNullOrEmpty(candidate)) return false;
            try
            {
                return string.Equals(fullTarget, System.IO.Path.GetFullPath(candidate), StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception)
            {
                return false;
            }
        }

        public static CellModel FindCell(TemplateModel model, string tableKey, string rowKey, string columnKey)
        {
            TableModel table = model.FindTable(tableKey);
            if (table == null) return null;
            RowModel row = table.FindRow(rowKey);
            if (row == null) return null;
            for (int i = 0; i < row.Cells.Count; i++)
            {
                if (string.Equals(row.Cells[i].ColumnKey, columnKey, StringComparison.Ordinal)) return row.Cells[i];
            }
            return null;
        }

        /// <summary>
        /// Replaces the visible text of a cell while keeping its paragraph and run formatting.
        /// Extra paragraphs and runs are removed so that no stale numbers survive.
        /// </summary>
        public static void SetCellText(XElement tc, string text)
        {
            if (tc == null) return;
            XNamespace w = DocxIO.W;

            List<XElement> paragraphs = new List<XElement>();
            foreach (XElement p in tc.Elements(w + "p")) paragraphs.Add(p);

            XElement first;
            if (paragraphs.Count == 0)
            {
                first = new XElement(w + "p");
                tc.AddFirst(first);
            }
            else
            {
                first = paragraphs[0];
                for (int i = 1; i < paragraphs.Count; i++) paragraphs[i].Remove();
            }

            XElement rPr = null;
            foreach (XElement run in first.Elements(w + "r"))
            {
                XElement props = run.Element(w + "rPr");
                if (props != null) { rPr = props; break; }
            }

            List<XElement> toRemove = new List<XElement>();
            foreach (XElement child in first.Elements())
            {
                if (child.Name == w + "r" || child.Name == w + "t" || child.Name == w + "proofErr") toRemove.Add(child);
            }
            for (int i = 0; i < toRemove.Count; i++) toRemove[i].Remove();

            XElement newRun = new XElement(w + "r");
            if (rPr != null) newRun.Add(new XElement(rPr));
            XElement t = new XElement(w + "t", text);
            t.SetAttributeValue(DocxIO.Xml + "space", "preserve");
            newRun.Add(t);
            first.Add(newRun);
        }

        /// <summary>Adds a visible marker paragraph at the end of the body (never replaces content).</summary>
        public static void AddMarker(XDocument document, string text)
        {
            if (document == null || document.Root == null || string.IsNullOrEmpty(text)) return;
            XNamespace w = DocxIO.W;

            XElement body = document.Root.Element(w + "body");
            if (body == null) return;

            XElement paragraph = new XElement(w + "p",
                new XElement(w + "pPr", new XElement(w + "jc", new XAttribute(w + "val", "center"))),
                new XElement(w + "r",
                    new XElement(w + "rPr", new XElement(w + "b")),
                    new XElement(w + "t", text)));

            XElement sectPr = body.Element(w + "sectPr");
            if (sectPr != null) sectPr.AddBeforeSelf(paragraph);
            else body.Add(paragraph);
        }
    }
}
