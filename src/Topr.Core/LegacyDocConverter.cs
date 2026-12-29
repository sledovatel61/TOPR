using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;

namespace Topr.Core
{
    /// <summary>
    /// Reads a legacy Word 97-2003 «.doc» by letting an installed Microsoft Word save a TEMPORARY COPY as .docx.
    ///
    /// • The source file is never opened and never changed: its bytes are copied into a private temp folder
    ///   and only that copy is handed to Word. The copy is written as a new file, so it carries no
    ///   «downloaded from the internet» mark that would send Word into Protected View.
    /// • Word runs invisible, without alerts, read-only, and with macros disabled (AutomationSecurity = ForceDisable).
    ///   If macros cannot be disabled the file is not opened at all.
    /// • Word is reached late-bound through its ProgID: the project needs no Office reference.
    /// • Without Word the result is an explicit error with the action to save the file as .docx by hand.
    /// • The converted copy is read by the same strict reader as any .docx; nothing is guessed.
    /// </summary>
    public static class LegacyDocConverter
    {
        private const string WordProgId = "Word.Application";
        private const string TempPrefix = "TOPR-doc-";
        private const int WdFormatXmlDocument = 16;          // .docx
        private const int WdDoNotSaveChanges = 0;
        private const int WdAlertsNone = 0;
        private const int MsoAutomationSecurityForceDisable = 3;

        /// <summary>
        /// Converts <paramref name="sourcePath"/> to a temporary .docx. On success <paramref name="docxPath"/> is the
        /// copy; the caller must pass it to <see cref="Cleanup"/> when done. On failure <paramref name="error"/>
        /// says what happened and what to do.
        /// </summary>
        public static bool TryConvert(string sourcePath, out string docxPath, out string error)
        {
            docxPath = null;
            error = null;

            if (string.IsNullOrEmpty(sourcePath) || !File.Exists(sourcePath))
            {
                error = "файл не найден";
                return false;
            }

            Type wordType = null;
            try { wordType = Type.GetTypeFromProgID(WordProgId); }
            catch (Exception) { wordType = null; }
            if (wordType == null)
            {
                error = "на этом компьютере не установлен Microsoft Word — файл .doc не читается. " +
                        "Откройте его в Word и сохраните как «Документ Word (*.docx)».";
                return false;
            }

            string work = Path.Combine(Path.GetTempPath(), TempPrefix + Guid.NewGuid().ToString("N"));
            string copy = Path.Combine(work, "copy.doc");
            string output = Path.Combine(work, "copy.docx");
            object app = null;
            object docs = null;
            object doc = null;
            bool quitDone = false;

            try
            {
                Directory.CreateDirectory(work);
                File.WriteAllBytes(copy, File.ReadAllBytes(sourcePath));   // new file: no Zone.Identifier mark

                app = Activator.CreateInstance(wordType);
                SetProperty(app, "Visible", false);
                SetProperty(app, "DisplayAlerts", WdAlertsNone);
                SetProperty(app, "AutomationSecurity", MsoAutomationSecurityForceDisable);

                docs = GetProperty(app, "Documents");
                doc = InvokeNamed(docs, "Open",
                    new object[] { copy, false, true, false },
                    new string[] { "FileName", "ConfirmConversions", "ReadOnly", "AddToRecentFiles" });

                InvokeNamed(doc, "SaveAs",
                    new object[] { output, WdFormatXmlDocument },
                    new string[] { "FileName", "FileFormat" });

                InvokeNamed(doc, "Close", new object[] { WdDoNotSaveChanges }, new string[] { "SaveChanges" });
                doc = null;

                InvokeNamed(app, "Quit", new object[] { WdDoNotSaveChanges }, new string[] { "SaveChanges" });
                quitDone = true;

                FileInfo info = new FileInfo(output);
                if (!info.Exists || info.Length == 0)
                {
                    error = "Word не сохранил копию файла как .docx. Сохраните файл в Word вручную как «Документ Word (*.docx)».";
                    DeleteWork(work);
                    return false;
                }

                docxPath = output;
                return true;
            }
            catch (Exception ex)
            {
                error = "Word не смог открыть или сохранить файл: " + Describe(ex) +
                        ". Откройте его в Word и сохраните как «Документ Word (*.docx)».";
                DeleteWork(work);
                return false;
            }
            finally
            {
                if (app != null && !quitDone)
                {
                    try { InvokeNamed(app, "Quit", new object[] { WdDoNotSaveChanges }, new string[] { "SaveChanges" }); }
                    catch (Exception) { }
                }
                ReleaseCom(doc);
                ReleaseCom(docs);
                ReleaseCom(app);
            }
        }

        /// <summary>Deletes the temporary folder of a converted copy. Only folders created by this class are touched.</summary>
        public static void Cleanup(string docxPath)
        {
            if (string.IsNullOrEmpty(docxPath)) return;
            try
            {
                string folder = Path.GetDirectoryName(docxPath);
                if (folder == null) return;
                if (Path.GetFileName(folder).StartsWith(TempPrefix, StringComparison.Ordinal))
                {
                    Directory.Delete(folder, true);
                }
            }
            catch (Exception)
            {
                // A locked temp copy is left behind; it lives in the user's temp folder and holds no output.
            }
        }

        private static void DeleteWork(string work)
        {
            try
            {
                if (Directory.Exists(work)) Directory.Delete(work, true);
            }
            catch (Exception) { }
        }

        private static object GetProperty(object target, string name)
        {
            return target.GetType().InvokeMember(name, BindingFlags.GetProperty, null, target, null,
                                                 CultureInfo.InvariantCulture);
        }

        private static void SetProperty(object target, string name, object value)
        {
            target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new object[] { value },
                                          CultureInfo.InvariantCulture);
        }

        private static object InvokeNamed(object target, string name, object[] args, string[] names)
        {
            return target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, args, null,
                                                 CultureInfo.InvariantCulture, names);
        }

        private static void ReleaseCom(object obj)
        {
            if (obj == null) return;
            try
            {
                if (Marshal.IsComObject(obj)) Marshal.ReleaseComObject(obj);
            }
            catch (Exception) { }
        }

        private static string Describe(Exception ex)
        {
            Exception inner = ex;
            while (inner is TargetInvocationException && inner.InnerException != null) inner = inner.InnerException;
            string text = inner.Message ?? string.Empty;
            return text.Length == 0 ? inner.GetType().Name : text.Trim();
        }
    }
}
