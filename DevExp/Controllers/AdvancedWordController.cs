using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Web.Mvc;
using DevExp.Modal;
using DevExpress.Web.Mvc;
using DevExpress.XtraRichEdit;
using DevExpress.XtraRichEdit.API.Native;

namespace DevExp.Controllers
{
    public class AdvancedWordController : Controller
    {
        public ActionResult Index(string fileName = "DefaultSTPProtocol")
        {
            string safeName = SanitizeFileName(fileName);

            string workDir = Server.MapPath("~/App_Data/WorkDirectory");
            string workFileName = $"{safeName}_{Session.SessionID}.docx";
            string workFilePath = Path.Combine(workDir, workFileName);

            Directory.CreateDirectory(workDir);

            string sourcePath = Path.Combine(Server.MapPath("~/Content/files"), safeName + ".docx");

            // Create from template if doesn't exist
            if (!System.IO.File.Exists(sourcePath))
                CreateFromTemplate(sourcePath);

            // Always build a fresh protected work copy for the editor
            BuildProtectedWorkCopy(sourcePath, workFilePath);

            ViewBag.FileName = safeName;
            ViewBag.WorkFileName = workFileName;
            ViewBag.FilePath = workFilePath;

            return View();
        }

        public ActionResult RichEditPartial(string fileName, string workFileName)
        {
            string workFilePath = Path.Combine(
                Server.MapPath("~/App_Data/WorkDirectory"), workFileName ?? "");

            if (!System.IO.File.Exists(workFilePath))
            {
                string sourcePath = Path.Combine(
                    Server.MapPath("~/Content/files"), fileName + ".docx");
                BuildProtectedWorkCopy(sourcePath, workFilePath);
            }

            return RichEditExtension.Open("RichEditor", workFilePath, DevExpress.XtraRichEdit.DocumentFormat.OpenXml);
        }

        public ActionResult RichEditSave(string fileName, string workFileName)
        {
            try
            {
                string workFilePath = Path.Combine(
                    Server.MapPath("~/App_Data/WorkDirectory"), workFileName ?? "");

                // Save current editor state to work file
                RichEditExtension.SaveCopy("RichEditor", workFilePath);

                // Strip protection before saving to permanent storage
                string outputDir = Server.MapPath("~/Content/files");
                string outputPath = Path.Combine(outputDir, fileName + ".docx");
                Directory.CreateDirectory(outputDir);

                using (var server = new RichEditDocumentServer())
                {
                    server.LoadDocument(workFilePath, DevExpress.XtraRichEdit.DocumentFormat.OpenXml);

                    if (server.Document.IsDocumentProtected)
                        server.Document.Unprotect();

                    // Clear all range permissions
                    RangePermissionCollection perms =
                        server.Document.BeginUpdateRangePermissions();
                    perms.Clear();
                    server.Document.EndUpdateRangePermissions(perms);

                    server.SaveDocument(outputPath, DevExpress.XtraRichEdit.DocumentFormat.OpenXml);
                }
            }
            catch (Exception ex)
            {
                // log ex
            }

            return new EmptyResult();
        }

        // ── Core method: replace placeholders + protect ───────────────────────────
        private void BuildProtectedWorkCopy(string sourcePath, string workFilePath)
        {
            using (var server = new RichEditDocumentServer())
            {
                server.LoadDocument(sourcePath, DevExpress.XtraRichEdit.DocumentFormat.OpenXml);
                Document doc = server.Document;

                // Ensure no leftover protection
                if (doc.IsDocumentProtected)
                    doc.Unprotect();

                // ── Step 1: Your exact values ─────────────────────────────────────
                string title = "Protocol Title";
                string productName = "Spec-Add Extra Specification";
                string protocolNo = "MV/MVP/122025/25/20251211/79-00";
                string methodFor = "Product";
                string test = "Content Uniformity by HPLC";
                string methodRef = "MDR-23-0002-01";
                string compendium = "JP";
                string revisionNo = "00";
                string effectiveDate = "";

                // ── Step 2: Replace in headers & footers (your exact code) ────────
                foreach (Section section in doc.Sections)
                {
                    SubDocument header = section.BeginUpdateHeader(HeaderFooterType.Primary);
                    header.ReplaceAll("{{Title}}", title, SearchOptions.None);
                    header.ReplaceAll("{{ProductName}}", productName, SearchOptions.None);
                    header.ReplaceAll("{{ProtocolNo}}", protocolNo, SearchOptions.None);
                    header.ReplaceAll("{{MethodFor}}", methodFor, SearchOptions.None);
                    header.ReplaceAll("{{Test}}", test, SearchOptions.None);
                    header.ReplaceAll("{{MethodRef}}", methodRef, SearchOptions.None);
                    header.ReplaceAll("{{Compendium}}", compendium, SearchOptions.None);
                    header.ReplaceAll("{{Date}}", effectiveDate, SearchOptions.None);
                    header.ReplaceAll("{{RevisionNo}}", revisionNo, SearchOptions.None);
                    section.EndUpdateHeader(header);
                }

                // ── Step 3: Replace static placeholders in body ───────────────────
                doc.ReplaceAll("{{Title}}", title, SearchOptions.None);
                doc.ReplaceAll("{{ProductName}}", productName, SearchOptions.None);
                doc.ReplaceAll("{{ProtocolNo}}", protocolNo, SearchOptions.None);
                doc.ReplaceAll("{{MethodFor}}", methodFor, SearchOptions.None);
                doc.ReplaceAll("{{Test}}", test, SearchOptions.None);
                doc.ReplaceAll("{{MethodRef}}", methodRef, SearchOptions.None);
                doc.ReplaceAll("{{Compendium}}", compendium, SearchOptions.None);
                doc.ReplaceAll("{{Date}}", effectiveDate, SearchOptions.None);
                doc.ReplaceAll("{{RevisionNo}}", revisionNo, SearchOptions.None);

                // ── Step 4: Find all {{anything-Editable}} using Regex overload ───────────
                var editableRanges = new List<DocumentRange>();

                // Pass a Regex object directly — no SearchOptions needed
                Regex editablePattern = new Regex(@"\{\{[^}]+-Editable\}\}");

                while (true)
                {
                    // Use FindAll(Regex) overload — this is the correct DevExpress API
                    DocumentRange[] found = doc.FindAll(editablePattern);

                    if (found == null || found.Length == 0)
                        break;

                    DocumentRange match = found[0];

                    // ── KEY FIX: Get the PARAGRAPH that contains this placeholder ────────
                    // Grant permission on the whole paragraph, not just 1 character
                    // This way the user has the full paragraph to type in
                    Paragraph containingParagraph = doc.Paragraphs.Get(match.Start);
                    DocumentRange editableRange = containingParagraph.Range;

                    // Delete the placeholder text — paragraph itself remains
                    doc.Delete(match);

                    // Store the paragraph range as editable
                    editableRanges.Add(editableRange);
                }

                // ── Step 5: Apply range permissions ──────────────────────────────
                RangePermissionCollection permissions = doc.BeginUpdateRangePermissions();
                permissions.Clear();

                foreach (DocumentRange range in editableRanges)
                {
                    RangePermission rp = permissions.CreateRangePermission(range);
                    rp.Group = "Everyone";
                }

                doc.EndUpdateRangePermissions(permissions);

                // ── Step 6: Protect document ──────────────────────────────────────
                doc.Protect("", DocumentProtectionType.ReadOnly);

                Directory.CreateDirectory(Path.GetDirectoryName(workFilePath));
                server.SaveDocument(workFilePath, DevExpress.XtraRichEdit.DocumentFormat.OpenXml);
            }
        }

        private void CreateFromTemplate(string outputFilePath)
        {
            string templatePath = Server.MapPath("~/Content/Templates/ProtocolOnlyHeader.docx");
            System.IO.File.Copy(templatePath, outputFilePath, overwrite: true);
        }

        private string SanitizeFileName(string name)
        {
            string safe = string.Concat(
                Path.GetFileNameWithoutExtension(name ?? "DefaultSTPProtocol")
                    .Split(Path.GetInvalidFileNameChars()));
            return string.IsNullOrWhiteSpace(safe) ? "DefaultSTPProtocol" : safe;
        }

        private void CopyWithRetry(string src, string dst, int retries = 3)
        {
            for (int i = 0; i < retries; i++)
            {
                try { System.IO.File.Copy(src, dst, true); return; }
                catch (IOException) when (i < retries - 1)
                { System.Threading.Thread.Sleep(200); }
            }
        }
    }
}