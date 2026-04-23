using DevExpress.Web.Mvc;
using DevExpress.XtraRichEdit;
using DevExpress.XtraRichEdit.API.Native;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;
using System.Web.Mvc;

namespace DevExp.Controllers
{
    public class HomeController : Controller
    {
        //public ActionResult Index()
        //{
        //    return View();
        //}

        public ActionResult About()
        {
            ViewBag.Message = "Your application description page.";

            return View();
        }

        public ActionResult Contact()
        {
            ViewBag.Message = "Your contact page.";

            return View();
        }
        // ── INDEX: Load page with a filename ─────────────────────────────────────
        // Usage: /Home/Index?fileName=MyProtocol
        public ActionResult Index(string fileName = "DefaultProtocol.docx",bool isReadonly = false)
        {
            // Sanitize
            //string safeName = string.Concat(
            //    Path.GetFileNameWithoutExtension(fileName)
            //        .Split(Path.GetInvalidFileNameChars()));

            string safeName = fileName;
            if (string.IsNullOrWhiteSpace(safeName))
                safeName = "DefaultProtocol.docx";

            string outputDir = Server.MapPath("~/Content/files");
            Directory.CreateDirectory(outputDir);
            string filePath = Path.Combine(outputDir, safeName);

            // Create from template if file doesn't exist yet
            if (!System.IO.File.Exists(filePath))
            {
                CreateFromTemplate(filePath);
            }

            // Pass filename to view so partial and save button can use it
            ViewBag.FileName = safeName;
            ViewBag.FilePath = filePath;
            ViewBag.IsReadonly = isReadonly;

            return View();
        }

        // ── PARTIAL: Called by RichEdit on every callback (load + internal ops) ──
        public ActionResult RichEditPartial(string fileName)
        {
            //string safeName = string.Concat(
            //    Path.GetFileNameWithoutExtension(fileName ?? "DefaultProtocol")
            //        .Split(Path.GetInvalidFileNameChars()));
            string safeName = fileName;
            string filePath = Server.MapPath($"~/Content/files/{safeName}");

            // Safety net — create if somehow missing
            if (!System.IO.File.Exists(filePath))
                CreateFromTemplate(filePath);
            return RichEditExtension.Open("RichEditor", filePath, DevExpress.XtraRichEdit.DocumentFormat.OpenXml);
        }

        // ── CUSTOM ACTION: Called by RichEditor.PerformCallback({fileName}) ──────
        // This is the correct DevExpress pattern for custom save via callback
        public ActionResult RichEditSave(string fileName)
        {
            //string safeName = string.Concat(
            //    Path.GetFileNameWithoutExtension(fileName ?? "DefaultProtocol.docx")
            //        .Split(Path.GetInvalidFileNameChars()));

            string safeName = fileName;

            string outputDir = Server.MapPath("~/Content/files");
            Directory.CreateDirectory(outputDir);
            string filePath = Path.Combine(outputDir, safeName);

            // SaveCopy captures the live editor state and saves to the given path
            RichEditExtension.SaveCopy("RichEditor", filePath);

            return new EmptyResult();
        }

        // ── HELPER: Create file from template with placeholders replaced ──────────
        private void CreateFromTemplate(string outputFilePath)
        {
            string templatePath = Server.MapPath("~/Content/Templates/ProtocolHeader.docx");

            using (var server = new RichEditDocumentServer())
            {
                server.LoadDocument(templatePath, DevExpress.XtraRichEdit.DocumentFormat.OpenXml);
                Document doc = server.Document;

                // Your replacement values
                string title = "Protocol Title";
                string productName = "Spec-Add Extra Specification";
                string protocolNo = "MV/MVP/122025/25/20251211/79-00";
                string methodFor = "Product";
                string test = "Content Uniformity by HPLC";
                string methodRef = "MDR-23-0002-01";
                string compendium = "JP";
                string revisionNo = "00";
                string effectiveDate = "";

                // Replace in body
               // doc.ReplaceAll("{{Title}}", title, SearchOptions.None);

                // Replace in headers & footers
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

                Directory.CreateDirectory(Path.GetDirectoryName(outputFilePath));
                server.SaveDocument(outputFilePath, DevExpress.XtraRichEdit.DocumentFormat.OpenXml);
            }
        }

    }
}