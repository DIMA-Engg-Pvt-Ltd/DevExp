using System.IO;
using System.Web.Mvc;
using DevExpress.Web.Mvc;

namespace DevExp.Controllers
{
    public class ExcelController : Controller
    {
        public ActionResult ExcelSheet(string fileName = "NewFile.xlsx", bool isReadonly = false)
        {
            string path = GetFilePath(fileName);

            if (!System.IO.File.Exists(path))
            {
                using (var package = new OfficeOpenXml.ExcelPackage())
                {
                    package.Workbook.Worksheets.Add("Sheet1");
                    package.SaveAs(new System.IO.FileInfo(path));
                }
            }

            ViewBag.FilePath = path;
            ViewBag.FileName = fileName;
            ViewBag.IsReadonly = isReadonly;
            return View();
        }

        public ActionResult ExcelPartial(string fileName)
        {
            ViewBag.FilePath = GetFilePath(fileName);
            ViewBag.FileName = fileName;

            return PartialView("_ExcelSpreadSheetPartial");
        }

        [HttpPost]
        public ActionResult SaveExcelSpreadSheet()
        {
            string fileName = Request.Params["fileName"];
            string path = GetFilePath(fileName);

            SpreadsheetExtension.SaveCopy("ExcelSpreadSheet", path);

            SpreadsheetExtension.GetCallbackResult(GetSpreadsheetSettings(fileName));

            return Content("saved");

        }

        private string GetFilePath(string fileName)
        {
            string folder = Server.MapPath("~/App_Data/ExcelFiles/");

            if (!Directory.Exists(folder))
                Directory.CreateDirectory(folder);

            return Path.Combine(folder, fileName);
        }

        private SpreadsheetSettings GetSpreadsheetSettings(string fileName)
        {
            var settings = new SpreadsheetSettings();
            settings.Name = "ExcelSpreadSheet";
            settings.Width = System.Web.UI.WebControls.Unit.Percentage(100);
            settings.Height = 800;
            settings.WorkDirectory = Server.MapPath("~/App_Data");

            settings.CallbackRouteValues = new
            {
                Controller = "Excel",
                Action = "ExcelPartial",
                fileName = fileName
            };

            settings.CustomActionRouteValues = new
            {
                Controller = "Excel",
                Action = "SaveExcelSpreadSheet"
            };

            return settings;
        }
    }
}