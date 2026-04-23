using System;
using System.Collections.Generic;
using System.IO;
using System.Web.Mvc;
using DevExpress.Web.Mvc;
using OfficeOpenXml;

namespace DevExp.Controllers
{
    public class ExcelController : Controller
    {
        public ActionResult ExcelSheet(string fileName = "NewFile.xlsx", bool isReadonly = false)
        {
            string path = GetFilePath(fileName);

            if (!System.IO.File.Exists(path))
            {
                using (var package = new ExcelPackage())
                {
                    package.Workbook.Worksheets.Add("Sheet1");
                    package.SaveAs(new FileInfo(path));
                }
            }

            ViewBag.FilePath = path;
            ViewBag.FileName = fileName;
            ViewBag.IsReadonly = isReadonly;

            return View();
        }

        public ActionResult ExcelPartial(string fileName)
        {
            string path = GetFilePath(fileName);

            var lockedRanges = Session["LockedRanges_" + fileName] as List<string>;
            if (lockedRanges != null && lockedRanges.Count > 0)
            {
                using (var package = new ExcelPackage(new FileInfo(path)))
                {
                    var sheet = package.Workbook.Worksheets[1];

                    sheet.Protection.IsProtected = false;
                    sheet.Cells[1, 1, 1048576, 16384].Style.Locked = false;

                    foreach (var range in lockedRanges)
                        sheet.Cells[range].Style.Locked = true;

                    sheet.Protection.IsProtected = true;
                    sheet.Protection.AllowSelectLockedCells = true;
                    sheet.Protection.AllowSelectUnlockedCells = true;
                    sheet.Protection.AllowSort = true;
                    sheet.Protection.AllowAutoFilter = true;
                    sheet.Protection.AllowFormatCells = true;
                    sheet.Protection.AllowFormatColumns = true;
                    sheet.Protection.AllowFormatRows = true;
                    sheet.Protection.AllowInsertRows = true;
                    sheet.Protection.AllowInsertColumns = true;
                    sheet.Protection.AllowDeleteRows = true;
                    sheet.Protection.AllowDeleteColumns = true;
                    sheet.Protection.AllowEditObject = true;
                    sheet.Protection.AllowEditScenarios = true;

                    package.Save();
                }
            }

            ViewBag.FilePath = path;
            ViewBag.FileName = fileName;
            ViewBag.IsReadonly = false;

            return PartialView("_ExcelSpreadSheetPartial");
        }

        [HttpPost]
        public ActionResult SaveExcelSpreadSheet()
        {
            string fileName = Request.Params["fileName"];
            string customAction = Request.Params["customAction"];
            string path = GetFilePath(fileName);

            if (customAction == "lock" || customAction == "unlock")
            {
                return ApplyLockCallback();
            }

            SpreadsheetExtension.SaveCopy("ExcelSpreadSheet", path);

            var lockedRanges = Session["LockedRanges_" + fileName] as List<string>;
            if (lockedRanges != null && lockedRanges.Count > 0)
            {
                using (var package = new ExcelPackage(new FileInfo(path)))
                {
                    var sheet = package.Workbook.Worksheets[1];
                    sheet.Protection.IsProtected = false;
                    sheet.Cells[1, 1, 1048576, 16384].Style.Locked = false;

                    foreach (var range in lockedRanges)
                        sheet.Cells[range].Style.Locked = true;

                    sheet.Protection.IsProtected = true;
                    sheet.Protection.AllowSelectLockedCells = true;
                    sheet.Protection.AllowSelectUnlockedCells = true;
                    sheet.Protection.AllowSort = true;
                    sheet.Protection.AllowAutoFilter = true;
                    sheet.Protection.AllowFormatCells = true;
                    sheet.Protection.AllowFormatColumns = true;
                    sheet.Protection.AllowFormatRows = true;
                    sheet.Protection.AllowInsertRows = true;
                    sheet.Protection.AllowInsertColumns = true;
                    sheet.Protection.AllowDeleteRows = true;
                    sheet.Protection.AllowDeleteColumns = true;
                    sheet.Protection.AllowEditObject = true;
                    sheet.Protection.AllowEditScenarios = true;

                    package.Save();
                }
            }

            SpreadsheetExtension.GetCallbackResult(GetSpreadsheetSettings(fileName));
            return Content("saved");
        }

        [HttpPost]
        public ActionResult LockCells(string fileName, string cellRange)
        {
            try
            {
                string path = GetFilePath(fileName);
                string tempPath = path + ".tmp";

                SpreadsheetExtension.SaveCopy("ExcelSpreadSheet", tempPath);

                bool tempHasData = false;
                using (var pkg = new ExcelPackage(new FileInfo(tempPath)))
                {
                    tempHasData = pkg.Workbook.Worksheets[1].Dimension != null;
                }

                string sourceFile = tempHasData ? tempPath : path;

                using (var package = new ExcelPackage(new FileInfo(sourceFile)))
                {
                    var sheet = package.Workbook.Worksheets[1];

                    sheet.Protection.IsProtected = false;
                    sheet.Cells[1, 1, 1048576, 16384].Style.Locked = false;
                    sheet.Cells[cellRange].Style.Locked = true;

                    sheet.Protection.IsProtected = true;
                    sheet.Protection.AllowSelectLockedCells = true;
                    sheet.Protection.AllowSelectUnlockedCells = true;
                    sheet.Protection.AllowSort = true;
                    sheet.Protection.AllowAutoFilter = true;
                    sheet.Protection.AllowFormatCells = true;
                    sheet.Protection.AllowFormatColumns = true;
                    sheet.Protection.AllowFormatRows = true;
                    sheet.Protection.AllowInsertRows = true;
                    sheet.Protection.AllowInsertColumns = true;
                    sheet.Protection.AllowDeleteRows = true;
                    sheet.Protection.AllowDeleteColumns = true;
                    sheet.Protection.AllowEditObject = true;
                    sheet.Protection.AllowEditScenarios = true;

                    package.SaveAs(new FileInfo(path));
                }

                if (System.IO.File.Exists(tempPath))
                {
                    System.IO.File.Delete(tempPath);
                }

                var key = "LockedRanges_" + fileName;
                var lockedRanges = Session[key] as List<string> ?? new List<string>();
                if (!lockedRanges.Contains(cellRange))
                {
                    lockedRanges.Add(cellRange);
                }
                    
                Session[key] = lockedRanges;
                return Json(new { success = true });
            }
            catch (Exception ex)
            {
                return Json(new { success = false, message = ex.Message });
            }
        }

        [HttpPost]
        public ActionResult UnlockCells(string fileName, string cellRange)
        {
            try
            {
                string path = GetFilePath(fileName);
                string tempPath = path + ".tmp";

                SpreadsheetExtension.SaveCopy("ExcelSpreadSheet", tempPath);

                bool tempHasData = false;
                using (var pkg = new ExcelPackage(new FileInfo(tempPath)))
                {
                    tempHasData = pkg.Workbook.Worksheets[1].Dimension != null;
                }

                string sourceFile = tempHasData ? tempPath : path;

                using (var package = new ExcelPackage(new FileInfo(sourceFile)))
                {
                    var sheet = package.Workbook.Worksheets[1];
                    sheet.Protection.IsProtected = false;
                    sheet.Cells[1, 1, 1048576, 16384].Style.Locked = false;
                    sheet.Cells[cellRange].Style.Locked = false;
                    package.SaveAs(new FileInfo(path));
                }

                if (System.IO.File.Exists(tempPath))
                {
                    System.IO.File.Delete(tempPath);
                }
                    
                var key = "LockedRanges_" + fileName;
                var lockedRanges = Session[key] as List<string>;
                if (lockedRanges != null)
                {
                    lockedRanges.Remove(cellRange);
                    Session[key] = lockedRanges;
                }

                return Json(new { success = true });
            }
            catch (Exception ex)
            {
                return Json(new { success = false, message = ex.Message });
            }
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
            settings.WorkDirectory = Server.MapPath("~/App_Data/ExcelFiles/");
            settings.ShowFormulaBar = true;

            settings.CallbackRouteValues = new
            {
                Controller = "Excel",
                Action = "ExcelPartial",
                fileName = fileName
            };

            settings.CustomActionRouteValues = new
            {
                Controller = "Excel",
                Action = "ApplyLockCallback"
            };

            return settings;
        }

        [HttpPost]
        public ActionResult ApplyLockCallback()
        {
            string fileName = Request.Params["fileName"];
            string cellRange = Request.Params["cellRange"];
            string action = Request.Params["lockAction"];
            string path = GetFilePath(fileName);

            try
            {
                var document = SpreadsheetExtension.GetCurrentDocument("ExcelSpreadSheet");
                var sheet = document.Worksheets.ActiveWorksheet;

                if (sheet.IsProtected)
                {
                    sheet.Unprotect("");
                }
                    
                var key = "LockedRanges_" + fileName;
                var lockedRanges = Session[key] as List<string> ?? new List<string>();

                if (action == "lock")
                {
                    if (!lockedRanges.Contains(cellRange))
                    {
                        lockedRanges.Add(cellRange);
                    }
                }
                else
                {
                    var unlockRange = sheet.Range[cellRange];
                    int uRowStart = unlockRange.TopRowIndex;
                    int uRowEnd = unlockRange.BottomRowIndex;
                    int uColStart = unlockRange.LeftColumnIndex;
                    int uColEnd = unlockRange.RightColumnIndex;

                    var newLockedRanges = new List<string>();

                    foreach (var lockedRange in lockedRanges)
                    {
                        try
                        {
                            var lr = sheet.Range[lockedRange];
                            int lRowStart = lr.TopRowIndex;
                            int lRowEnd = lr.BottomRowIndex;
                            int lColStart = lr.LeftColumnIndex;
                            int lColEnd = lr.RightColumnIndex;

                            bool rowOverlap = uRowStart <= lRowEnd && uRowEnd >= lRowStart;
                            bool colOverlap = uColStart <= lColEnd && uColEnd >= lColStart;

                            if (!(rowOverlap && colOverlap))
                            {
                                newLockedRanges.Add(lockedRange);
                                continue;
                            }

                            if (lRowStart < uRowStart)
                            {
                                newLockedRanges.Add(GetRangeAddress(lRowStart, lColStart, uRowStart - 1, lColEnd));
                            }

                            if (lRowEnd > uRowEnd)
                            {
                                newLockedRanges.Add(GetRangeAddress(uRowEnd + 1, lColStart, lRowEnd, lColEnd));
                            }

                            if (lColStart < uColStart)
                            {
                                newLockedRanges.Add(GetRangeAddress(
                                        Math.Max(lRowStart, uRowStart),
                                        lColStart,
                                        Math.Min(lRowEnd, uRowEnd),
                                        uColStart - 1));
                            }
                                
                            if (lColEnd > uColEnd)
                            {
                                newLockedRanges.Add(GetRangeAddress(
                                       Math.Max(lRowStart, uRowStart),
                                       uColEnd + 1,
                                       Math.Min(lRowEnd, uRowEnd),
                                       lColEnd));
                            }
                               
                        }
                        catch
                        {
                            newLockedRanges.Add(lockedRange);
                        }
                    }

                    lockedRanges = newLockedRanges;
                }

                Session[key] = lockedRanges;
                sheet.Cells.Protection.Locked = false;
                foreach (var range in lockedRanges)
                {
                    sheet.Range[range].Protection.Locked = true;
                }
                if (lockedRanges.Count > 0)
                {
                    sheet.Protect("",
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.SelectLockedCells |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.SelectUnlockedCells |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.Sort |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.AutoFilters |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.FormatCells |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.FormatColumns |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.FormatRows |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.InsertRows |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.InsertColumns |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.DeleteRows |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.DeleteColumns);
                }

                SpreadsheetExtension.SaveCopy("ExcelSpreadSheet", path);
            }
            catch { }

            return SpreadsheetExtension.GetCallbackResult(GetSpreadsheetSettings(fileName));
        }

        private string GetRangeAddress(int rowStart, int colStart, int rowEnd, int colEnd)
        {
            return ColIndexToLetter(colStart) + (rowStart + 1) + ":" + ColIndexToLetter(colEnd) + (rowEnd + 1);
        }

        private string ColIndexToLetter(int col)
        {
            string letter = "";
            int colNum = col + 1;
            while (colNum > 0)
            {
                int mod = (colNum - 1) % 26;
                letter = Convert.ToChar(65 + mod) + letter;
                colNum = (colNum - mod - 1) / 26;
            }
            return letter;
        }
    }
}