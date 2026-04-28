using System;
using System.Collections.Generic;
using System.IO;
using System.Web.Mvc;
using DevExpress.Spreadsheet;
using DevExpress.Web.Mvc;
using OfficeOpenXml;
using DevExpress.Spreadsheet.Charts;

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

        public ActionResult ExcelPartial(string fileName, bool isReadonly = false)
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
                    sheet.Protection.AllowInsertHyperlinks = true;

                    package.Save();
                }
            }

            ViewBag.FilePath = path;
            ViewBag.FileName = fileName;
            ViewBag.IsReadonly = isReadonly;

            return PartialView("_ExcelSpreadSheetPartial");
        }

        [HttpPost]
        public ActionResult SaveExcelSpreadSheet()
        {
            string fileName = Request.Params["fileName"];
            string customAction = Request.Params["customAction"];
            string command = Request.Params["command"];
            string path = GetFilePath(fileName ?? "NewFile.xlsx");

            if (!string.IsNullOrEmpty(command) && string.IsNullOrEmpty(customAction))
            {
                return SpreadsheetExtension.GetCallbackResult(GetSpreadsheetSettings(fileName ?? "NewFile.xlsx"));
            }

            if (customAction == "lock" || customAction == "unlock")
            {
                return ApplyLockCallback();
            }
            if (customAction == "setChartRange")
            {
                return SetChartRangeCallback();
            }
            if (customAction == "lockCharts")
            {
                return ApplyChartLockCallback(true);
            }
            if (customAction == "unlockCharts")
            {
                return ApplyChartLockCallback(false);
            }
            SpreadsheetExtension.SaveCopy("ExcelSpreadSheet", path);

            // ── AUTO RELINK all charts to original ranges + cleanup all temp columns ──
            var tempList = Session["TempChartRange_" + fileName] as List<string>;
            var origList = Session["OriginalChartRange_" + fileName] as List<string>;

            if (tempList != null && tempList.Count > 0 &&
                origList != null && origList.Count > 0)
            {
                try
                {
                    var document = SpreadsheetExtension.GetCurrentDocument("ExcelSpreadSheet");
                    var sheet = document.Worksheets.ActiveWorksheet;
                    int totalCharts = sheet.Charts.Count;

                    for (int chartIndex = 0; chartIndex < origList.Count; chartIndex++)
                    {
                        int actualChartIndex = totalCharts - origList.Count + chartIndex;
                        if (actualChartIndex < 0 || actualChartIndex >= totalCharts) continue;

                        var chart = sheet.Charts[actualChartIndex];
                        var originalRanges = origList[chartIndex].Split(',');

                        if (chart.Series.Count > 0 && originalRanges.Length >= 2)
                        {
                            var argumentRange = sheet.Range[originalRanges[0].Trim()];
                            for (int i = 0; i < chart.Series.Count; i++)
                            {
                                var valueRangeStr = i + 1 < originalRanges.Length
                                    ? originalRanges[i + 1].Trim()
                                    : originalRanges[originalRanges.Length - 1].Trim();

                                chart.Series[i].Arguments = ChartData.FromRange(argumentRange);
                                chart.Series[i].Values = ChartData.FromRange(sheet.Range[valueRangeStr]);
                            }
                        }
                        else if (chart.Series.Count > 0 && originalRanges.Length == 1)
                        {
                            chart.Series[0].Values = ChartData.FromRange(sheet.Range[originalRanges[0].Trim()]);
                        }
                    }

                    foreach (var tempAddr in tempList)
                    {
                        try
                        {
                            sheet.Range[tempAddr].ClearContents();
                            sheet.Range[tempAddr].ClearFormats();
                        }
                        catch { }
                    }

                    sheet.Selection = sheet.Range["A1"];

                    SpreadsheetExtension.SaveCopy("ExcelSpreadSheet", path);

                    Session.Remove("TempChartRange_" + fileName);
                    Session.Remove("OriginalChartRange_" + fileName);
                }
                catch { }
            }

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
                    sheet.Protection.AllowInsertHyperlinks = true;

                    package.Save();
                }
            }

            SpreadsheetExtension.GetCallbackResult(GetSpreadsheetSettings(fileName));
            return Content("saved");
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
                    sheet.Unprotect("");

                var key = "LockedRanges_" + fileName;
                var lockedRanges = Session[key] as List<string> ?? new List<string>();

                // Support comma-separated multi-ranges from Ctrl+click
                var incomingRanges = cellRange.Split(',');

                if (action == "lock")
                {
                    foreach (var r in incomingRanges)
                    {
                        var trimmed = r.Trim();
                        if (!string.IsNullOrEmpty(trimmed) && !lockedRanges.Contains(trimmed))
                            lockedRanges.Add(trimmed);
                    }
                }
                else
                {
                    foreach (var singleRange in incomingRanges)
                    {
                        var trimmed = singleRange.Trim();
                        if (string.IsNullOrEmpty(trimmed)) continue;

                        var unlockRange = sheet.Range[trimmed];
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
                                    newLockedRanges.Add(GetRangeAddress(lRowStart, lColStart, uRowStart - 1, lColEnd));
                                if (lRowEnd > uRowEnd)
                                    newLockedRanges.Add(GetRangeAddress(uRowEnd + 1, lColStart, lRowEnd, lColEnd));
                                if (lColStart < uColStart)
                                    newLockedRanges.Add(GetRangeAddress(
                                        Math.Max(lRowStart, uRowStart), lColStart,
                                        Math.Min(lRowEnd, uRowEnd), uColStart - 1));
                                if (lColEnd > uColEnd)
                                    newLockedRanges.Add(GetRangeAddress(
                                        Math.Max(lRowStart, uRowStart), uColEnd + 1,
                                        Math.Min(lRowEnd, uRowEnd), lColEnd));
                            }
                            catch { newLockedRanges.Add(lockedRange); }
                        }

                        lockedRanges = newLockedRanges;
                    }
                }

                Session[key] = lockedRanges;

                sheet.Cells.Protection.Locked = false;
                foreach (var range in lockedRanges)
                    sheet.Range[range].Protection.Locked = true;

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
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.DeleteColumns |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.InsertHyperlinks |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.Objects);
                }

                SpreadsheetExtension.SaveCopy("ExcelSpreadSheet", path);
            }
            catch { }

            return SpreadsheetExtension.GetCallbackResult(GetSpreadsheetSettings(fileName));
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
                Action = "SaveExcelSpreadSheet",
                fileName = fileName
            };

            return settings;
        }

        private string GetRangeAddress(int rowStart, int colStart, int rowEnd, int colEnd)
        {
            return ColIndexToLetter(colStart) + (rowStart + 1) + ":" +
                   ColIndexToLetter(colEnd) + (rowEnd + 1);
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

        [HttpPost]
        public ActionResult SetChartRangeCallback()
        {
            string fileName = Request.Params["fileName"];
            string cellRange = Request.Params["cellRange"];
            string path = GetFilePath(fileName ?? "NewFile.xlsx");

            try
            {
                var document = SpreadsheetExtension.GetCurrentDocument("ExcelSpreadSheet");
                var sheet = document.Worksheets.ActiveWorksheet;

                var ranges = cellRange.Split(',');

                int lastUsedCol = 0;
                foreach (var cell in sheet.GetExistingCells())
                {
                    if (cell.ColumnIndex > lastUsedCol)
                        lastUsedCol = cell.ColumnIndex;
                }

                int tempColStart = lastUsedCol + 100;
                int tempCol = tempColStart;

                int firstRowIndex = -1;
                int lastRowIndex = -1;
                int numCols = 0;

                foreach (var r in ranges)
                {
                    var trimmed = r.Trim();
                    if (string.IsNullOrEmpty(trimmed)) continue;

                    var range = sheet.Range[trimmed];
                    int rowStart = range.TopRowIndex;
                    int rowEnd = range.BottomRowIndex;
                    int colStart = range.LeftColumnIndex;
                    int colEnd = range.RightColumnIndex;

                    if (firstRowIndex < 0) firstRowIndex = rowStart;
                    lastRowIndex = rowEnd;

                    for (int c = colStart; c <= colEnd; c++)
                    {
                        for (int row = rowStart; row <= rowEnd; row++)
                        {
                            sheet.Cells[firstRowIndex + (row - rowStart), tempCol].Value =
                                sheet.Cells[row, c].Value;
                        }
                        tempCol++;
                        numCols++;
                    }
                }

                if (firstRowIndex >= 0 && numCols > 0)
                {
                    string tempRangeAddress =
                        ColIndexToLetter(tempColStart) + (firstRowIndex + 1) + ":" +
                        ColIndexToLetter(tempColStart + numCols - 1) + (lastRowIndex + 1);

                    sheet.Selection = sheet.Range[tempRangeAddress];

                    // ── Store both temp and original range in session as LISTS ──
                    var tempList = Session["TempChartRange_" + fileName] as List<string> ?? new List<string>();
                    var origList = Session["OriginalChartRange_" + fileName] as List<string> ?? new List<string>();

                    tempList.Add(tempRangeAddress);
                    origList.Add(cellRange);

                    Session["TempChartRange_" + fileName] = tempList;
                    Session["OriginalChartRange_" + fileName] = origList;
                }
            }
            catch (Exception ex)
            {
                return Content("error: " + ex.Message);
            }

            return SpreadsheetExtension.GetCallbackResult(
                GetSpreadsheetSettings(fileName ?? "NewFile.xlsx")
            );
        }

        [HttpPost]
        public ActionResult ApplyChartLockCallback(bool lockCharts)
        {
            string fileName = Request.Params["fileName"];
            string path = GetFilePath(fileName ?? "NewFile.xlsx");

            try
            {
                var document = SpreadsheetExtension.GetCurrentDocument("ExcelSpreadSheet");
                var sheet = document.Worksheets.ActiveWorksheet;

                if (sheet.IsProtected)
                    sheet.Unprotect("");

                // ── CORRECT API: chart.Options.Protection ──
                foreach (var chart in sheet.Charts)
                {
                    chart.Options.Protection = lockCharts
                        ? DevExpress.Spreadsheet.Charts.ChartProtection.All
                        : DevExpress.Spreadsheet.Charts.ChartProtection.None;
                }

                Session["ChartsLocked_" + fileName] = lockCharts;

                var lockedRanges = Session["LockedRanges_" + fileName] as List<string>;
                bool hasLockedCells = lockedRanges != null && lockedRanges.Count > 0;

                if (lockCharts || hasLockedCells)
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
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.DeleteColumns |
                        DevExpress.Spreadsheet.WorksheetProtectionPermissions.InsertHyperlinks);
                }

                SpreadsheetExtension.SaveCopy("ExcelSpreadSheet", path);
            }
            catch (Exception ex)
            {
                return Content("error: " + ex.Message);
            }

            return SpreadsheetExtension.GetCallbackResult(
                GetSpreadsheetSettings(fileName ?? "NewFile.xlsx")
            );
        }
    }
}