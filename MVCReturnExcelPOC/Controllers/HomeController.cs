using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.IO;
using System.Linq;
using System.Web;
using System.Web.Mvc;
using Newtonsoft.Json;
using MVCReturnExcelPOC.Models;

namespace MVCReturnExcelPOC.Controllers
{
    // HomeController with CSV upload functionality
    public class HomeController : Controller
    {
        // Static dictionary to store error files temporarily (in production, use proper storage)
        private static Dictionary<string, byte[]> _errorFiles = new Dictionary<string, byte[]>();
        
        // Static collections to store CSV data in memory (simulating database storage)
        private static List<DataFeeBandsDto> _dataFeeBandsStorage = new List<DataFeeBandsDto>();
        private static List<InvoicesDto> _invoicesStorage = new List<InvoicesDto>();
        private static int _dataFeeBandsIdCounter = 1;
        private static int _invoicesIdCounter = 1;

        public ActionResult Index()
        {
            return View();
        }

        [HttpPost]
        [ValidateAntiForgeryToken]
        public ActionResult DownloadTemplate()
        {
            using (var workbook = new XLWorkbook())
            {
                var worksheet = workbook.Worksheets.Add("Sample Sheet");
                
                // Create header row
                worksheet.Cell("A1").Value = "Name";
                worksheet.Cell("B1").Value = "Email";
                worksheet.Cell("C1").Value = "Age";
                worksheet.Cell("D1").Value = "Department";
                
                // Add sample data
                worksheet.Cell("A2").Value = "John Doe";
                worksheet.Cell("B2").Value = "john.doe@example.com";
                worksheet.Cell("C2").Value = 25;
                worksheet.Cell("D2").Value = "IT";
                
                worksheet.Cell("A3").Value = "Jane Smith";
                worksheet.Cell("B3").Value = "jane.smith@example.com";
                worksheet.Cell("C3").Value = 30;
                worksheet.Cell("D3").Value = "HR";
                
                // Style the header row
                var headerRange = worksheet.Range("A1:D1");
                headerRange.Style.Font.Bold = true;
                headerRange.Style.Fill.BackgroundColor = XLColor.LightBlue;
                
                using (var stream = new MemoryStream())
                {
                    workbook.SaveAs(stream);
                    stream.Position = 0;
                    
                    return File(stream.ToArray(), 
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", 
                        "EmployeeTemplate.xlsx");
                }
            }
        }

        [HttpPost]
        [ValidateAntiForgeryToken]
        public ActionResult UploadExcel()
        {
            var result = new ExcelUploadResult
            {
                Success = false,
                ValidData = new List<ExcelDataModel>(),
                InvalidData = new List<ExcelDataModel>()
            };

            try
            {
                if (Request.Files.Count == 0)
                {
                    result.Message = "No file uploaded.";
                    return Json(result);
                }

                var file = Request.Files[0];
                if (file == null || file.ContentLength == 0)
                {
                    result.Message = "File is empty.";
                    return Json(result);
                }

                if (!file.FileName.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                {
                    result.Message = "Please upload an Excel file (.xlsx).";
                    return Json(result);
                }

                using (var stream = file.InputStream)
                using (var workbook = new XLWorkbook(stream))
                {
                    var worksheet = workbook.Worksheets.First();
                    var rows = worksheet.RowsUsed().Skip(1); // Skip header row

                    int rowNumber = 2; // Start from row 2 (after header)
                    foreach (var row in rows)
                    {
                        var data = new ExcelDataModel
                        {
                            RowNumber = rowNumber,
                            Name = row.Cell(1).Value.ToString(),
                            Email = row.Cell(2).Value.ToString(),
                            Age = row.Cell(3).Value.IsNumber ? (int?)row.Cell(3).Value : null,
                            Department = row.Cell(4).Value.ToString()
                        };

                        var validationResults = ValidateExcelData(data);
                        if (validationResults.Any())
                        {
                            data.ValidationError = string.Join("; ", validationResults);
                            result.InvalidData.Add(data);
                        }
                        else
                        {
                            result.ValidData.Add(data);
                        }

                        rowNumber++;
                    }
                }

                result.Success = true;
                result.Message = $"Processed {result.ValidData.Count} valid records and {result.InvalidData.Count} invalid records.";

                // If there are validation errors, create error Excel file
                if (result.InvalidData.Any())
                {
                    var errorFileName = $"ValidationErrors_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx";
                    var errorFileBytes = CreateErrorExcelFile(result.InvalidData);
                    
                    // Store the error file temporarily
                    var fileKey = Guid.NewGuid().ToString();
                    _errorFiles[fileKey] = errorFileBytes;
                    
                    result.ErrorFileUrl = Url.Action("DownloadErrorFile", "Home", new { fileKey = fileKey });
                    result.ErrorFileName = errorFileName;
                    result.HasErrors = true;
                }
                else
                {
                    result.HasErrors = false;
                }
            }
            catch (Exception ex)
            {
                result.Message = $"Error processing file: {ex.Message}";
            }

            return Json(result);
        }

        public ActionResult DownloadErrorFile(string fileKey)
        {
            if (string.IsNullOrEmpty(fileKey) || !_errorFiles.ContainsKey(fileKey))
            {
                return HttpNotFound("Error file not found or has expired.");
            }

            var fileBytes = _errorFiles[fileKey];
            var fileName = $"ValidationErrors_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx";

            // Remove the file from memory after download
            _errorFiles.Remove(fileKey);

            return File(fileBytes, 
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", 
                fileName);
        }

        private List<string> ValidateExcelData(ExcelDataModel data)
        {
            var errors = new List<string>();

            if (string.IsNullOrWhiteSpace(data.Name))
                errors.Add("Name is required");
            else if (data.Name.Length > 100)
                errors.Add("Name cannot exceed 100 characters");

            if (string.IsNullOrWhiteSpace(data.Email))
                errors.Add("Email is required");
            else if (!IsValidEmail(data.Email))
                errors.Add("Invalid email format");

            if (!data.Age.HasValue)
                errors.Add("Age is required");
            else if (data.Age < 18 || data.Age > 100)
                errors.Add("Age must be between 18 and 100");

            if (string.IsNullOrWhiteSpace(data.Department))
                errors.Add("Department is required");
            else if (data.Department.Length > 50)
                errors.Add("Department cannot exceed 50 characters");

            return errors;
        }

        private bool IsValidEmail(string email)
        {
            try
            {
                var addr = new System.Net.Mail.MailAddress(email);
                return addr.Address == email;
            }
            catch
            {
                return false;
            }
        }

        private byte[] CreateErrorExcelFile(List<ExcelDataModel> invalidData)
        {
            using (var workbook = new XLWorkbook())
            {
                var worksheet = workbook.Worksheets.Add("Validation Errors");
                
                // Create header row
                worksheet.Cell("A1").Value = "Row Number";
                worksheet.Cell("B1").Value = "Name";
                worksheet.Cell("C1").Value = "Email";
                worksheet.Cell("D1").Value = "Age";
                worksheet.Cell("E1").Value = "Department";
                worksheet.Cell("F1").Value = "Validation Errors";

                // Style the header row
                var headerRange = worksheet.Range("A1:F1");
                headerRange.Style.Font.Bold = true;
                headerRange.Style.Fill.BackgroundColor = XLColor.Red;

                int row = 2;
                foreach (var data in invalidData)
                {
                    worksheet.Cell($"A{row}").Value = data.RowNumber;
                    worksheet.Cell($"B{row}").Value = data.Name ?? "";
                    worksheet.Cell($"C{row}").Value = data.Email ?? "";
                    worksheet.Cell($"D{row}").Value = data.Age?.ToString() ?? "";
                    worksheet.Cell($"E{row}").Value = data.Department ?? "";
                    worksheet.Cell($"F{row}").Value = data.ValidationError ?? "";
                    
                    // Style error rows
                    var errorRange = worksheet.Range($"A{row}:F{row}");
                    errorRange.Style.Fill.BackgroundColor = XLColor.LightYellow;
                    
                    row++;
                }

                // Auto-fit columns
                worksheet.Columns().AdjustToContents();

                using (var stream = new MemoryStream())
                {
                    workbook.SaveAs(stream);
                    return stream.ToArray();
                }
            }
        }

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

        #region CSV Upload Methods

        [HttpPost]
        [ValidateAntiForgeryToken]
        public ActionResult UploadDataFeeBands()
        {
            var result = new ExcelUploadResult
            {
                Success = false,
                ValidData = new List<ExcelDataModel>(),
                InvalidData = new List<ExcelDataModel>()
            };

            try
            {
                if (Request.Files.Count == 0)
                {
                    result.Message = "No file uploaded.";
                    return Json(result);
                }

                var file = Request.Files[0];
                if (file == null || file.ContentLength == 0)
                {
                    result.Message = "File is empty.";
                    return Json(result);
                }

                if (!file.FileName.EndsWith(".csv", StringComparison.OrdinalIgnoreCase))
                {
                    result.Message = "Please upload a CSV file (.csv).";
                    return Json(result);
                }

                using (var reader = new StreamReader(file.InputStream))
                {
                    var csvContent = reader.ReadToEnd();
                    var lines = csvContent.Split('\n').Where(line => !string.IsNullOrWhiteSpace(line)).ToList();
                    
                    if (lines.Count < 2)
                    {
                        result.Message = "CSV file must contain at least a header row and one data row.";
                        return Json(result);
                    }

                    // Skip the first line (header) and process data rows
                    var dataRows = lines.Skip(1).Where(line => !string.IsNullOrWhiteSpace(line)).ToList();
                    var dataFeeBandsList = new List<DataFeeBandsDetail>();

                    foreach (var line in dataRows)
                    {
                        var columns = ParseCsvLine(line);
                        if (columns.Count >= 50) // Ensure we have enough columns
                        {
                            var dataFeeBand = new DataFeeBandsDetail
                            {
                                PortfolioId = GetColumnValue(columns, 0),
                                PortfolioName = GetColumnValue(columns, 1),
                                PortfolioShortName = GetColumnValue(columns, 2),
                                ConsType = GetColumnValue(columns, 3),
                                Status = GetColumnValue(columns, 4),
                                BillingStartDate = GetDateTimeColumnValue(columns, 5),
                                BillingEndDate = GetDateTimeColumnValue(columns, 6),
                                FeeId = GetColumnValue(columns, 7),
                                FeeCode = GetColumnValue(columns, 8),
                                Description = GetColumnValue(columns, 9),
                                FeeTypeDesc = GetColumnValue(columns, 10),
                                MinAmount = GetColumnValue(columns, 11),
                                MaxAmount = GetColumnValue(columns, 12),
                                Bands = GetColumnValue(columns, 13),
                                FeeTierId = GetColumnValue(columns, 14),
                                FromBalance = GetColumnValue(columns, 15),
                                FeePercent = GetColumnValue(columns, 16),
                                FeeTable = GetColumnValue(columns, 17),
                                InvoiceNarration = GetColumnValue(columns, 18),
                                FeeVersion = GetColumnValue(columns, 19),
                                OnceOnlyFee = GetBoolColumnValue(columns, 20),
                                ProRata = GetBoolColumnValue(columns, 21),
                                FeeType = GetColumnValue(columns, 22),
                                ChangeUser = GetColumnValue(columns, 23),
                                ChangeDate = GetColumnValue(columns, 24),
                                GstType = GetColumnValue(columns, 25),
                                DirectDebitNarration = GetColumnValue(columns, 26),
                                ExcludeOrInclude = GetColumnValue(columns, 27),
                                UseSecurityExclusions = GetBoolColumnValue(columns, 28),
                                Cash = GetBoolColumnValue(columns, 29),
                                AusShares = GetBoolColumnValue(columns, 30),
                                InternationalShares = GetBoolColumnValue(columns, 31),
                                ManagedFund = GetBoolColumnValue(columns, 32),
                                ListedProperty = GetBoolColumnValue(columns, 33),
                                DirectProperty = GetBoolColumnValue(columns, 34),
                                AustralianFI = GetBoolColumnValue(columns, 35),
                                InternationalFI = GetBoolColumnValue(columns, 36),
                                TermDeposits = GetBoolColumnValue(columns, 37),
                                BankBills = GetBoolColumnValue(columns, 38),
                                Options = GetBoolColumnValue(columns, 39),
                                Shorts = GetBoolColumnValue(columns, 40),
                                Other = GetBoolColumnValue(columns, 41),
                                Loans = GetBoolColumnValue(columns, 42),
                                TypeASXListed = GetBoolColumnValue(columns, 43),
                                TypeUnlisted = GetBoolColumnValue(columns, 44),
                                TypePersonal = GetBoolColumnValue(columns, 45),
                                TypeService = GetBoolColumnValue(columns, 46),
                                TypeOch = GetBoolColumnValue(columns, 47),
                                TypeUnknown = GetBoolColumnValue(columns, 48),
                                TypeWorldLink = GetBoolColumnValue(columns, 49),
                                ManagedFundAsAsset = GetBoolColumnValue(columns, 50),
                                DateCreated = GetDateTimeColumnValue(columns, 51),
                                CreatedBy = GetColumnValue(columns, 52),
                                IncludeTDAccrInt = GetBoolColumnValue(columns, 53),
                                IncludeBillAccrInt = GetBoolColumnValue(columns, 54),
                                FamilyGroupAggregation = GetBoolColumnValue(columns, 55),
                                OperatorServiceId = GetColumnValue(columns, 56),
                                OriginatingServiceId = GetColumnValue(columns, 57)
                            };
                            dataFeeBandsList.Add(dataFeeBand);
                        }
                    }

                    // Store in memory
                    var dataFeeBandsDto = new DataFeeBandsDto
                    {
                        Id = _dataFeeBandsIdCounter++,
                        DataFeebandsJson = JsonConvert.SerializeObject(dataFeeBandsList, Formatting.Indented)
                    };
                    _dataFeeBandsStorage.Add(dataFeeBandsDto);

                    result.Success = true;
                    result.Message = $"Successfully uploaded and stored {dataFeeBandsList.Count} DataFeeBands records. Storage ID: {dataFeeBandsDto.Id}";
                }
            }
            catch (Exception ex)
            {
                result.Message = $"Error processing DataFeeBands file: {ex.Message}";
            }

            return Json(result);
        }

        [HttpPost]
        [ValidateAntiForgeryToken]
        public ActionResult UploadInvoices()
        {
            var result = new ExcelUploadResult
            {
                Success = false,
                ValidData = new List<ExcelDataModel>(),
                InvalidData = new List<ExcelDataModel>()
            };

            try
            {
                if (Request.Files.Count == 0)
                {
                    result.Message = "No file uploaded.";
                    return Json(result);
                }

                var file = Request.Files[0];
                if (file == null || file.ContentLength == 0)
                {
                    result.Message = "File is empty.";
                    return Json(result);
                }

                if (!file.FileName.EndsWith(".csv", StringComparison.OrdinalIgnoreCase))
                {
                    result.Message = "Please upload a CSV file (.csv).";
                    return Json(result);
                }

                using (var reader = new StreamReader(file.InputStream))
                {
                    var csvContent = reader.ReadToEnd();
                    var lines = csvContent.Split('\n').Where(line => !string.IsNullOrWhiteSpace(line)).ToList();
                    
                    if (lines.Count < 2)
                    {
                        result.Message = "CSV file must contain at least a header row and one data row.";
                        return Json(result);
                    }

                    // Skip the first line (header) and process data rows
                    var dataRows = lines.Skip(1).Where(line => !string.IsNullOrWhiteSpace(line)).ToList();
                    var invoicesList = new List<InvoicesDetail>();

                    foreach (var line in dataRows)
                    {
                        var columns = ParseCsvLine(line);
                        if (columns.Count >= 18) // Ensure we have enough columns
                        {
                            var invoice = new InvoicesDetail
                            {
                                Bank = GetColumnValue(columns, 0),
                                BSB = GetColumnValue(columns, 1),
                                BankACNbr = GetColumnValue(columns, 2),
                                BankACName = GetColumnValue(columns, 3),
                                FeeDescription = GetColumnValue(columns, 4),
                                HoldingsToChargeOn = GetColumnValue(columns, 5),
                                ClassesSelected = GetColumnValue(columns, 6),
                                BalanceUsedForCalculation = GetDecimalColumnValue(columns, 7),
                                InvoiceAmount = GetDecimalColumnValue(columns, 8),
                                GST = GetDecimalColumnValue(columns, 9),
                                TotalAmount = GetDecimalColumnValue(columns, 10),
                                PaymentMethod = GetColumnValue(columns, 11),
                                Adviser = GetColumnValue(columns, 12),
                                Team = GetColumnValue(columns, 13),
                                InvoiceNbr = GetColumnValue(columns, 14),
                                PortfolioCode = GetColumnValue(columns, 15),
                                PortfolioName = GetColumnValue(columns, 16),
                                InvoiceDate = GetDateTimeColumnValue(columns, 17)
                            };
                            invoicesList.Add(invoice);
                        }
                    }

                    // Store in memory
                    var invoicesDto = new InvoicesDto
                    {
                        Id = _invoicesIdCounter++,
                        InvoicesJson = JsonConvert.SerializeObject(invoicesList, Formatting.Indented)
                    };
                    _invoicesStorage.Add(invoicesDto);

                    result.Success = true;
                    result.Message = $"Successfully uploaded and stored {invoicesList.Count} Invoices records. Storage ID: {invoicesDto.Id}";
                }
            }
            catch (Exception ex)
            {
                result.Message = $"Error processing Invoices file: {ex.Message}";
            }

            return Json(result);
        }

        #endregion

        #region Deserialization and Print Methods

        public ActionResult GetDataFeeBandsFromStorage(int? id = null)
        {
            try
            {
                if (id.HasValue)
                {
                    var specificRecord = _dataFeeBandsStorage.FirstOrDefault(x => x.Id == id.Value);
                    if (specificRecord == null)
                    {
                        return Json(new { Success = false, Message = $"DataFeeBands record with ID {id} not found." }, JsonRequestBehavior.AllowGet);
                    }

                    var deserializedData = JsonConvert.DeserializeObject<List<DataFeeBandsDetail>>(specificRecord.DataFeebandsJson);
                    return Json(new { 
                        Success = true, 
                        Message = $"Retrieved DataFeeBands record ID: {id}",
                        Data = deserializedData,
                        JsonData = specificRecord.DataFeebandsJson
                    }, JsonRequestBehavior.AllowGet);
                }
                else
                {
                    var dataFeeBands = _dataFeeBandsStorage.Select(x => JsonConvert.DeserializeObject<List<DataFeeBandsDetail>>(x.DataFeebandsJson)).ToList();

                    var allRecords = _dataFeeBandsStorage.Select(x => new
                    {
                        Id = x.Id,
                        RecordCount = JsonConvert.DeserializeObject<List<DataFeeBandsDetail>>(x.DataFeebandsJson).Count,
                        JsonData = x.DataFeebandsJson
                    }).ToList();

                    return Json(new { 
                        Success = true, 
                        Message = $"Retrieved {_dataFeeBandsStorage.Count} DataFeeBands storage records",
                        Records = allRecords
                    }, JsonRequestBehavior.AllowGet);
                }
            }
            catch (Exception ex)
            {
                return Json(new { Success = false, Message = $"Error retrieving DataFeeBands: {ex.Message}" }, JsonRequestBehavior.AllowGet);
            }
        }

        public ActionResult GetInvoicesFromStorage(int? id = null)
        {
            try
            {
                if (id.HasValue)
                {
                    var specificRecord = _invoicesStorage.FirstOrDefault(x => x.Id == id.Value);
                    if (specificRecord == null)
                    {
                        return Json(new { Success = false, Message = $"Invoices record with ID {id} not found." }, JsonRequestBehavior.AllowGet);
                    }

                    var deserializedData = JsonConvert.DeserializeObject<List<InvoicesDetail>>(specificRecord.InvoicesJson);
                    return Json(new { 
                        Success = true, 
                        Message = $"Retrieved Invoices record ID: {id}",
                        Data = deserializedData,
                        JsonData = specificRecord.InvoicesJson
                    }, JsonRequestBehavior.AllowGet);
                }
                else
                {
                    var invoices = _invoicesStorage.Select(x => JsonConvert.DeserializeObject<List<InvoicesDetail>>(x.InvoicesJson)).ToList();

                    var allRecords = _invoicesStorage.Select(x => new
                    {
                        Id = x.Id,
                        RecordCount = JsonConvert.DeserializeObject<List<InvoicesDetail>>(x.InvoicesJson).Count,
                        JsonData = x.InvoicesJson
                    }).ToList();

                    return Json(new { 
                        Success = true, 
                        Message = $"Retrieved {_invoicesStorage.Count} Invoices storage records",
                        Records = allRecords
                    }, JsonRequestBehavior.AllowGet);
                }
            }
            catch (Exception ex)
            {
                return Json(new { Success = false, Message = $"Error retrieving Invoices: {ex.Message}" }, JsonRequestBehavior.AllowGet);
            }
        }

        #endregion

        #region Helper Methods

        private List<string> ParseCsvLine(string line)
        {
            var result = new List<string>();
            var current = "";
            var inQuotes = false;

            for (int i = 0; i < line.Length; i++)
            {
                var c = line[i];
                if (c == '"')
                {
                    inQuotes = !inQuotes;
                }
                else if (c == ',' && !inQuotes)
                {
                    result.Add(current.Trim());
                    current = "";
                }
                else
                {
                    current += c;
                }
            }
            result.Add(current.Trim());
            return result;
        }

        private string GetColumnValue(List<string> columns, int index)
        {
            return index < columns.Count ? columns[index] : "";
        }

        private bool GetBoolColumnValue(List<string> columns, int index)
        {
            var value = GetColumnValue(columns, index);
            return value.Equals("Y", StringComparison.OrdinalIgnoreCase);
        }

        private decimal GetDecimalColumnValue(List<string> columns, int index)
        {
            var value = GetColumnValue(columns, index);
            if (string.IsNullOrWhiteSpace(value))
                return 0m;
            
            // Remove any commas from the value
            value = value.Replace(",", "");
            
            decimal result;
            if (decimal.TryParse(value, out result))
                return result;
            
            return 0m;
        }

        private DateTime GetDateTimeColumnValue(List<string> columns, int index)
        {
            var value = GetColumnValue(columns, index);
            if (string.IsNullOrWhiteSpace(value))
                return DateTime.MinValue;
            
            DateTime result;
            
            // Try parsing the date in YYYYMMDD format first
            if (value.Length == 8 && DateTime.TryParseExact(value, "yyyyMMdd", 
                System.Globalization.CultureInfo.InvariantCulture, 
                System.Globalization.DateTimeStyles.None, out result))
            {
                return result;
            }
            
            // Try standard DateTime parsing
            if (DateTime.TryParse(value, out result))
                return result;
            
            return DateTime.MinValue;
        }

        #endregion

        #region Test Methods

        public ActionResult TestCsvFunctionality()
        {
            var result = new
            {
                Message = "CSV Upload and Deserialization Test",
                AvailableEndpoints = new
                {
                    UploadDataFeeBands = "POST /Home/UploadDataFeeBands",
                    UploadInvoices = "POST /Home/UploadInvoices",
                    GetDataFeeBands = "GET /Home/GetDataFeeBandsFromStorage?id={optional}",
                    GetInvoices = "GET /Home/GetInvoicesFromStorage?id={optional}"
                },
                CurrentStorage = new
                {
                    DataFeeBandsCount = _dataFeeBandsStorage.Count,
                    InvoicesCount = _invoicesStorage.Count,
                    DataFeeBandsIds = _dataFeeBandsStorage.Select(x => x.Id).ToList(),
                    InvoicesIds = _invoicesStorage.Select(x => x.Id).ToList()
                }
            };

            return Json(result, JsonRequestBehavior.AllowGet);
        }

        #endregion
    }
}