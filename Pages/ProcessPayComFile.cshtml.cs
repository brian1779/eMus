using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;
using Microsoft.Extensions.Logging;
using System.ComponentModel.DataAnnotations;
using ClosedXML.Excel;
using System.IO;
using ESHApp.Models;
using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Vml;
using System.Diagnostics;
using Path = System.IO.Path;
using File = System.IO.File;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using Microsoft.AspNetCore.Http;
using System.Formats.Tar;
using System.IO.Compression;
using System.Text;

namespace ESHApp.Pages
{
    public class ProcessPayComFileModel : PageModel
    {
        // -- Bind properties to the form --
        [BindProperty]
        [Required]
        public IFormFile PaycomFile { get; set; }

        [BindProperty]
        [DataType(DataType.Date)]
        [Required]
        public DateTime PayPeriodStart { get; set; }

        [BindProperty]
        [DataType(DataType.Date)]
        [Required]
        public DateTime PayPeriodEnd { get; set; }

        [BindProperty]
        [DataType(DataType.Date)]
        [Required]
        public DateTime PayDate { get; set; }


        // -- messages to pass back to the page --
        public string ErrorMessage { get; set; }
        public string SuccessMessage { get; set; }
        public string ZipDownloadUrl { get; set; }

        private readonly string _outputFolder = "wwwroot/generated-zips";

        private readonly ILogger<ProcessPayComFileModel> _logger;
        //private async Task GenerateOutputFilesAsync(List<PaycomRecord> paycomRecords, Dictionary<string, ...> customerMap, Dictionary<string, ...> employeeMap);
        private Dictionary<string, (string SegmentCode, string Customer, string Department)>? _customerSegmentData;
        private Dictionary<string, (string ExternalId, string Title, string Name)>? _employeesTitleData;

        private DateTime cacheExpiry;

        private readonly string[] RequiredColumns = new[]
        {
            "Distribution","Employee_Code","Employee_Name","Intern_Code", "DOL_Status", "Gross_Hours(DR1)","SALARY(DR1)", "FICA(DR1)", "NY_Metro_CTM(DR1)", "401K_MATCH(DR1)"
        };

        public Dictionary<string, (string SegmentCode, string Customer, string Department)> CustomerSegmentData
        {
            get
            {
                if (_customerSegmentData == null || DateTime.UtcNow > cacheExpiry)
                {
                    _customerSegmentData = LoadCustomerSegmentData();
                    cacheExpiry = DateTime.UtcNow.AddHours(24);
                }
                return _customerSegmentData;
            }
        }

        public Dictionary<string, (string ExternalId, string Title, string Name)> EmployeesTitleData
        {
            get
            {
                if (_employeesTitleData == null || DateTime.UtcNow > cacheExpiry)
                {
                    _employeesTitleData = LoadEmployeeTitleData();
                    cacheExpiry = DateTime.UtcNow.AddHours(24);
                }
                return _employeesTitleData;
            }
        }

        public ProcessPayComFileModel(ILogger<ProcessPayComFileModel> logger)
        {
            _logger = logger;
        }

        public void OnGet()
        {
        }

        public IActionResult OnPost()
        {
            StringBuilder duplicatesMessage = null;

            _logger.LogInformation("Processing Paycom File ...");

            // basic validation
            if (!ModelState.IsValid)
            {
                ErrorMessage = "Please ensure all fields are filled out correctly.";
                return Page();
            }

            if (PaycomFile == null || PaycomFile.Length == 0)
            {
                ErrorMessage = "No Paycom file selected.";
                return Page();
            }


            if (!ValidatePaycomFile())
            {
                _logger.LogInformation("Upload file is missing required columns, not in the right format.");
                ErrorMessage = "Upload file is missing required columns.";
                return Page();
            }

            try
            {
                var (paycomRecords, duplicates) = LoadDistinctPaycomRecords();
                GenerateOutputFiles(paycomRecords);
                // load paycom records
                
                if (duplicates.Any())
                {
                    duplicatesMessage = new StringBuilder();
                    duplicatesMessage.AppendLine();
                    duplicatesMessage.AppendLine();
                    duplicatesMessage.AppendLine("Found " + duplicates.Count + " duplicates:");
                    
                    foreach (var d in duplicates)
                    {
                        duplicatesMessage.AppendLine("Row: " + d.Row + " Employee Code: " + d.EmployeeCode + " Distribution: " + d.Dist);
                    }                         
                }
            }
            catch (Exception ex)
            {
                ErrorMessage = $"Error processing file: {ex.Message}";
                return Page();
            }

            SuccessMessage = "Processing complete!";
            if (duplicatesMessage != null && duplicatesMessage.Length > 0)
            {
                SuccessMessage += duplicatesMessage.ToString();
            }

            return Page();
        }

        private bool ValidatePaycomFile()
        {
            using var stream = PaycomFile.OpenReadStream();
            using var workbook = new XLWorkbook(stream);
            var worksheet = workbook.Worksheets.First();

            // Read header row (assume first row)
            var headerRow = worksheet.Row(1);
            var columnsInFile = headerRow.CellsUsed().Select(c => c.GetString().Trim()).ToList();

            // Check if all required column exist
            foreach (var requiredCol in RequiredColumns)
            {
                if (!columnsInFile.Contains(requiredCol))
                {
                    return false;
                }
            }
            _logger.LogInformation("Paycom file validated.");
            return true;
        }

        private Dictionary<string, (string SegmentCode, string Customer, string Department)> LoadCustomerSegmentData()
        {
            var result = new Dictionary<string, (string SegmentCode, string Customer, string Department)>();
            var referenceFilePath = Path.Combine(Environment.CurrentDirectory, "Data", "Customer & Segment Code list.xlsx");
            using var workbook = new XLWorkbook(referenceFilePath);
            var worksheet = workbook.Worksheet("Segmented Department list");

            foreach (var row in worksheet.RowsUsed().Skip(1))
            {
                var segmentCode = row.Cell(1).GetString().Trim();
                var customer = row.Cell(2).GetString().Trim();
                var department = row.Cell(3).GetString().Trim();
                result[segmentCode] = (segmentCode, customer, department);
            }
            return result;
        }

        private Dictionary<string, (string ExternalId, string Title, string Name)> LoadEmployeeTitleData()
        {
            var result = new Dictionary<string, (string ExternalId, string Title, string Name)>();
            var referenceFilePath = Path.Combine(Environment.CurrentDirectory, "Data", "EmployeeTitle.xlsx");
            using var workbook = new XLWorkbook(referenceFilePath);
            var worksheet = workbook.Worksheets.First();
            foreach (var row in worksheet.RowsUsed().Skip(1))
            {
                var externalID = row.Cell(1).GetString().Trim();
                var title = row.Cell(2).GetString().Trim();
                var name = row.Cell(3).GetString().Trim();
                result[externalID] = (externalID, title, name);
            }
            return result;
        }

        private (List<PaycomRecord> Records, List<(int Row, string EmployeeCode, string Dist)> Duplicates) LoadDistinctPaycomRecords()
        {
            var recordsByKey = new Dictionary<string, PaycomRecord>(StringComparer.OrdinalIgnoreCase);
            var duplicates = new List<(int Row, string Emp, string Dist)>();

            using var stream = PaycomFile.OpenReadStream();
            using var workbook = new XLWorkbook(stream);
            var worksheet = workbook.Worksheets.First();

            // header validation
            var headerRow = worksheet.Row(1);
            for (int i = 0; i < RequiredColumns.Length; i++)
            {
                var header = headerRow.Cell(i + 1).GetString().Trim();
                if (!string.Equals(header, RequiredColumns[i], StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidDataException($"Expected column '{RequiredColumns[i]}' at position {i + 1}, but found '{header}'.");
                }
            }

            foreach (var row in worksheet.RowsUsed().Skip(1))
            {
                var distRaw = row.Cell(1).GetString();
                var employeeCode = row.Cell(2).GetString().Trim();

                string key = BuildKey(employeeCode, distRaw);

                if (recordsByKey.ContainsKey(key))
                {
                    duplicates.Add((row.RowNumber(), employeeCode, distRaw));
                    continue;
                }

                var record = new PaycomRecord
                {
                    EmployeeCode = employeeCode,
                    EmployeeName = row.Cell(3).GetString().Trim(),
                    InternCode = row.Cell(4).GetString().Trim(),
                    DOLStatus = row.Cell(5).GetString().Trim(),
                    GrossHours = row.Cell(6).GetString().Trim(),
                    Salary = row.Cell(7).GetString().Trim(),
                    FICA = row.Cell(8).GetString().Trim(),
                    NYMetroCTM = row.Cell(9).GetString().Trim(),
                    Match401K = row.Cell(10).GetString().Trim()
                };
                if (!string.IsNullOrEmpty(distRaw))
                {
                    var dist = SplitDistributionValue(row.Cell(1).GetString());
                    record.Distribution = dist;
                }

                recordsByKey.Add(key, record);
            }
            return (recordsByKey.Values.ToList(), duplicates);
        }

        private List<PaycomRecord> LoadPaycomRecords()
        {
            var records = new List<PaycomRecord>();
            using var stream = PaycomFile.OpenReadStream();
            using var workbook = new XLWorkbook(stream);
            var worksheet = workbook.Worksheets.First();

            // validate header
            var headerRow = worksheet.Row(1);

            for (int i = 0; i < RequiredColumns.Length; i++)
            {
                var header = headerRow.Cell(i + 1).GetString().Trim();
                if (!string.Equals(header, RequiredColumns[i], StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidDataException($"Expected column '{RequiredColumns[i]}' at position {i + 1}, but found '{header}'.");
                }
            }
            // read data
            foreach (var row in worksheet.RowsUsed().Skip(1))
            {
                var record = new PaycomRecord
                {                    
                    EmployeeCode = row.Cell(2).GetString().Trim(),
                    EmployeeName = row.Cell(3).GetString().Trim(),
                    InternCode = row.Cell(4).GetString().Trim(),
                    DOLStatus = row.Cell(5).GetString().Trim(),
                    GrossHours = row.Cell(6).GetString().Trim(),
                    Salary = row.Cell(7).GetString().Trim(),
                    FICA = row.Cell(8).GetString().Trim(),
                    NYMetroCTM = row.Cell(9).GetString().Trim(),
                    Match401K = row.Cell(10).GetString().Trim()
                };
                if (!string.IsNullOrEmpty(row.Cell(1).GetString()))
                {
                    var dist = SplitDistributionValue(row.Cell(1).GetString());
                    record.Distribution = dist;
                }

                records.Add(record);
            }
            return records;
        }

        private Distribution SplitDistributionValue(string distribution)
        {
            if (string.IsNullOrEmpty(distribution))
                throw new ArgumentException("Distribution can not be null or empty.", nameof(distribution));

            // Example logic: split by commas
            //var parts = distribution.Split(" - ").Select(p => p.Trim()).ToArray(); --> one way of projecting out the values
            var parts = distribution.Split(" - ", StringSplitOptions.TrimEntries); // avoiding extra allocations using ToArray()
            if (parts.Length != 5)
                throw new FormatException($"Invalid distribution format: {distribution}");
            // map to tuple
            return new Distribution(parts[0], parts[1], parts[2], parts[3], parts[4]);
        }

        private void GenerateOutputFiles(List<PaycomRecord> paycomRecords)
        {
            var outputPath = Path.Combine(Environment.CurrentDirectory, "wwwroot", "downloads");
            var resultFilesPath = Path.Combine(Environment.CurrentDirectory, "wwwroot", "resultFiles");
            var zipFileName = $"download{PayDate:MMddyy}.zip";
            var zipFilePath = Path.Combine(resultFilesPath, zipFileName);
            
            var files = new (string fileName, List<string> lines)[]
            {
                Generate401KFile(paycomRecords),
                GenerateFicaFile(paycomRecords),
                GenerateMtaFile(paycomRecords),
                GenerateSalFile(paycomRecords)
            };

            if (!Directory.Exists(outputPath))
                Directory.CreateDirectory(outputPath);
            else
            {
                foreach (string file in Directory.GetFiles(outputPath))
                {
                    System.IO.File.Delete(file);
                }
            }
            foreach (var file in files)
            {
                var fullPath = Path.Combine(outputPath, file.fileName);
                System.IO.File.WriteAllLines(fullPath, file.lines);
            }

            if (!System.IO.Directory.Exists(resultFilesPath))
                System.IO.Directory.CreateDirectory(resultFilesPath);
            else
            {
                foreach(var file in Directory.GetFiles(resultFilesPath))
                {
                    System.IO.File.Delete(file);
                }
            }

            ZipFile.CreateFromDirectory(outputPath, zipFilePath);

            if (System.IO.File.Exists(zipFilePath))
                ZipDownloadUrl = $"/resultFiles/{zipFileName}";
            else
                ZipDownloadUrl = "";

            ErrorMessage = "";
        }

        static string BuildKey(string emp, string dist) => $"{Norm(emp)}|{Norm(dist)}";

        // this function removes all spaces in between the value, and upper case to ensure there's no variance
        static string Norm(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return string.Empty;
            var trimmed = s.Trim();
            var collapsed = System.Text.RegularExpressions.Regex.Replace(trimmed, @"\s+", " ");
            return collapsed.ToUpperInvariant();
        }

        private (string FileName, List<string> DataLines) Generate401KFile(List<PaycomRecord> paycomRecords)
        {
            string datePart = PayDate.ToString("MM.dd.yy");
            var employeeTitleData = EmployeesTitleData;

            var four01kLines = new List<string> { "ExternalID,Header Memo,Memo-Line,Posting Period,Constituent/Project,Employee title,SEG,CC,GC,PC,DC,Account,Debit,Credit" };
            decimal four01KSum = 0M;
            var sb = new StringBuilder();

            foreach (var record in paycomRecords)
            {
                if (!decimal.TryParse(record.Match401K, out var matchValue))
                    throw new FormatException($"Invalid value for Match401K: '{record.Match401K}'. Please review the file.");
                                
                if (matchValue > 0)
                {
                    employeeTitleData.TryGetValue((record.EmployeeCode ?? "").TrimStart('0'), out var employeeTitle);
                    four01KSum += matchValue;

                    sb.Append("JVPR" + PayDate.ToString("MMddyyyy") + "_BSM6" + ","); // ExternalID
                    sb.Append("PR" + PayDate.ToString("MMddyy") + "401K" + ","); // Header Memo
                    sb.Append("401K" + " - " + PayPeriodStart.ToString("M/d/yy") + " to " + PayPeriodEnd.ToString("M/d/yy") + ",");  // Memo-Line                    
                    sb.Append(PayDate.ToString("MMM yyyy") + ",");  // Posting Period                    
                    sb.Append(RemoveLeadingZeros(record.EmployeeCode) + ",");    // Constituent/Project
                    sb.Append(EscapeHelper(employeeTitle.Title) + ","); // Employee title
                    sb.Append(record.Distribution?.SEG + ","); // SEG
                    sb.Append(record.Distribution?.CC + ","); // CC
                    sb.Append(record.Distribution?.GC + ","); // GC
                    sb.Append(record.Distribution?.PC + ","); // PC
                    sb.Append(record.Distribution?.DC + ","); // DC                    
                    sb.Append((string.Equals(record.Distribution?.SEG, "CHT99", StringComparison.OrdinalIgnoreCase) ? "1905" : "5156") + ","); //  Account
                    sb.Append(record.Match401K + ",");    // Debit
                    sb.Append("");    // Credit

                    four01kLines.Add(sb.ToString());
                    sb.Clear();
                }                
            }
            // add final line
            sb.Append("JVPR" + PayDate.ToString("MMddyyyy") + "_BSM6" + ","); // ExternalID
            sb.Append("PR" + PayDate.ToString("MMddyy") + "401K" + ","); // Header Memo
            sb.Append("401K - " + PayPeriodStart.ToString("M/d/yy") + " to " + PayPeriodEnd.ToString("M/d/yy") + ",");  // Memo-Line                    
            sb.Append(PayDate.ToString("MMM yyyy") + ",");  // Posting Period          
            sb.Append(','); // Constituent/Project
            sb.Append(','); // Employee title
            sb.Append(','); // SEG
            sb.Append(','); // CC
            sb.Append(','); // GC
            sb.Append(','); // PC
            sb.Append(','); // DC            
            sb.Append("5156" + ","); // Account
            sb.Append(','); // Debit           
            sb.Append(four01KSum);    // Credit            
            
            four01kLines.Add(sb.ToString());
            sb.Clear();
            
            return ("PR 401K " + datePart + " NS.csv", four01kLines);
        }

        private (string FileName, List<string> DataLines) GenerateFicaFile(List<PaycomRecord> paycomRecords)
        {
            string datePart = PayDate.ToString("MM.dd.yy");
            //var customerData = CustomerSegmentData;
            var employeeTitleData = EmployeesTitleData;

            var ficaLines = new List<string> { "ExternalID,Header Memo,Memo-Line,Posting Period,Constituent/Project,Employee title,SEG,CC,GC,PC,DC,Account,Debit,Credit" };
            decimal ficaSum = 0M;
            var sb = new StringBuilder();

            foreach (var record in paycomRecords)
            {
                if (!decimal.TryParse(record.FICA, out var ficaValue))
                    throw new FormatException($"Invalid value for FICA: '{record.FICA}'. Please review the file.");
                
                if (ficaValue > 0)
                {                    
                    employeeTitleData.TryGetValue((record.EmployeeCode ?? "").TrimStart('0'), out var employeeTitle);
                    ficaSum += ficaValue;

                    sb.Append("JVPR" + PayDate.ToString("MMddyyyy") + "_BSM5" + ",");   // ExternalID
                    sb.Append("PR" + PayDate.ToString("MMddyy") + "FICA" + ",");    // Header Memo
                    sb.Append("FICA - " + PayPeriodStart.ToString("M/d/yy") + " to " + PayPeriodEnd.ToString("M/d/yy") + ",");  // Memo-Line                    
                    sb.Append(PayDate.ToString("MMM yyyy") + ",");  // Posting Period                    
                    sb.Append(RemoveLeadingZeros(record.EmployeeCode) + ",");    // Constituent/Project
                    sb.Append(EscapeHelper(employeeTitle.Title) + ","); // Employee title
                    sb.Append(record.Distribution?.SEG + ","); // SEG
                    sb.Append(record.Distribution?.CC + ","); // CC
                    sb.Append(record.Distribution?.GC + ","); // GC
                    sb.Append(record.Distribution?.PC + ","); // PC
                    sb.Append(record.Distribution?.DC + ","); // DC
                    sb.Append((string.Equals(record.Distribution?.SEG, "CHT99", StringComparison.OrdinalIgnoreCase) ? "1905" : "5100") + ","); //  Account
                    sb.Append(record.FICA + ",");   // Debit
                    sb.Append("");   // Credit
                    
                    ficaLines.Add(sb.ToString());
                    sb.Clear();
                }                
            }
            // add final line
            sb.Append("JVPR" + PayDate.ToString("MMddyyyy") + "_BSM5" + ",");   // ExternalID
            sb.Append("PR" + PayDate.ToString("MMddyy") + "FICA" + ",");    // Header Memo
            sb.Append("FICA - " + PayPeriodStart.ToString("M/d/yy") + " to " + PayPeriodEnd.ToString("M/d/yy") + ",");  // Memo-Line                    
            sb.Append(PayDate.ToString("MMM yyyy") + ",");  // Posting Period         
            sb.Append(','); // Constituent/Project
            sb.Append(','); // Employee title
            sb.Append(','); // SEG
            sb.Append(','); // CC
            sb.Append(','); // GC
            sb.Append(','); // PC
            sb.Append(','); // DC
            sb.Append("2155" + ","); //  Account
            sb.Append(',');   // Debit
            sb.Append(ficaSum);   // Credit
            
            ficaLines.Add(sb.ToString());
            sb.Clear();

            return ("PR FICA " + datePart + " NS.csv", ficaLines);
        }

        private (string FileName, List<string> DataLines) GenerateMtaFile(List<PaycomRecord> paycomRecords)
        {
            string datePart = PayDate.ToString("MM.dd.yy");
            var employeeTitleData = EmployeesTitleData;

            var mtaLines = new List<string> { "ExternalID,Header Memo,Memo-Line,Posting Period,Constituent/Project,Employee title,SEG,CC,GC,PC,DC,Account,Debit,Credit" };
            decimal mtaSum = 0M;
            var sb = new StringBuilder();

            foreach (var record in paycomRecords)
            {
                if (!decimal.TryParse(record.NYMetroCTM, out var mtaValue))
                    throw new FormatException($"Invalid value for NYMetroCTM: '{record.NYMetroCTM}'. Please review the file.");

                if (mtaValue > 0)
                {
                    employeeTitleData.TryGetValue((record.EmployeeCode ?? "").TrimStart('0'), out var employeeTitle);
                    mtaSum += mtaValue;

                    sb.Append("JVPR" + PayDate.ToString("MMddyyyy") + "_BSM4" + ",");   // ExternalID
                    sb.Append("PR" + PayDate.ToString("MMddyy") + "MTA" + ","); // Header Memo
                    sb.Append("MTA - " + PayPeriodStart.ToString("M/d/yy") + " to " + PayPeriodEnd.ToString("M/d/yy") + ",");   // Memo-Line
                    sb.Append(PayDate.ToString("MMM yyyy") + ",");  // Posting Period
                    sb.Append(RemoveLeadingZeros(record.EmployeeCode) + ",");    // Constituent/Project
                    sb.Append(EscapeHelper(employeeTitle.Title) + ","); // Employee title
                    sb.Append(record.Distribution?.SEG + ","); // SEG
                    sb.Append(record.Distribution?.CC + ","); // CC
                    sb.Append(record.Distribution?.GC + ","); // GC
                    sb.Append(record.Distribution?.PC + ","); // PC
                    sb.Append(record.Distribution?.DC + ","); // DC                    
                    sb.Append((string.Equals(record.Distribution?.SEG, "CHT99", StringComparison.OrdinalIgnoreCase) ? "1905" : "5108") + ",");   // Account
                    sb.Append(record.NYMetroCTM + ","); // Debit
                    sb.Append("");   // Credit
                                        
                    mtaLines.Add(sb.ToString());
                    sb.Clear();
                }                
            }
            // add final line
            sb.Append("JVPR" + PayDate.ToString("MMddyyyy") + "_BSM4" + ",");   // ExternalID
            sb.Append("PR" + PayDate.ToString("MMddyy") + "MTA" + ","); // Header Memo
            sb.Append("MTA - " + PayPeriodStart.ToString("M/d/yy") + " to " + PayPeriodEnd.ToString("M/d/yy") + ",");   // Memo-Line
            sb.Append(PayDate.ToString("MMM yyyy") + ",");  // Posting Period
            sb.Append(',');    // Constituent/Project
            sb.Append(',');   // Employee title
            sb.Append(','); // SEG
            sb.Append(','); // CC
            sb.Append(','); // GC
            sb.Append(','); // PC
            sb.Append(','); // DC            
            sb.Append("2155" + ",");   // Account
            sb.Append(','); // Debit
            sb.Append(mtaSum);   // Credit
            
            mtaLines.Add(sb.ToString());
            sb.Clear();

            return ($"PR MTA " + datePart + " NS.csv", mtaLines);
        }

        private (string FileName, List<string> DataLines) GenerateSalFile(List<PaycomRecord> paycomRecords)
        {
            string datePart = PayDate.ToString("MM.dd.yy");            
            var employeeTitleData = EmployeesTitleData;

            var salLines = new List<string> { "ExternalID,Header Memo,Memo-Line,Posting Period,Constituent/Project,Employee title,SEG,CC,GC,PC,DC,Account,Debit,Credit" };                                              

            decimal salSum = 0M;
            var sb = new StringBuilder();
            string hoursText = "PEN PYMNT ";

            foreach (var record in paycomRecords)
            {
                if (!decimal.TryParse(record.Salary, out var salaryValue))
                    throw new FormatException($"Invalid value for Salary: '{record.Salary}'. Please review the file.");

                if (salaryValue > 0)
                {
                    employeeTitleData.TryGetValue((record.EmployeeCode ?? "").TrimStart('0'), out var employeeTitle);                    
                    salSum += salaryValue;

                    if (double.TryParse(record.GrossHours, out var grossHoursValue) && grossHoursValue > 0)
                        hoursText = record.GrossHours + " Hrs. ";
                    else
                        hoursText = "PEN PYMNT ";

                    sb.Append("JVPR" + PayDate.ToString("MMddyyyy") + "_BSM2" + ",");    // ExternalID
                    sb.Append("PR" + PayDate.ToString("MMddyy") + "SAL" + ",");     // Header Memo
                    sb.Append(hoursText + PayPeriodStart.ToString("M/d") + " to " + PayPeriodEnd.ToString("M/d") + ",");     // Memo-Line                    
                    sb.Append(PayDate.ToString("MMM yyyy") + ",");  // Posting Period                    
                    sb.Append(RemoveLeadingZeros(record.EmployeeCode) + ",");    // Constituent/Project
                    sb.Append(EscapeHelper(employeeTitle.Title) + ","); // Employee title
                    sb.Append(record.Distribution?.SEG + ","); // SEG
                    sb.Append(record.Distribution?.CC + ","); // CC
                    sb.Append(record.Distribution?.GC + ","); // GC
                    sb.Append(record.Distribution?.PC + ","); // PC
                    sb.Append(record.Distribution?.DC + ","); // DC     
                    sb.Append(GenerateSalAccount(record) + ",");    // Account
                    sb.Append(record.Salary + ","); // Debit
                    sb.Append(""); // Credit
                    
                    salLines.Add(sb.ToString());
                    sb.Clear();
                }
            }
            // add final line
            sb.Append("JVPR" + PayDate.ToString("MMddyyyy") + "_BSM2" + ",");    // ExternalID
            sb.Append("PR" + PayDate.ToString("MMddyy") + "SAL" + ",");     // Header Memo
            sb.Append("Salaries - " + PayPeriodStart.ToString("M/d/yy") + " to " + PayPeriodEnd.ToString("M/d/yy") + ",");     // Memo-Line            
            sb.Append(PayDate.ToString("MMM yyyy") + ",");  // Posting Period            
            sb.Append(',');    // Constituent/Project
            sb.Append(','); // Employee title
            sb.Append(','); // SEG
            sb.Append(','); // CC
            sb.Append(','); // GC
            sb.Append(','); // PC
            sb.Append(','); // DC                        
            sb.Append("2155" + ",");   // Account
            sb.Append(','); // Debit
            sb.Append(salSum); // Credit
            
            salLines.Add(sb.ToString());
            sb.Clear();

            return ("PR SAL " + datePart + " NS.csv", salLines);
        }

        private string GenerateSalAccount(PaycomRecord record)
        {            
            string accountCode = "";
            try
            {
                if (string.Equals(record.Distribution?.SEG, "CHT99", StringComparison.OrdinalIgnoreCase))
                    accountCode = "1905";
                else if (string.Equals(record.InternCode, "100", StringComparison.OrdinalIgnoreCase))
                    accountCode = "5051";
                else if (string.Equals(record.InternCode, "200", StringComparison.OrdinalIgnoreCase) && (string.Equals(record.DOLStatus, "Part-Time", StringComparison.OrdinalIgnoreCase) || string.Equals(record.DOLStatus, "Seasonal", StringComparison.OrdinalIgnoreCase)))
                    accountCode = "5050";
                else
                    accountCode = "5000";
            }
            catch (Exception ex)
            {
                ErrorMessage = "Error getting account #:" + ex.Message;                
            }

            return accountCode;
        }

        private string EscapeHelper(string value)
        {
            if (string.IsNullOrEmpty(value))
                return value;
            else
                return $"\"{value.Replace("\"", "\"\"")}\"";
        }
        private string? RemoveLeadingZeros(string? value)
        {
            if (value == null)
                return null;
            if (int.TryParse(value, out var result))
                return result.ToString();
            else
                return value;
        }
    }
}
