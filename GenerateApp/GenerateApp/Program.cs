using System.Diagnostics;
using System.Text.Json;
using GenerateApp;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace JsonToCSharpObject
{
    class Program
    {
        static void Main(string[] args)
        {
            string jsonFilePath = "C:\\Users\\karen.v.sargsyan\\Desktop\\Փոխկապ\\10-23-2026.csv";
            string sourceFile = $"C:\\Users\\karen.v.sargsyan\\Desktop\\Փոխկապ\\temp.xls";
            var jsonStrings = File.ReadAllLines(jsonFilePath);

            foreach (var element in jsonStrings)
            {
                var fixedJson = NormalizeJson(element);
                if (fixedJson.StartsWith("\"") && fixedJson.EndsWith("\""))
                {
                    fixedJson = fixedJson.Substring(1, fixedJson.Length - 2);
                }

                Console.WriteLine(fixedJson);

                using var doc = JsonDocument.Parse(fixedJson);

                var inputDataElement = doc.RootElement
                    .EnumerateArray()
                    .FirstOrDefault(x =>
                        x.ValueKind == JsonValueKind.Object &&
                        x.TryGetProperty("InputData", out var inputData) &&
                        inputData.ValueKind == JsonValueKind.Object)
                    .TryGetProperty("InputData", out var validInputData)
                    ? validInputData
                    : default;

                if (inputDataElement.ValueKind != JsonValueKind.Object)
                {
                    Console.WriteLine("InputData օբյեկտը չի գտնվել կամ null է։ Անցնում ենք հաջորդ տողին։");
                    continue;
                }
                
                var rootObjects =
                    JsonSerializer.Deserialize<Dictionary<string, List<EmployeeRaw>>>(inputDataElement.GetRawText());

                var nameProperty = doc.RootElement
                    .EnumerateArray()
                    .FirstOrDefault(x =>
                        x.ValueKind == JsonValueKind.Object &&
                        x.TryGetProperty("Name", out _));

                string excelFileName = "default";

                if (nameProperty.ValueKind != JsonValueKind.Undefined &&
                    nameProperty.TryGetProperty("Name", out var nameElement) &&
                    nameElement.ValueKind == JsonValueKind.String)
                {
                    excelFileName = nameElement.GetString();
                }
                if (string.IsNullOrEmpty(excelFileName))
                {
                    excelFileName = "default";
                }

                string basePath = $"C:\\Users\\karen.v.sargsyan\\Desktop\\Փոխկապ\\output\\{excelFileName}";
                string destinationFile = basePath + ".xls";
                int counter = 1;

                while (File.Exists(destinationFile))
                {
                    destinationFile = $"{basePath}_{counter}.xls";
                    counter++;
                }

                File.Copy(sourceFile, destinationFile);

                using (var fileStream = new FileStream(destinationFile, FileMode.Open, FileAccess.ReadWrite))
                {
                    HSSFWorkbook workbook = new HSSFWorkbook(fileStream);
                    ISheet sheet = workbook.GetSheetAt(0);

                    try
                    {
                        int i = 6;
                        var elementIndex = 0;

                        InsertEmptyRaw(ref i, ref elementIndex, rootObjects, sheet);

                        i = 6;
                        elementIndex = 0;

                        foreach (var elementRaw in rootObjects)
                        {
                            SetRawDataFamily(elementRaw, ref i, sheet);
                            if (elementIndex == 16) 
                            {
                                break;
                            }

                            elementIndex++;
                        }

                        FixedFamilyElement(sheet);

                        int bankIndex = i + 1;
                        var rootceo =
                            JsonSerializer.Deserialize<Dictionary<string, List<CeoAssociate>>>(
                                inputDataElement.GetRawText());
                        SetRawDataManager(rootceo.LastOrDefault(), ref i, sheet);
                        FixedBankElement(bankIndex, sheet);

                        Console.WriteLine();
                    }
                    catch (JsonException ex)
                    {
                        Console.WriteLine($"Ошибка десериализации JSON: {ex.Message}");
                    }
                    catch (Exception e)
                    {
                        Console.WriteLine(e.ToString());
                    }
                    using (var fsForWrite = new FileStream(destinationFile, FileMode.Open, FileAccess.Write))
                    {
                        workbook.Write(fsForWrite);
                    }
                }
            }
        }

        static string NormalizeJson(string csvJson)
        {
            var json = csvJson.Trim();

            if (json.StartsWith("\"") && json.EndsWith("\""))
                json = json[1..^1];

            return json.Replace("\"\"", "\"");
        }

        static void SetRawDataFamily(KeyValuePair<string, List<EmployeeRaw>> elementRaw, ref int i, ISheet sheet)
        {
            foreach (var employee in elementRaw.Value)
            {
                IRow row = sheet.GetRow(i);

                DateTime parsedDate;
                if (DateTime.TryParse(employee.birthdate, out parsedDate))
                {
                    row.Cells[5].SetCellValue(parsedDate.ToString("yyyy-MM-dd"));
                }
                else
                {
                    row.Cells[5].SetCellValue("");
                }

                row.Cells[2].SetCellValue(employee.fullName);
                row.Cells[3].SetCellValue(employee.document);
                row.Cells[4].SetCellValue(employee.ssn);
                row.Cells[6].SetCellValue(employee.registrationAddress);
                row.Cells[7].SetCellValue(employee.address);
                row.Cells[8].SetCellValue(employee.job);
                row.Cells[9].SetCellValue(employee.phone);
                i++;
            }
        }

        static void SetRawDataManager(KeyValuePair<string, List<CeoAssociate>> elementRaw, ref int i, ISheet sheet)
        {
            i = i + 2;
            foreach (var employee in elementRaw.Value)
            {
                IRow row = sheet.GetRow(i);

                row.Cells[0].SetCellValue(employee.title);
                row.Cells[2].SetCellValue(employee.taxCode);
                row.Cells[3].SetCellValue(employee.registry);
                row.Cells[4].SetCellValue(employee.juridicalAddress);
                row.Cells[6].SetCellValue(employee.connectionType);
                row.Cells[8].SetCellValue(employee.activityType);
                row.Cells[9].SetCellValue(employee.percentOfShare);
                i++;
            }
        }

        static void FixedBankElement(int bankIndex, ISheet sheet)
        {
            try
            {
                var region = new CellRangeAddress(bankIndex - 1, bankIndex - 1, 0, 9);
                RemoveOverlappingRegions(region, sheet);
                sheet.AddMergedRegion(region);

                for (int j = bankIndex; j < sheet.LastRowNum; j++)
                {
                    region = new CellRangeAddress(j, j, 4, 5);
                    RemoveOverlappingRegions(region, sheet);
                    sheet.AddMergedRegion(region);

                    region = new CellRangeAddress(j, j, 6, 7);
                    RemoveOverlappingRegions(region, sheet);
                    sheet.AddMergedRegion(region);
                }
            }
            catch (Exception e)
            {
                Console.WriteLine($"Error: {e.Message}");
                throw;
            }
        }

        static void FixedFamilyElement(ISheet sheet)
        {
            for (int j = 0; j < sheet.LastRowNum; j++)
            {
                try
                {
                    var region = new CellRangeAddress(j, j, 0, 1);
                    bool isRegionAlreadyMerged = sheet.MergedRegions.Any(existingRegion =>
                        existingRegion.FirstRow == region.FirstRow &&
                        existingRegion.LastRow == region.LastRow &&
                        existingRegion.FirstColumn == region.FirstColumn &&
                        existingRegion.LastColumn == region.LastColumn);

                    if (!isRegionAlreadyMerged)
                    {
                        sheet.AddMergedRegion(region);
                    }
                }
                catch (Exception e)
                {
                    continue;
                }
            }
        }


        static void RemoveOverlappingRegions(CellRangeAddress newRegion, ISheet sheet)
        {
            for (int i = sheet.MergedRegions.Count - 1; i >= 0; i--)
            {
                var existingRegion = sheet.MergedRegions[i];
                if (DoRegionsOverlap(newRegion, existingRegion))
                {
                    sheet.RemoveMergedRegion(i);
                }
            }
        }

        static bool DoRegionsOverlap(CellRangeAddress region1, CellRangeAddress region2)
        {
            return !(region1.FirstRow > region2.LastRow ||
                     region1.LastRow < region2.FirstRow ||
                     region1.FirstColumn > region2.LastColumn ||
                     region1.LastColumn < region2.FirstColumn);
        }

        static void InsertEmptyRaw(ref int i, ref int elementIndex, Dictionary<string, List<EmployeeRaw>>? rootObjects,
            ISheet sheet)
        {
            foreach (var elementRaw in rootObjects)
            {
                if (elementRaw.Value.Count > 1)
                {
                    for (int k = 0; k < elementRaw.Value.Count - 1; k++)
                    {
                        sheet.CopyRow(i, i + 1);
                        i++;
                    }
                }

                if (elementIndex == 16)
                {
                    break;
                }

                elementIndex++;

                i++;
            }
        }
    }
}