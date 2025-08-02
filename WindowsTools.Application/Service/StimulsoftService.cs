using Microsoft.AspNetCore.Hosting;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using Stimulsoft.Base;
using Stimulsoft.Report;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.Dictionary;
using TATA.Common.DTO.Reports;
using TATA.Common.Exception;
using TATA.Common.Message;
using TATA.Common.ServiceHelper.Abstraction;
using WindowsTools.Application.IService;
using WindowsTools.Application.Utilities;

namespace WindowsTools.Application.Service
{
    internal class StimulsoftService : IStimulsoftService
    {
        public StimulsoftService(IWebHostEnvironment webHostEnvironment,
                                 ISerializerService serializerService)
        {
            _webHostEnvironment = webHostEnvironment;
            _serializerService = serializerService;
        }

        private readonly string _reportName = "Report01";
        private readonly string _reportFilePath = @"Reports/";
        private readonly IWebHostEnvironment _webHostEnvironment;
        private readonly ISerializerService _serializerService;

        public byte[] ConvertStimulsoftToPdfBytes(ConvertStimulsoftToPdfBytesInputDTO model)
        {
            var report = LoadReport(model.ReportFile);

            AddBusinessObjectsToReport(report, model.BusinessObjects);

            AddVariablesToReport(report, model.Variables);

            AddPictureToReport(report, model.Pictures);

            AddFontsToReport(report);

            var result = GenerateReportPDF(report);

            return result;
        }

        public byte[] TestGetReportFile()
        {
            var apiBody = new ConvertStimulsoftToPdfBytesInputDTO();
            apiBody.ReportFile = ReadAndConvertReportFileToBytes(_reportName);
            //apiBody.Variables = new Dictionary<string, string> { { "Variable1", "Varialbe1_Value" } };
            apiBody.BusinessObjects.Add("ReportObject", _serializerService.Serialize(new { Property1 = "Property1_Value" }));
            var result = ConvertStimulsoftToPdfBytes(apiBody);
            return result;
        }

        #region Private       
        private StiReport LoadReport(byte[] reportFile)
        {
            var result = new StiReport();
            result.Load(reportFile);
            return result;
        }

        private void AddBusinessObjectsToReport(StiReport report, Dictionary<string, string> businessObjects)
        {
            if (businessObjects is null)
            {
                return;
            }

            foreach (var kv in businessObjects)
            {
                string name = kv.Key;
                string json = kv.Value;

                var token = JsonConvert.DeserializeObject<JToken>(json);
                object objToRegister;

                if (token is JArray arr)
                {
                    var list = new List<object>();
                    foreach (var item in arr)
                    {
                        var dict = item.ToObject<Dictionary<string, object>>();
                        var obj = RuntimeTypeBuilder.BuildFromJson(name + "_Item", dict);
                        list.Add(obj);
                    }

                    objToRegister = list;
                }
                else if (token is JObject obj)
                {
                    var dict = obj.ToObject<Dictionary<string, object>>();
                    objToRegister = new List<object> { RuntimeTypeBuilder.BuildFromJson(name, dict) };
                }
                else
                {
                    continue; // skip scalar
                }

                report.RegBusinessObject(name, objToRegister);
            }            
        }

        private void AddVariablesToReport(StiReport report, Dictionary<string, string> variables)
        {
            if (variables is null)
            {
                return;
            }

            foreach (var variable in variables)
            {
                report.Dictionary.Variables[variable.Key].Value = variable.Value;
            }
        }

        private void AddPictureToReport(StiReport report, Dictionary<string, byte[]> pictures)
        {
            if (pictures is null)
            {
                return;
            }

            foreach (var picture in pictures)
            {
                ((StiImage)report.GetComponentByName(picture.Key)).ImageBytes = picture.Value;
            }
        }

        private byte[] GenerateReportPDF(StiReport report)
        {
            StiOptions.Export.Pdf.AllowFontsCache = true;//important for 2020 version

            report.Render();

            using var memoryStream = new MemoryStream();
            report.ExportDocument(StiExportFormat.Pdf, memoryStream);
            memoryStream.Position = 0;
            var result = memoryStream.ToArray();
            return result;
        }

        private void AddFontsToReport(StiReport report)
        {
            var fontPathList = Directory.GetFiles(Path.Combine(_reportFilePath, "Fonts"));

            foreach (var fontPath in fontPathList)
            {
                var fontFileName = Path.GetFileName(fontPath);

                var fileContent = File.ReadAllBytes(fontPath);
                var resource = new StiResource(fontFileName, fontFileName, false, StiResourceType.FontTtf, fileContent, false);
                report.Dictionary.Resources.Add(resource);
                StiFontCollection.AddResourceFont(resource.Name, resource.Content, "ttf", resource.Alias);
                StiFontCollection.AddFontFile(fontPath);
            }
        }

        private byte[] ReadAndConvertReportFileToBytes(string reportFileName)
        {
            var fullPath = Path.Combine(_webHostEnvironment.ContentRootPath, _reportFilePath, reportFileName + ".mrt");

            if (!File.Exists(fullPath))
            {
                throw new BusinessException(Messages.FileNotFound, "گزارش");
            }

            var result = File.ReadAllBytes(fullPath);

            return result;
        }
        #endregion

    }
}
