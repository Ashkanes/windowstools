using Microsoft.Extensions.Configuration;
using Newtonsoft.Json.Linq;
using Spire.Pdf;
using Spire.Pdf.General.Find;
using System.Globalization;
using System.Reflection;
using TATA.Common.Exception;
using TATA.Common.Extension;
using TATA.Common.ServiceHelper.Implementation.ApiCaller;
using UtilityServiceBusiness.PublishingManagement.Models;
using WindowsTools.Application.IService;
using WindowsTools.Domain.DTO.Publishing;

namespace WindowsTools.Application.Service
{
    public class PublishingService : IPublishingService
    {
        private readonly IConfiguration _configuration;
        private readonly GatewayApiCallerService _gatewayApiCallerService;

        public PublishingService(IConfiguration configuration, GatewayApiCallerService gatewayApiCallerService)
        {
            _configuration = configuration;
            _gatewayApiCallerService = gatewayApiCallerService;
        }

        public async Task<string> PublishingDemo(AddPublishingDemoDTO model)
        {
            #region Define Variable
            var path = Path.Combine(Environment.CurrentDirectory + @"\Content\");
            string demoFile = string.Empty;
            var sourceFilePath = Path.Combine(path, model.PublishingFile?.FileName);
            var guid = Guid.NewGuid();
            var destinationFilePath = Path.Combine(path, guid + ".docx");
            var mainFileName = "MainFile\\MainTemplete.docx";
            var draftFileName = "MainFile\\MainTempleteDraft.docx";
            var dvancedSearchFileName = "MainFile\\MainTempleteAdvancedSearch.docx";

            var mainTempleteFilePath = Path.Combine(path, $"MainFile\\MainTemplete{(model.IsDraft ? "Draft" : "")}.docx");
            if (!string.IsNullOrEmpty(model.ContentSearch))
                mainTempleteFilePath = Path.Combine(path, dvancedSearchFileName);
            else
                mainTempleteFilePath = Path.Combine(path, (model.IsDraft ? draftFileName : mainFileName));
            #endregion

            if (model.PublishingFile.Length > 0)
            {
                using Stream fileStream = new FileStream(sourceFilePath, FileMode.Create);
                model.PublishingFile.CopyTo(fileStream);
                fileStream.Close();
                fileStream.Dispose();
            }

            var wordApp = new Microsoft.Office.Interop.Word.Application();
            try
            {
                File.Copy(mainTempleteFilePath, destinationFilePath, true);
                var sourceDoc = wordApp.Documents.Open(destinationFilePath);

                foreach (Microsoft.Office.Interop.Word.Section section in sourceDoc.Sections)
                {
                    var bookmarks = sourceDoc.Bookmarks;
                    bookmarks["SubjectDesc"].Range.Text = string.IsNullOrEmpty(model.SubjectDesc) ? "" : $"({model.SubjectDesc})";
                    bookmarks["PublishingNum"].Range.Text = model.PublishingNo.ToString().EnglishToPersian();
                    if (string.IsNullOrEmpty(model.ComplementNo.ToString()))
                    {
                        bookmarks["CompNumText"].Range.Text = ConcatDate(model.PublishingDate);

                    }
                    else
                    {
                        var compNumText = $"متمم     : {model.ComplementNo.ToString().EnglishToPersian()}";
                        bookmarks["CompNumText"].Range.Text = compNumText;
                    }
                    if (!string.IsNullOrEmpty(model.ComplementNo.ToString()))
                    {
                        bookmarks["PublishingDateText"].Range.Text = ConcatDate(model.PublishingDate);
                    }

                    bookmarks["PublishingType"].Range.Text = model.PublishingTypeTitle;
                    bookmarks["SubjectTitle"].Range.Text = model.SubjectTitle;
                    bookmarks["ReceiverGroup"].Range.Text = model.ReceiverName;
                    bookmarks["automationNum"].Range.Text = model.AutomationLetterNo.ToString().EnglishToPersian();
                    bookmarks["Sender1"].Range.Text = model.SenderName;
                    bookmarks["Sender2"].Range.Text = model.SenderName;
                    bookmarks["ManagmentUnitIdName"].Range.Text = model.ManagementUnitIdName;
                    bookmarks["Content"].Range.ImportFragment(sourceFilePath);

                    #region Add Signature
                    if (string.IsNullOrEmpty(model.ContentSearch))
                    {
                        var dicSigners = await PersonSignature(model.Signers);
                        var signatureFiles = Directory.GetFiles(Path.Combine(path, "Signature"));
                        var signature1 = string.Empty;
                        var signature2 = string.Empty;
                        if (signatureFiles.Length <= 0)
                            throw new BusinessException("اشکال در فراخوانی سرویس امضا - امکان ابلاغ انتشاریه وجود ندارد");
                        if (signatureFiles.Length == 2)
                        {
                            var result = string.Compare(signatureFiles[0], signatureFiles[1]);
                            if (result == -1)// if _signatureFiles[0] is grater than _signatureFiles[1] in the result _signatureFiles[0] should right the _signatureFiles[1]
                            {
                                signature1 = signatureFiles[1];
                                signature2 = signatureFiles[0];
                            }
                            else if (result == 1) //if _signatureFiles[1] is grater than _signatureFiles[0] in the result _signatureFiles[1] should right the _signatureFiles[0]
                            {
                                signature1 = signatureFiles[0];
                                signature2 = signatureFiles[1];
                            }
                            object oRange = bookmarks["Signature1"].Range;
                            object saveWithDocument = true;
                            object missing = Type.Missing;
                            var pic1 = sourceDoc.InlineShapes.AddPicture(signature1, ref missing, ref saveWithDocument, ref oRange);
                            pic1.Height = 100;
                            pic1.Width = 100;
                            bookmarks["SignatureInfo1"].Range.Text = dicSigners.GetValueOrDefault(Path.GetFileName(signature1));

                            object oRange1 = bookmarks["Signature2"].Range;
                            object saveWithDocument1 = true;
                            object missing1 = Type.Missing;
                            var pic2 = sourceDoc.InlineShapes.AddPicture(signature2, ref missing1, ref saveWithDocument1, ref oRange1);
                            pic2.Height = 100;
                            pic2.Width = 100;
                            bookmarks["SignatureInfo2"].Range.Text = dicSigners.GetValueOrDefault(Path.GetFileName(signature2));
                        }
                        else if (signatureFiles.Length == 1)
                        {
                            object oRange = bookmarks["Signature1"].Range;
                            object saveWithDocument = true;
                            object missing = Type.Missing;
                            var pic = sourceDoc.InlineShapes.AddPicture(signatureFiles[0], ref missing, ref saveWithDocument, ref oRange);
                            pic.Height = 100;
                            pic.Width = 100;
                        }
                    }
                    #endregion

                }


                sourceDoc.Save();
                var input = new PublishingContentSearchDTO
                {
                    FileDocument = sourceDoc,
                    WordApp = wordApp,
                    SearchKey = model.ContentSearch
                };
                demoFile = await PublishingContentSearch(input);

                if (File.Exists(destinationFilePath))
                    File.Delete(destinationFilePath);
                if (File.Exists(sourceFilePath))
                    File.Delete(sourceFilePath);
            }
            finally
            {
                wordApp.Quit();
            }

            return demoFile;
        }
        public Tuple<bool, string> PublishingLessThan10Page(PublishingAdvancedSearchDemoDTO searchDemo)
        {
            // برای عملکرد بهتر اگر بخشنامه ای ابلاغ شده باشد جستجو و نشانه گذاری رو فایل پی دی اف صورت می گرید و دیگر نیاز نیست
            // یکبار دیگر فایل انتشاریه ساخته شود تا در جستجو نمایش داده شود. به دلیل اینکه کتابخانه ای که استفاده می کنیم تا 10 صفحه
            // را اجازه جتجو می دهد و بیشتر از 10 صفحه نیاز به خریداری لایسنس می باشد. لذا اگر تعداد صفحات پی دی اف بیشتر از 10 باشد
            // فایل مجدد ساخته شده و تبدیل به پی دی اف می گردد.

            if (searchDemo.File == null) { return new Tuple<bool, string>(false, ""); }
            if (string.IsNullOrEmpty(searchDemo.SearchText)) { return new Tuple<bool, string>(true, Convert.ToBase64String(searchDemo.File)); }
            PdfDocument pdf = new();
            var guid = Guid.NewGuid();
            var filePath = Path.Combine(Environment.CurrentDirectory + $@"\Content\ExteraFiles\{guid}.pdf");
            File.WriteAllBytes(filePath, searchDemo.File);
            pdf.LoadFromFile(filePath);

            var pages = pdf.Pages;
            if (pages == null || pages.Count > 10) { return new Tuple<bool, string>(false, ""); }

            foreach (PdfPageBase page in pages)
            {
                var results = page.FindText(searchDemo.SearchText, TextFindParameter.CrossLine).Finds;
                foreach (PdfTextFind result in results)
                {
                    result.HighLight(System.Drawing.Color.Yellow);
                }
            }

            MemoryStream memoryStream = new();
            pdf.SaveToStream(memoryStream);
            return new Tuple<bool, string>(true, Convert.ToBase64String(memoryStream.ToArray()));
        }
        public Task<byte[]> ConvertWordToPdf(ConvertWordToPdfDTO input)
        {
            var wordApp = new Microsoft.Office.Interop.Word.Application();
            byte[] pdfFile = new byte[1];
            try
            {
                var outputFile = string.IsNullOrWhiteSpace(input.OutputFileName) ? input.FormFile.FileName : input.OutputFileName;
                var baseRoot = Environment.CurrentDirectory + $@"\Content\ConvertToPdfResult\";
                var fileName = Path.GetFileNameWithoutExtension(outputFile);
                var outputFilePath = Path.Combine(baseRoot, $"{Guid.NewGuid()}.pdf");
                var inputFilePath = Path.Combine(baseRoot, input.FormFile.FileName);

                using Stream fileStream = new FileStream(inputFilePath, FileMode.Create);
                input.FormFile.CopyTo(fileStream);
                fileStream.Close();
                fileStream.Dispose();

                var sourceDoc = wordApp.Documents.Open(inputFilePath);

                sourceDoc.Save();
                sourceDoc.DoNotEmbedSystemFonts = false;
                wordApp.ActiveDocument.EmbedTrueTypeFonts = true;
                wordApp.ActiveDocument.SaveSubsetFonts = true;
                wordApp.ActiveDocument.FormattingShowFont = true;
                object oMissing = Missing.Value;
                sourceDoc.ExportAsFixedFormat(outputFilePath, Microsoft.Office.Interop.Word.WdExportFormat.wdExportFormatPDF, false, Microsoft.Office.Interop.Word.WdExportOptimizeFor.wdExportOptimizeForOnScreen,
                    Microsoft.Office.Interop.Word.WdExportRange.wdExportAllDocument, 1, 1, Microsoft.Office.Interop.Word.WdExportItem.wdExportDocumentContent, false, false,
                    Microsoft.Office.Interop.Word.WdExportCreateBookmarks.wdExportCreateHeadingBookmarks, true, true, false, ref oMissing);

                sourceDoc.Close(Microsoft.Office.Interop.Word.WdSaveOptions.wdSaveChanges,
                                   Microsoft.Office.Interop.Word.WdOriginalFormat.wdOriginalDocumentFormat,
                                   false); //Close document
                pdfFile = File.ReadAllBytes(outputFilePath);
                if (File.Exists(outputFilePath))
                    File.Delete(outputFilePath);
                if (File.Exists(inputFilePath))
                    File.Delete(inputFilePath);
            }
            finally
            {
                wordApp.Quit();
            }
            return Task.FromResult(pdfFile);
        }
        public Task<string> PublishingContentSearch(PublishingContentSearchDTO searchModel)
        {

            var sourceFilePath = string.Empty;
            var result = string.Empty;
            var path = Path.Combine(Environment.CurrentDirectory + @"\Content\");
            var pdfFilePath = Path.Combine(path, $"{Guid.NewGuid()}.pdf");
            if (searchModel.FileContent != null)
            {
                sourceFilePath = Path.Combine(path, searchModel.FileContent?.FileName);
                using Stream fileStream = new FileStream(sourceFilePath, FileMode.Create);
                searchModel.FileContent.CopyTo(fileStream);
                fileStream.Close();
                fileStream.Dispose();

                var word = new Microsoft.Office.Interop.Word.Application();
                try
                {
                    var sourceDoc = word.Documents.Open(sourceFilePath, ReadOnly: false);
                    SearchInWord(sourceDoc, searchModel.SearchKey, word, pdfFilePath);
                }
                finally
                {
                    word.Quit();
                }
            }
            else
            {
                SearchInWord(searchModel.FileDocument, searchModel.SearchKey, searchModel.WordApp, pdfFilePath);
            }
            var bytes = File.ReadAllBytes(pdfFilePath);
            if (File.Exists(sourceFilePath))
                File.Delete(sourceFilePath);
            if (File.Exists(pdfFilePath))
                File.Delete(pdfFilePath);
            result = Convert.ToBase64String(bytes);
            return Task.FromResult(result);
        }
        public Task<string> ReadTextFromWord(ConvertWordToPdfDTO input)
        {
            var path = Path.Combine(Environment.CurrentDirectory + @"\Content\", input.FormFile.FileName);
            using Stream fileStream = new FileStream(path, FileMode.Create);
            input.FormFile.CopyTo(fileStream);
            fileStream.Close();
            fileStream.Dispose();


            var application = new Microsoft.Office.Interop.Word.Application();
            try
            {
                var document = application.Documents.Open(path);

                var strContent = string.Empty;
                foreach (Microsoft.Office.Interop.Word.Section section in document.Sections)
                {
                    string temp = section.Range.Text;
                    if (temp != string.Empty)
                        strContent += $" {temp}";
                }

                return Task.FromResult(strContent);
            }
            finally
            {
                application.Quit();
            }
        }


        #region Private Method
        private string ConcatDate(DateTime publishingDate)
        {
            var persianCalendar = new PersianCalendar();
            var year = string.Empty;
            var month = string.Empty;
            var day = string.Empty;
            var date = string.Empty;
            if (publishingDate != default)
            {
                year = persianCalendar.GetYear(publishingDate).ToString().EnglishToPersian();
                month = persianCalendar.GetMonth(publishingDate).ToString().EnglishToPersian();
                day = persianCalendar.GetDayOfMonth(publishingDate).ToString().EnglishToPersian();
                date = $"{(day.Length == 1 ? "0" : "") + day}/{(month.Length == 1 ? "0" : "") + month}/{year}";
            }
            var result = $"تاریخ    : {date}";
            return result;
        }
        private void SearchInWord(Microsoft.Office.Interop.Word.Document fileDocument, string searchKey, Microsoft.Office.Interop.Word.Application wordApp, string pdfPath)
        {
            if (!string.IsNullOrEmpty(searchKey))
            {
                foreach (Microsoft.Office.Interop.Word.Range docRange in fileDocument.Words)
                {
                    if (docRange.Text.Trim().Contains(searchKey, StringComparison.CurrentCultureIgnoreCase))
                    {
                        docRange.Font.ColorIndex = Microsoft.Office.Interop.Word.WdColorIndex.wdBlack;
                        docRange.Font.BoldBi = 50;
                        docRange.HighlightColorIndex = Microsoft.Office.Interop.Word.WdColorIndex.wdYellow;
                    }
                }
            }
            fileDocument.Save();

            fileDocument.DoNotEmbedSystemFonts = false;
            wordApp.ActiveDocument.EmbedTrueTypeFonts = true;
            wordApp.ActiveDocument.SaveSubsetFonts = true;
            wordApp.ActiveDocument.FormattingShowFont = true;
            object oMissing = Missing.Value;
            fileDocument.ExportAsFixedFormat(pdfPath, Microsoft.Office.Interop.Word.WdExportFormat.wdExportFormatPDF, false, Microsoft.Office.Interop.Word.WdExportOptimizeFor.wdExportOptimizeForOnScreen,
                Microsoft.Office.Interop.Word.WdExportRange.wdExportAllDocument, 1, 1, Microsoft.Office.Interop.Word.WdExportItem.wdExportDocumentContent, false, false,
                Microsoft.Office.Interop.Word.WdExportCreateBookmarks.wdExportCreateHeadingBookmarks, true, true, false, ref oMissing);

            fileDocument.Close(Microsoft.Office.Interop.Word.WdSaveOptions.wdSaveChanges,
                               Microsoft.Office.Interop.Word.WdOriginalFormat.wdOriginalDocumentFormat,
                               false); //Close document
        }
        #region Call Other Service

        private async Task<Dictionary<string, string>> PersonSignature(List<AddPublishingSignerDTO> signers)
        {
            var path = Path.Combine(Environment.CurrentDirectory + @"\Content\Signature");
            var dictionary = new Dictionary<string, string>();
            foreach (var item in Directory.GetFiles(path))
            {
                if (File.Exists(item))
                    File.Delete(item);
            }
            foreach (var item in signers)
            {
                var response = await _gatewayApiCallerService.GetAsync($"/services/signature/detail-with-employeecode-signaturegroupcode/{item.PersonnelCode}/{1}");
                if (response.IsSuccess)
                {
                    var result = response.ResponseString;
                    JObject obj = JObject.Parse(result);
                    var items = ((JContainer)obj.First).First["items"];
                    if (items != null && items.Any())
                    {
                        var signatureType = items[0]["signature_type_group"].ToString().Replace("فارسي-", "");
                        var fileName = $"{Path.Combine(Environment.CurrentDirectory + @"\Content\Signature\")}{signatureType}.jpg";
                        var signerName = string.Concat(items[0]["pname"].ToString(), " ", items[0]["pfamily"].ToString()) + $"    \n       {items[0]["signature_code"].ToString().EnglishToPersian()}";
                        if (File.Exists(fileName))
                            fileName = $"{Path.Combine(Environment.CurrentDirectory + @"\Content\Signature\")}{signatureType}1.jpg";
                        dictionary.Add(Path.GetFileName(fileName), signerName);
                        var signature = Convert.ToString(items[0]["signature"]);
                        if (string.IsNullOrWhiteSpace(signature))
                            throw new BusinessException("اشکال در فراخوانی سرویس امضا - امکان ابلاغ انتشاریه وجود ندارد");
                        File.WriteAllBytes(fileName, Convert.FromBase64String(signature));
                    }
                }
            }
            return dictionary;
        }

        #endregion

        #endregion
    }
}
