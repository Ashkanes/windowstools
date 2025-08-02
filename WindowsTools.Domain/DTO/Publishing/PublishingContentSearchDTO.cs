using Microsoft.AspNetCore.Http;

namespace UtilityServiceBusiness.PublishingManagement.Models
{
    public class PublishingContentSearchDTO
    {
        public IFormFile FileContent { get; set; }
        public string SearchKey { get; set; }
        public Microsoft.Office.Interop.Word.Document FileDocument { get; set; }
        public Microsoft.Office.Interop.Word.Application WordApp { get; set; }
    }
}
