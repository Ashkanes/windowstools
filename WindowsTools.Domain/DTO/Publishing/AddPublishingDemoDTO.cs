using Microsoft.AspNetCore.Http;

namespace WindowsTools.Domain.DTO.Publishing
{
    public class AddPublishingDemoDTO
    {
        public int PublishingNo { get; set; }
        public int? ComplementNo { get; set; }
        public int AutomationLetterNo { get; set; }
        public string SubjectTitle { get; set; }
        public string PublishingTypeTitle { get; set; }
        public string ReceiverName { get; set; }
        public Guid ReciverGroupId { get; set; }
        public IFormFile PublishingFile { get; set; }
        public DateTime PublishingDate { get; set; }
        public string SubjectDesc { get; set; }
        public string ContentSearch { get; set; }
        public bool IsDraft { get; set; }
        public List<AddPublishingSignerDTO> Signers { get; set; }
        public string PersonnelCode { get; set; }
        public string RequestIP { get; set; }
        public string RequestTime { get; set; }
        public string SenderName { get; set; }
        public string ManagementUnitIdName { get; set; }
    }
}
