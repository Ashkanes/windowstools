using Microsoft.AspNetCore.Http;

namespace WindowsTools.Domain.DTO.Publishing
{
    public class ConvertWordToPdfDTO
    {
        public IFormFile FormFile { get; set; }
        public string OutputFileName { get; set; }
    }
}
