using TATA.Common.ServiceHelper.Abstraction.DependencyInjection;
using UtilityServiceBusiness.PublishingManagement.Models;
using WindowsTools.Domain.DTO.Publishing;

namespace WindowsTools.Application.IService
{
    public interface IPublishingService : IScopedLifeTimeWithInterceptor
    {
        Task<string> PublishingDemo(AddPublishingDemoDTO model);
        Tuple<bool, string> PublishingLessThan10Page(PublishingAdvancedSearchDemoDTO searchDemo);
        Task<byte[]> ConvertWordToPdf(ConvertWordToPdfDTO input);
        Task<string> PublishingContentSearch(PublishingContentSearchDTO searchModel);
        Task<string> ReadTextFromWord(ConvertWordToPdfDTO input);
    }
}
