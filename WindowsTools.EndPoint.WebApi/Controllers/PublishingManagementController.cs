using UtilityServiceBusiness.PublishingManagement.Models;
using WindowsTools.Application.IService;
using WindowsTools.Domain.DTO.Publishing;
using WindowsTools.EndPoint.WebApi.Controllers.Base;

namespace WindowsTools.EndPoint.WebApi.Controllers
{
    public class PublishingController : BaseController
    {
        private readonly IPublishingService _publishingService;

        public PublishingController(IPublishingService publishinhService)
        {
            _publishingService = publishinhService;
        }


        [HttpPost]
        public async Task<ApiResult<string>> PublishingDemo([FromForm] AddPublishingDemoDTO model)
        {
            var result = await _publishingService.PublishingDemo(model);
            return Ok(result);
        }

        [HttpPost]
        public ApiResult<Tuple<bool, string>> PublishingLessThan10Page(PublishingAdvancedSearchDemoDTO searchDemo)
        {
            var result = _publishingService.PublishingLessThan10Page(searchDemo);
            return Ok(result);
        }

        [HttpPost]
        public async Task<ApiResult<byte[]>> ConvertWordToPdf([FromForm] ConvertWordToPdfDTO input)
        {
            var result = await _publishingService.ConvertWordToPdf(input);
            return Ok(result);
        }

        [HttpPost]
        public async Task<ApiResult<string>> PublishingContentSearch([FromForm] PublishingContentSearchDTO searchModel)
        {
            var result = await _publishingService.PublishingContentSearch(searchModel);
            return Ok(result);
        }

        [HttpPost]
        public async Task<ApiResult<string>> ReadTextFromWord([FromForm] ConvertWordToPdfDTO input)
        {
            var result = await _publishingService.ReadTextFromWord(input);
            return Ok(result);
        }
    }
}
