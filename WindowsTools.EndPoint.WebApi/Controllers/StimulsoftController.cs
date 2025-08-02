using TATA.Common.DTO.Reports;
using WindowsTools.Application.IService;
using WindowsTools.EndPoint.WebApi.Controllers.Base;

namespace WindowsTools.EndPoint.WebApi.Controllers
{
    public class StimulsoftController : BaseController
    {
        private readonly IStimulsoftService _stimulsoftService;

        public StimulsoftController(IStimulsoftService stimulsoftService)
        {
            _stimulsoftService = stimulsoftService;
        }

        [HttpPost]
        public async Task<ApiResult<byte[]>> ConvertStimulsoftToPdfBytes(ConvertStimulsoftToPdfBytesInputDTO model)
        {
            var result = _stimulsoftService.ConvertStimulsoftToPdfBytes(model);
            return Ok(result);
        }

        [HttpGet]
        public async Task<IActionResult> TestGetReportFile()
        {
            var result = _stimulsoftService.TestGetReportFile();
            return File(result, "application/pdf", $"Report_{DateTime.Now.Ticks}");
        }

    }
}
