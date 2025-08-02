using Microsoft.AspNetCore.Authorization;
using TATA.Common.DTO.UtilitiesDTO;
using WindowsTools.Application.IService.Base;

namespace WindowsTools.EndPoint.WebApi.Controllers.Base
{
    public class InfrastructureController : BaseController
    {
        private readonly IInfrastructureService _infrastructureService;

        public InfrastructureController(IInfrastructureService infrastructureService)
        {
            _infrastructureService = infrastructureService;
        }

        [HttpGet]
        //[AllowAnonymous]
        public ApiResult<VersionDTO> GetVersion()
        {
            var result = _infrastructureService.GetVersion();
            return Ok(result);
        }
    }
}
