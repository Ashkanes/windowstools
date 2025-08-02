using Newtonsoft.Json.Linq;
using System.Dynamic;
using System.Reflection;
using TATA.Common.DTO.UtilitiesDTO;
using TATA.Common.ServiceHelper.Implementation.ApiCaller;
using WindowsTools.Domain;

namespace WindowsTools.Application.Service.Base
{
    public class InfrastructureService : IInfrastructureService
    {
        private readonly ApiCallerService _apiCallerService;

        public InfrastructureService(ApiCallerService apiCallerService)
        {
            _apiCallerService = apiCallerService;
        }
        
        public VersionDTO GetVersion()
        {
            var version = new VersionDTO
            {
                VersionDate = Domain.Constant.Constants.ApplicationStartDate,
                VersionNo = Assembly.GetExecutingAssembly().GetName().Version.ToString()
            };
            return version;
        }
    }
}
