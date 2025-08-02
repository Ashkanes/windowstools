using TATA.Common.DTO.UtilitiesDTO;

namespace WindowsTools.Application.IService.Base
{
    public interface IInfrastructureService : IScopedLifeTime
    {
        VersionDTO GetVersion();
    }
}
