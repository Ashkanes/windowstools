using TATA.Common.DTO.Reports;

namespace WindowsTools.Application.IService
{
    public interface IStimulsoftService : IScopedLifeTime
    {
        byte[] ConvertStimulsoftToPdfBytes(ConvertStimulsoftToPdfBytesInputDTO model);
        byte[] TestGetReportFile();
    }
}
