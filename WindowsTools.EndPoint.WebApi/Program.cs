using Serilog;
using TATA.Common.Enums;
using TATA.Common.Serilog;
using WindowsTools.Infrastructure.Extensions;

Log.Logger = new LoggerConfiguration()
    .WriteTo.Console()
    .WriteTo.File("Logs/starting.txt")
    .CreateBootstrapLogger();

Log.Information("Starting up");
try
{
    WindowsTools.Domain.Constant.Constants.ApplicationStartDate = DateTime.Now;
    var builder = WebApplication.CreateBuilder(args);
    var app = builder.AddSerilog(c =>
    {
        c.ApplicationName = Systems.WindowsTools.ToString();
        c.ApplicationInstanceId = Guid.NewGuid().ToString();
        c.ApplicationStartDate = WindowsTools.Domain.Constant.Constants.ApplicationStartDate;
    }).ConfigureServices().ConfigurePipeLine();
    app.Run();

}
catch (Exception ex)
{
    Log.Fatal(ex, "Host terminated unexpectedly");
}
finally
{
    Log.Information("Shut down complete");
    Log.CloseAndFlush();
}
