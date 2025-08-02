using Castle.DynamicProxy;
using FluentValidation;
using MassTransit;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.IdentityModel.Logging;
using Microsoft.OpenApi.Models;
using System.Globalization;
using System.Text.Json.Serialization;
using TATA.Common.ActionFilters;
using TATA.Common.Attributes.EntityFramework;
using TATA.Common.Enums;
using TATA.Common.Extension;
using TATA.Common.Filter.Swagger;
using TATA.Common.Interceptor;
using TATA.Common.ServiceHelper.Implementation.Cache.Redis;
using TATA.Common.ServiceHelper.Implementation.DependencyInjection;
using TATA.Common.ServiceHelper.Implementation.Mapper.AutoMapper;
using TATA.Common.ServiceHelper.Implementation.Mapper.CustomMapping;
using TATA.Common.ServiceHelper.Implementation.Serializer.Newtonsoft;
using TATA.Common.ServiceHelper.Implementation.ServiceDiscovery.Configuration;
using TATA.Common.ServiceHelper.Implementation.SMS.Gateway;
using TATA.Common.ServiceHelper.Implementation.User.CacheUser;
using TATA.Common.Utility;
using TATA.Common.Validation;
using WindowsTools.Application;
using WindowsTools.Domain;
using WindowsTools.Infrastructure.Middleware;

namespace WindowsTools.Infrastructure.Extensions
{
    public static class HostingExtensions
    {
        public static WebApplication ConfigureServices(this WebApplicationBuilder builder)
        {
            var currentSystem = Systems.WindowsTools;

            var services = builder.Services;
            var configuration = builder.Configuration;

            var environment = Utilities.GetEnvironment();

            var domainAssembly = typeof(DomainAssembly).Assembly;
            var applicationAssembly = typeof(ApplicationAssembly).Assembly;
            var infrastructureAssembly = typeof(InfrastructureAssembly).Assembly;

            #region Stimulsoft Crack
            var contentRoot = System.Environment.CurrentDirectory;
            var licenseFile = System.IO.Path.Combine(contentRoot, "Reports/License/Stimulsoft_2020.2.1.0", "license.key");
            Stimulsoft.Base.StiLicense.LoadFromFile(licenseFile);
            #endregion

            #region Adding json files
            configuration.AddJsonFile("serilog.json", optional: false, reloadOnChange: true);
            configuration.AddJsonFile($"serilog.{environment}.json", optional: false, reloadOnChange: true);
            #endregion

            #region Interceptors
            services.AddSingleton(new ProxyGenerator());
            services.AddSingleton<IAsyncInterceptor, ValidationInterceptor>();
            //services.AddSingleton<IAsyncInterceptor, CacheInterceptor>();
            //services.AddSingleton<IAsyncInterceptor, LogInterceptor>();
            #endregion

            #region Configuration Models

            #endregion

            #region Services 
            services.AddCustomServices(e => e.AssmblyNamesForLoad = applicationAssembly.GetName().Name);
            services.AddTataCustomServices();
            #endregion

            #region Validation
            //برای این هست که از اعتبار سنجی خودکار 
            //web api
            //جلوگیری کنیم 
            services.Configure<ApiBehaviorOptions>(options =>
            {
                options.SuppressModelStateInvalidFilter = true;
            });

            //اضافه کردن کلاس های
            //FluentValidation            
            services.AddValidatorsFromAssemblies(new List<System.Reflection.Assembly> { domainAssembly }, lifetime: ServiceLifetime.Singleton);

            //تنظیمات پیام ها            
            ValidatorOptions.Global.LanguageManager = new CustomLanguageManager();
            ValidatorOptions.Global.LanguageManager.Culture = new CultureInfo("fa");
            ValidatorOptions.Global.DisplayNameResolver = (type, member, expression) =>
            {
                var displayName = ValidatorHelper.GetDisplayNameResolver(member);
                return displayName;
            };
            #endregion

            #region OpenTelemetry
            //services.AddOpenTelemetry()
            //   .WithTracing(x => x.AddSource(DiagnosticHeaders.DefaultListenerName)
            //   .AddAspNetCoreInstrumentation()
            //   .AddQuartzInstrumentation());
            #endregion

            #region Message Bus
            //services.AddMassTransit(x =>
            //{
            //    x.AddConsumers(applicationAssembly);

            //    //x.UsingInMemory((context, configurator) =>
            //    //{
            //    //    configurator.ConfigureEndpoints(context);
            //    //});

            //    x.UsingRabbitMq((context, configurator) =>
            //    {
            //        //configurator.PrefetchCount = 1;
            //        configurator.ConfigureEndpoints(context);
            //        configurator.Host(configuration["RabbitMQ:Host"]);
            //        configurator.UseMessageRetry(r => r.Interval(10, TimeSpan.FromMinutes(1)));
            //    });
            //});
            #endregion

            #region Swagger            
            services.AddSwaggerGen(c =>
            {
                c.SwaggerDoc("v1", new OpenApiInfo
                {
                    Version = "v1",
                    Title = currentSystem.ToString(),
                    Description = $"{currentSystem.ToString()} Project.",
                    Contact = new OpenApiContact
                    {
                        Name = "TaTa",
                        Email = "TaTa@gmail.com",
                        Url = new Uri("https://Tiddev.com/")
                    }
                });
                c.AddSecurityDefinition("Bearer", new OpenApiSecurityScheme
                {
                    Name = "Authorization",
                    In = ParameterLocation.Header,
                    Type = SecuritySchemeType.ApiKey,
                    Scheme = "Bearer",
                    BearerFormat = "JWT",
                    Description = "Input your Bearer token in this format - Bearer {your token here} to access this API"
                });
                c.AddSecurityRequirement(new OpenApiSecurityRequirement
                {
                    {
                        new OpenApiSecurityScheme
                        {
                            Reference = new OpenApiReference
                            {
                                Type = ReferenceType.SecurityScheme,
                                Id = "Bearer"
                            },
                            Scheme = "Bearer",
                            Name = "Bearer",
                            In = ParameterLocation.Header
                        },
                        new List<string>()
                    }
                });

                c.SchemaFilter<DescriptionSchemaFilter>();

                //var assemblyListForComments = new List<string>();
                //assemblyListForComments.Add(Path.Combine(System.IO.Path.GetDirectoryName(domainAssembly.GetName().CodeBase), $"{domainAssembly.GetName().Name}.xml"));
                //assemblyListForComments.Add(Path.Combine(System.AppContext.BaseDirectory, $"webApiDocument.xml"));
                //assemblyListForComments.ForEach(e => c.IncludeXmlComments(e));
            });
            #endregion

            #region AutoMapper
            services.AddTataAutoMapperMapperService(e => e.AssmblyNamesForLoadProfiles = infrastructureAssembly.GetName().Name);

            services.AddSingleton<IMapperService, AutoMapperMapperService>();
            AutoMapperConfiguration.assambly = domainAssembly;
            builder.Services.AddAutoMapper(AutoMapperConfiguration.InitializeAutoMapper);
            #endregion

            #region Cache
            services.AddTataRedisCacheService(configuration);
            #endregion

            #region Database            
            //services.AddDbContext<ApplicationDbContext>(options =>
            //{
            //    options.UseSqlServer(configuration.GetConnectionString("ApplicationDbContextConnectionString"));
            //    if (environment == TATA.Common.Enums.Environment.Local)
            //    {
            //        options.EnableSensitiveDataLogging(true);
            //        options.LogTo(Console.WriteLine);
            //    }
            //});
            #endregion

            #region SMS
            services.AddTataGatewaySmsService();
            #endregion

            #region HealthCheck
            services.AddHealthChecks();
            #endregion           

            #region Serializer
            services.AddTataNewtonsoftSerializerService();
            #endregion

            #region Service Discovery
            services.AddTataConfigurationServiceDiscoveryService(configuration);
            #endregion

            #region Quartz
            //services.AddQuartz(q =>
            //{
            //    q.UseMicrosoftDependencyInjectionJobFactory();
            //    // Just use the name of your job that you created in the Jobs folder.
            //    var jobKey = new JobKey("SampleJob");
            //    q.AddJob<SampleJob>(opts => opts.WithIdentity(jobKey));

            //    q.AddTrigger(opts => opts
            //        .ForJob(jobKey)
            //        .WithIdentity("SampleJob-trigger")
            //        //This Cron interval can be described as "run every minute" (when second is zero)
            //        .WithCronSchedule("0 * * ? * *")
            //    );
            //});
            //builder.Services.AddQuartzHostedService(q => q.WaitForJobsToComplete = true);
            #endregion

            #region Auth                     
            IdentityModelEventSource.ShowPII = true;

            //services.AddAuthentication("Bearer")
            //.AddJwtBearer("Bearer", c =>
            //{
            //    c.Authority = configuration["JWT:Issuer"];
            //    c.Audience = configuration["JWT:Audience"];
            //    c.RequireHttpsMetadata = bool.Parse(configuration["JWT:RequireHttpsMetadata"]);
            //    c.TokenValidationParameters = new Microsoft.IdentityModel.Tokens.TokenValidationParameters
            //    {
            //        ValidateAudience = true,
            //        ValidateIssuer = true,
            //        ValidateLifetime = true,
            //        ClockSkew = TimeSpan.Zero
            //    };
            //}).AddJwtBearer("Negarestan", c =>
            //{
            //    c.BackchannelHttpHandler = new HttpClientHandler
            //    {
            //        ServerCertificateCustomValidationCallback = delegate { return true; }
            //        //ServerCertificateCustomValidationCallback = (message, cert, chain, sslPolicyErrors) => true
            //    };

            //    c.Authority = configuration["NegarestanJWT:Issuer"];
            //    c.Audience = configuration["NegarestanJWT:Audience"];
            //    c.RequireHttpsMetadata = bool.Parse(configuration["NegarestanJWT:RequireHttpsMetadata"]);
            //    c.TokenValidationParameters = new Microsoft.IdentityModel.Tokens.TokenValidationParameters
            //    {
            //        ValidateAudience = true,
            //        ValidateIssuer = true,
            //        ValidateLifetime = true,
            //        ClockSkew = TimeSpan.Zero
            //    };
            //});

            //services.AddAuthorization(options =>
            //{
            //    options.DefaultPolicy = new AuthorizationPolicyBuilder()
            //    .RequireAuthenticatedUser()
            //    .AddAuthenticationSchemes("Bearer", "Negarestan")
            //    .Build();
            //});
            #endregion

            #region Other
            services.AddControllers(options =>
            {
                options.Filters.Add(typeof(ExportActionFilter));
            }).AddJsonOptions(options => options.JsonSerializerOptions.Converters.Add(new JsonStringEnumConverter()));
            services.AddEndpointsApiExplorer();
            services.AddHttpContextAccessor();
            services.AddHttpClient();
            services.AddTataCacheUserService();
            #endregion

            var webApplication = builder.Build();

            #region Static Classes DI Configuring
            DependencyInjectionUtilities.ConfigureDIForServices(webApplication.Services, configuration);
            #endregion

           

            return webApplication;
        }

        public static WebApplication ConfigurePipeLine(this WebApplication app)
        {
            #region Prometheus
            //app.UseMetricServer();
            //app.UseHttpMetrics();
            #endregion

            #region Auth
            //app.UseAuthentication();
            //app.UseAuthorization();
            #endregion            

            #region Middleware
            app.UseMiddleware<ExceptionHandlerMiddleware>();
            #endregion

            #region Swagger            
            app.UseSwagger();
            app.UseSwaggerUI();
            #endregion

            #region HealthCheck
            app.UseHealthChecks("/health/live");
            #endregion

            #region Default
            //if (Utilities.GetEnvironment() == TATA.Common.Enums.Environment.Local)
            //{
                app.MapControllers();
            //}
            //else
            //{
            //    app.MapControllers().RequireAuthorization();
            //}
            #endregion

            return app;
        }
    }
}

