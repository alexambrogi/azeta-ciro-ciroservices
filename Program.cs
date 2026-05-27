
using CiroServices;
using IDatabase;
using SisterBot.CRUD.Repository.Interfaces;
using SisterBot.CRUD.Repository.Sql;
using Syncfusion.Licensing;

var configuration = new ConfigurationBuilder()
    .AddJsonFile("appsettings.json")
    .Build();

Common.Configuration = configuration;

if (configuration.GetConnectionString("SisterDatabase") != null) Common.ConnectionDataToSister = new ConnectionData(configuration.GetConnectionString("SisterDatabase")!);
if (configuration.GetConnectionString("CiroDatabase") != null) Common.ConnectionDataToCiro = new ConnectionData(configuration.GetConnectionString("CiroDatabase")!);

Common.DefaultCommandTimeout = configuration.GetConnectionString("DefaultCommandTimeout") == null ? 10000 : Convert.ToInt32(configuration.GetConnectionString("DefaultCommandTimeout"));

SyncfusionLicenseProvider.RegisterLicense(
    "Ngo9BigBOggjHTQxAR8/V1JHaF5cWWdCf1FpRmJGdld5fUVHYVZUTXxaS00DNHVRdkdlWXtcd3RQRGRYVkF/XEpWYEo=");

var builder = Host.CreateApplicationBuilder(args);
builder.Services.AddWindowsService(options =>
{
    options.ServiceName = "CiroServices";
});

builder.Services.AddSingleton<IInstance, DatabasePostgre.Instance>(_ => new DatabasePostgre.Instance(Common.ConnectionDataToCiro.ConnectionString, Common.DefaultCommandTimeout));
builder.Services.AddSingleton<ISISTERBOTRepository, SqlSISTERBOTRepository>(_ => new SqlSISTERBOTRepository(Common.ConnectionDataToSister.ConnectionString, Common.DefaultCommandTimeout));
builder.Services.AddHostedService<Worker>();

var host = builder.Build();
host.Run();
