using ExcelCore.Web.Hubs;
using ExcelCore.Web.Services;

var builder = WebApplication.CreateBuilder(args);

builder.Services.AddControllers();
builder.Services.AddSignalR();
builder.Services.AddSingleton<ExcelJobService>();
builder.Services.AddHostedService(sp => sp.GetRequiredService<ExcelJobService>());
builder.Services.AddCors(options =>
{
    options.AddDefaultPolicy(policy =>
        policy.SetIsOriginAllowed(_ => true)
              .AllowAnyMethod()
              .AllowAnyHeader()
              .AllowCredentials());
});
builder.Services.AddAntiforgery(options => options.SuppressXFrameOptionsHeader = true);

var app = builder.Build();

app.UseCors();
app.UseBlazorFrameworkFiles();
app.UseStaticFiles();
app.UseRouting();

app.MapControllers().DisableAntiforgery();
app.MapHub<ProgressHub>("/hubs/progress").DisableAntiforgery();
app.MapFallbackToFile("index.html");

app.Run();
