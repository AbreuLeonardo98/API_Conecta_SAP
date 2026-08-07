var builder = WebApplication.CreateBuilder(args);

// Add services to the container.
builder.Services.AddControllers();
builder.Services.AddOpenApi();

// Register our SAP Connection Manager as a Singleton
builder.Services.AddSingleton<TI_Picking.API.Services.SapConnectionManager>();
builder.Services.AddScoped<TI_Picking.API.Services.SapService>();
builder.Services.AddScoped<TI_Picking.API.Services.TransferenciaService>();
builder.Services.AddScoped<TI_Picking.API.Services.CarregamentoService>();
builder.Services.AddScoped<TI_Picking.API.Services.InventoryService>();
builder.Services.AddScoped<TI_Picking.API.Services.EtiquetaPedidoService>();
builder.Services.AddScoped<TI_Picking.API.Services.CarregamentoSobraService>();

builder.Services.AddCors(options =>
{
    options.AddPolicy("AllowAll", policy =>
    {
        policy.AllowAnyOrigin()
              .AllowAnyMethod()
              .AllowAnyHeader();
    });
});

var app = builder.Build();

app.UseCors("AllowAll");

// Configure the HTTP request pipeline.
if (app.Environment.IsDevelopment())
{
    app.MapOpenApi();
}

// app.UseHttpsRedirection();
app.MapControllers();

var summaries = new[]
{
    "Freezing", "Bracing", "Chilly", "Cool", "Mild", "Warm", "Balmy", "Hot", "Sweltering", "Scorching"
};

app.MapGet("/weatherforecast", () =>
{
    var forecast =  Enumerable.Range(1, 5).Select(index =>
        new WeatherForecast
        (
            DateOnly.FromDateTime(DateTime.Now.AddDays(index)),
            Random.Shared.Next(-20, 55),
            summaries[Random.Shared.Next(summaries.Length)]
        ))
        .ToArray();
    return forecast;
})
.WithName("GetWeatherForecast");

app.Run();

record WeatherForecast(DateOnly Date, int TemperatureC, string? Summary)
{
    public int TemperatureF => 32 + (int)(TemperatureC / 0.5556);
}
