using Microsoft.EntityFrameworkCore;
using MicroserviceSongV5.Data;
using MicroserviceSongV5.Endpoints;
using MicroserviceSongV5.Repositories;

var builder = WebApplication.CreateBuilder(args);

// --- Registro de servicios (contenedor de inyección de dependencias) ---

// DbContext con SQL Server; la cadena de conexión se lee de appsettings.json
builder.Services.AddDbContext<SongDbContext>(options =>
    options.UseSqlServer(builder.Configuration.GetConnectionString("SongConnection")));

// Repositorio: una instancia por petición HTTP (Scoped), se inyecta en los endpoints
builder.Services.AddScoped<ISongRepository, SongRepository>();

// Swagger / OpenAPI para documentar y probar la API
builder.Services.AddEndpointsApiExplorer();
builder.Services.AddSwaggerGen();

var app = builder.Build();

// --- Pipeline HTTP (middleware) ---

// Swagger UI disponible en /swagger (solo en desarrollo)
if (app.Environment.IsDevelopment())
{
    app.UseSwagger();
    app.UseSwaggerUI();
}

app.UseHttpsRedirection();

// Mapea los endpoints CRUD de canciones
app.MapSongEndpoints();

app.Run();