using Microsoft.EntityFrameworkCore;
using MicroserviceSongControllerV5.Data;
using MicroserviceSongControllerV5.Repositories;

var builder = WebApplication.CreateBuilder(args);

// --- Registro de servicios (contenedor de inyección de dependencias) ---

// Habilita el uso de controladores (clases con [ApiController])
builder.Services.AddControllers();

// DbContext con SQL Server; la cadena de conexión se lee de appsettings.json
builder.Services.AddDbContext<SongDbContext>(options =>
    options.UseSqlServer(builder.Configuration.GetConnectionString("SongConnection")));

// Interfaz + implementación: los controladores reciben ISongRepository por constructor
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
app.UseAuthorization();

// Mapea los controladores a sus rutas
app.MapControllers();

app.Run();