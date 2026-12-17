using Microsoft.EntityFrameworkCore;
using MicroserviceSongControllerV5.Models;

namespace MicroserviceSongControllerV5.Data;

/// <summary>
/// DbContext de Entity Framework Core: puente entre las entidades y SQL Server.
/// Se registra en el contenedor de inyección de dependencias con AddDbContext.
/// </summary>
public class SongDbContext : DbContext
{
    // Las opciones (proveedor, cadena de conexión) llegan por inyección de dependencias
    public SongDbContext(DbContextOptions<SongDbContext> options) : base(options) { }

    // DbSet = tabla TBL_SONG
    public DbSet<Song> Songs => Set<Song>();
}