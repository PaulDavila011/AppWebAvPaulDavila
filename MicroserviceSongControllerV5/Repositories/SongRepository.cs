using Microsoft.EntityFrameworkCore;
using MicroserviceSongControllerV5.Data;
using MicroserviceSongControllerV5.Models;

namespace MicroserviceSongControllerV5.Repositories;

/// <summary>
/// Implementación del repositorio con EF Core. Concentra todo el acceso a datos de TBL_SONG.
/// </summary>
public class SongRepository : ISongRepository
{
    private readonly SongDbContext _context;

    // El DbContext se inyecta por constructor (ciclo de vida Scoped)
    public SongRepository(SongDbContext context) => _context = context;

    // READ (todas): AsNoTracking porque solo se lee, mejora el rendimiento
    public async Task<IEnumerable<Song>> GetAllAsync() =>
        await _context.Songs.AsNoTracking().OrderBy(s => s.Id).ToListAsync();

    // READ (una por id): devuelve null si no existe
    public async Task<Song?> GetByIdAsync(int id) =>
        await _context.Songs.AsNoTracking().FirstOrDefaultAsync(s => s.Id == id);

    // CREATE: EF Core obtiene el ID_SONG generado por la base de datos
    public async Task<Song> CreateAsync(Song song)
    {
        song.Id = 0; // el ID lo genera SQL Server
        _context.Songs.Add(song);
        await _context.SaveChangesAsync();
        return song;
    }

    // UPDATE: busca la entidad y copia los campos modificables
    public async Task<bool> UpdateAsync(int id, Song song)
    {
        var existing = await _context.Songs.FindAsync(id);
        if (existing is null) return false;

        existing.Name = song.Name;
        existing.Path = song.Path;
        existing.Plays = song.Plays;
        await _context.SaveChangesAsync();
        return true;
    }

    // DELETE: elimina por id; false si no existía
    public async Task<bool> DeleteAsync(int id)
    {
        var existing = await _context.Songs.FindAsync(id);
        if (existing is null) return false;

        _context.Songs.Remove(existing);
        await _context.SaveChangesAsync();
        return true;
    }
}