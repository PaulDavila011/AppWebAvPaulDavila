using MicroserviceSongV5.Models;

namespace MicroserviceSongV5.Repositories;

/// <summary>
/// Contrato del repositorio de canciones (permite inyectar y probar con otra implementación).
/// </summary>
public interface ISongRepository
{
    Task<IEnumerable<Song>> GetAllAsync();
    Task<Song?> GetByIdAsync(int id);
    Task<Song> CreateAsync(Song song);
    Task<bool> UpdateAsync(int id, Song song);
    Task<bool> DeleteAsync(int id);
}