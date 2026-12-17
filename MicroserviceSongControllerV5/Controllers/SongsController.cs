using Microsoft.AspNetCore.Mvc;
using MicroserviceSongControllerV5.Models;
using MicroserviceSongControllerV5.Repositories;

namespace MicroserviceSongControllerV5.Controllers;

/// <summary>
/// Controlador REST para el CRUD de canciones (ruta base: api/songs).
/// </summary>
[ApiController]
[Route("api/songs")]
public class SongsController : ControllerBase
{
    private readonly ISongRepository _repository;

    // El repositorio llega por inyección de dependencias (registrado con AddScoped)
    public SongsController(ISongRepository repository) => _repository = repository;

    // READ: GET api/songs
    [HttpGet]
    public async Task<ActionResult<IEnumerable<Song>>> GetAll() =>
        Ok(await _repository.GetAllAsync());

    // READ: GET api/songs/5
    [HttpGet("{id:int}", Name = "GetSongById")]
    public async Task<ActionResult<Song>> GetById(int id)
    {
        var song = await _repository.GetByIdAsync(id);
        return song is null ? NotFound() : Ok(song);
    }

    // CREATE: POST api/songs -> 201 Created
    [HttpPost]
    public async Task<ActionResult<Song>> Create(Song song)
    {
        var created = await _repository.CreateAsync(song);
        return CreatedAtRoute("GetSongById", new { id = created.Id }, created);
    }

    // UPDATE: PUT api/songs/5 -> 204 No Content
    [HttpPut("{id:int}")]
    public async Task<IActionResult> Update(int id, Song song) =>
        await _repository.UpdateAsync(id, song) ? NoContent() : NotFound();

    // DELETE: DELETE api/songs/5 -> 204 No Content
    [HttpDelete("{id:int}")]
    public async Task<IActionResult> Delete(int id) =>
        await _repository.DeleteAsync(id) ? NoContent() : NotFound();
}