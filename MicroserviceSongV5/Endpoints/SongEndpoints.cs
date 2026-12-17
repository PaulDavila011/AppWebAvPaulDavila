using MicroserviceSongV5.Models;
using MicroserviceSongV5.Repositories;

namespace MicroserviceSongV5.Endpoints;

/// <summary>
/// Define los endpoints CRUD del recurso "songs" (estilo Minimal API).
/// </summary>
public static class SongEndpoints
{
    public static void MapSongEndpoints(this IEndpointRouteBuilder app)
    {
        // Agrupa todas las rutas bajo /api/songs y las etiqueta para Swagger
        var group = app.MapGroup("/api/songs").WithTags("Songs");

        // READ: GET /api/songs -> lista todas las canciones
        group.MapGet("/", async (ISongRepository repo) =>
            Results.Ok(await repo.GetAllAsync()))
            .WithName("GetSongs");

        // READ: GET /api/songs/{id} -> una canción o 404
        group.MapGet("/{id:int}", async (int id, ISongRepository repo) =>
            await repo.GetByIdAsync(id) is Song song ? Results.Ok(song) : Results.NotFound())
            .WithName("GetSongById");

        // CREATE: POST /api/songs -> inserta y responde 201 Created con la ubicación
        group.MapPost("/", async (Song song, ISongRepository repo) =>
        {
            if (string.IsNullOrWhiteSpace(song.Name) || string.IsNullOrWhiteSpace(song.Path))
                return Results.BadRequest("Name y Path son obligatorios.");

            var created = await repo.CreateAsync(song);
            return Results.CreatedAtRoute("GetSongById", new { id = created.Id }, created);
        }).WithName("CreateSong");

        // UPDATE: PUT /api/songs/{id} -> 204 si se actualizó, 404 si no existe
        group.MapPut("/{id:int}", async (int id, Song song, ISongRepository repo) =>
        {
            if (string.IsNullOrWhiteSpace(song.Name) || string.IsNullOrWhiteSpace(song.Path))
                return Results.BadRequest("Name y Path son obligatorios.");

            return await repo.UpdateAsync(id, song) ? Results.NoContent() : Results.NotFound();
        }).WithName("UpdateSong");

        // DELETE: DELETE /api/songs/{id} -> 204 si se eliminó, 404 si no existe
        group.MapDelete("/{id:int}", async (int id, ISongRepository repo) =>
            await repo.DeleteAsync(id) ? Results.NoContent() : Results.NotFound())
            .WithName("DeleteSong");
    }
}