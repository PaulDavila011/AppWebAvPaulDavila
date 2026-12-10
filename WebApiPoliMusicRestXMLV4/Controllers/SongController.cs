using System.Collections.Generic;
using System.Net;
using System.Web.Http;
using WebApiPoliMusicRestXMLV4.Models;
using WebApiPoliMusicRestXMLV4.Repositories;

namespace WebApiPoliMusicRestXMLV4.Controllers
{
    /// <summary>
    /// Operaciones CRUD sobre las canciones de PoliMusic (REST + XML).
    /// </summary>
    public class SongController : ApiController
    {
        private readonly SongRepository songRepository;

        public SongController()
        {
            this.songRepository = new SongRepository();
        }

        /// <summary>Obtiene todas las canciones.</summary>
        // GET api/song
        public IEnumerable<Song> Get()
        {
            return songRepository.GetSongs();
        }

        /// <summary>Obtiene una canción por su ID.</summary>
        // GET api/song/{id}
        public IHttpActionResult Get(int id)
        {
            Song song = songRepository.GetSongById(id);
            if (song == null)
            {
                return NotFound();
            }
            return Ok(song);
        }

        /// <summary>Crea una nueva canción.</summary>
        // POST api/song
        public IHttpActionResult Post([FromBody] Song song)
        {
            if (song == null || !ModelState.IsValid)
            {
                return BadRequest(ModelState);
            }

            song.Id = songRepository.AddSong(song);
            return CreatedAtRoute("DefaultApi", new { id = song.Id }, song);
        }

        /// <summary>Actualiza una canción existente.</summary>
        // PUT api/song/{id}
        public IHttpActionResult Put(int id, [FromBody] Song song)
        {
            if (song == null || !ModelState.IsValid)
            {
                return BadRequest(ModelState);
            }

            if (id != song.Id)
            {
                return BadRequest("El id de la URL no coincide con el id de la canción.");
            }

            int rowsAffected = songRepository.UpdateSong(song);
            if (rowsAffected > 0)
            {
                return StatusCode(HttpStatusCode.NoContent);
            }
            return NotFound();
        }

        /// <summary>Elimina una canción por su ID.</summary>
        // DELETE api/song/{id}
        public IHttpActionResult Delete(int id)
        {
            int rowsAffected = songRepository.DeleteSong(id);
            if (rowsAffected > 0)
            {
                return Ok();
            }
            return NotFound();
        }
    }
}