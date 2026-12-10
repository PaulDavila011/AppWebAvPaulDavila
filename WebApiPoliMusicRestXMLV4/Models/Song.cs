namespace WebApiPoliMusicRestXMLV4.Models
{
    /// <summary>
    /// Canción de PoliMusic (tabla TBL_SONG).
    /// </summary>
    public class Song
    {
        /// <summary>Identificador de la canción (ID_SONG).</summary>
        public int Id { get; set; }

        /// <summary>Nombre de la canción (SONG_NAME).</summary>
        public string Name { get; set; }

        /// <summary>Ruta del archivo de audio (SONG_PATH).</summary>
        public string Path { get; set; }

        /// <summary>Número de reproducciones (PLAYS).</summary>
        public int? Plays { get; set; }
    }
}