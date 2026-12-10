namespace WebAppPoliMusicV4.Models
{
    // Misma definición que la clase Song de la WebAPI (WebApiPoliMusicRestXMLV4)
    public class SongModel
    {
        public int Id { get; set; }
        public string Name { get; set; }
        public string Path { get; set; }
        public int? Plays { get; set; }
    }
}