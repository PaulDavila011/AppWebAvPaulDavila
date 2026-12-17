using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace MicroserviceSongControllerV5.Models;

/// <summary>
/// Entidad que representa una fila de la tabla TBL_SONG.
/// </summary>
[Table("TBL_SONG")]
public class Song
{
    // Clave primaria autoincremental (IDENTITY(1,1) en SQL Server)
    [Key]
    [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
    [Column("ID_SONG")]
    public int Id { get; set; }

    // Nombre de la canción: NOT NULL, varchar(50)
    [Required]
    [MaxLength(50)]
    [Column("SONG_NAME", TypeName = "varchar(50)")]
    public string Name { get; set; } = string.Empty;

    // Ruta del archivo de audio: NOT NULL, varchar(255)
    [Required]
    [MaxLength(255)]
    [Column("SONG_PATH", TypeName = "varchar(255)")]
    public string Path { get; set; } = string.Empty;

    // Número de reproducciones: columna que admite NULL
    [Column("PLAYS")]
    public int? Plays { get; set; }
}