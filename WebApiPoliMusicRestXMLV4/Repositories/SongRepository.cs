using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data.SqlClient;
using WebApiPoliMusicRestXMLV4.Models;

namespace WebApiPoliMusicRestXMLV4.Repositories
{
    public class SongRepository
    {
        private readonly string connectionString;

        public SongRepository()
        {
            connectionString = ConfigurationManager.ConnectionStrings["BDD_PoliMusicConnectionString"].ConnectionString;
        }

        private static Song Map(SqlDataReader reader)
        {
            return new Song
            {
                Id = Convert.ToInt32(reader["ID_SONG"]),
                Name = Convert.ToString(reader["SONG_NAME"]),
                Path = Convert.ToString(reader["SONG_PATH"]),
                Plays = reader["PLAYS"] == DBNull.Value ? null : (int?)Convert.ToInt32(reader["PLAYS"])
            };
        }

        public IEnumerable<Song> GetSongs()
        {
            List<Song> songs = new List<Song>();
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                string query = "SELECT [ID_SONG],[SONG_NAME],[SONG_PATH],[PLAYS] FROM [TBL_SONG]";
                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    connection.Open();
                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            songs.Add(Map(reader));
                        }
                    }
                }
            }
            return songs;
        }

        public Song GetSongById(int id)
        {
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                string sql = "SELECT ID_SONG, SONG_NAME, SONG_PATH, PLAYS FROM TBL_SONG WHERE ID_SONG = @Id";
                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@Id", id);
                    connection.Open();
                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        return reader.Read() ? Map(reader) : null;
                    }
                }
            }
        }

        /// <summary>Inserta la canción y devuelve el ID generado.</summary>
        public int AddSong(Song song)
        {
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                string sql = "INSERT INTO TBL_SONG (SONG_NAME, SONG_PATH, PLAYS) VALUES (@SongName, @SongPath, @Plays); SELECT CAST(SCOPE_IDENTITY() AS int);";
                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@SongName", song.Name);
                    command.Parameters.AddWithValue("@SongPath", song.Path);
                    command.Parameters.AddWithValue("@Plays", song.Plays ?? (object)DBNull.Value);
                    connection.Open();
                    return Convert.ToInt32(command.ExecuteScalar());
                }
            }
        }

        public int UpdateSong(Song song)
        {
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                string sql = "UPDATE TBL_SONG SET SONG_NAME = @SongName, SONG_PATH = @SongPath, PLAYS = @Plays WHERE ID_SONG = @Id";
                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@Id", song.Id);
                    command.Parameters.AddWithValue("@SongName", song.Name);
                    command.Parameters.AddWithValue("@SongPath", song.Path);
                    command.Parameters.AddWithValue("@Plays", song.Plays ?? (object)DBNull.Value);
                    connection.Open();
                    return command.ExecuteNonQuery();
                }
            }
        }

        public int DeleteSong(int id)
        {
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                string sql = "DELETE FROM TBL_SONG WHERE ID_SONG = @Id";
                using (SqlCommand command = new SqlCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@Id", id);
                    connection.Open();
                    return command.ExecuteNonQuery();
                }
            }
        }
    }
}