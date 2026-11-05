using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace BLL.PoliMusicV3
{
    public class Song
    {
        private string strConnectionString;
        public Song(string strConnString)
        {
            strConnectionString = strConnString;
        }
        public int Save(EntityLayer.PoliMusicV3.Song song)
        {
            return new DAL.PoliMusicV3.Song(strConnectionString).Save(song);
        }
        public DataTable Read()
        {
            return new DAL.PoliMusicV3.Song(strConnectionString).Read();
        }
        public EntityLayer.PoliMusicV3.Song ReadById(int id)
        {
            DataTable dtSong = new DAL.PoliMusicV3.Song(strConnectionString).ReadById(id);
            if (dtSong.Rows.Count == 0)
            {
                return null;
            }
            DataRow row = dtSong.Rows[0];
            return new EntityLayer.PoliMusicV3.Song(
                Convert.ToInt32(row["ID_SONG"]),
                row["SONG_NAME"].ToString(),
                row["SONG_PATH"].ToString(),
                Convert.ToInt32(row["PLAYS"]));
        }

        public int Update(EntityLayer.PoliMusicV3.Song song)
        {
            return new DAL.PoliMusicV3.Song(strConnectionString).Update(song);
        }

        public int Delete(int id)
        {
            return new DAL.PoliMusicV3.Song(strConnectionString).Delete(id);
        }
        public int CheckExistSongName(string songName, int idSongExcluded)
        {
            return new DAL.PoliMusicV3.Song(strConnectionString).CheckExistSongName(songName, idSongExcluded);
        }
        public string ValidationsDuplicated(EntityLayer.PoliMusicV3.Song song)
        {
            int returnValue = CheckExistSongName(song.SongName, song.ID);
            if (returnValue != 0)
            {
                return "Ya existe una canción con ese nombre.";
            }
            return string.Empty;
        }
        public string ValidationsDelete(int id)
        {
            int references = new DAL.PoliMusicV3.Song(strConnectionString).CountReferences(id);
            if (references != 0)
            {
                return "No se puede eliminar la canción porque está asociada a álbumes, artistas o playlists.";
            }
            return string.Empty;
        }
    }
}
