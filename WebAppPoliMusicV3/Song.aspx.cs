using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;

namespace WebAppPoliMusicV3
{
    public partial class Song : Page
    {
        string strConnString = ConfigurationManager.ConnectionStrings["BDD_PoliMusicConnectionString"].ConnectionString;
        string strSongFolder = ConfigurationManager.AppSettings["songFolderPath"];

        protected void Page_Load(object sender, EventArgs e)
        {
            if (!Page.IsPostBack)
            {
                ClearForm();
                LoadSongs();
            }
        }

        private void LoadSongs()
        {
            try
            {
                DataTable dtSongs = new BLL.PoliMusicV3.Song(strConnString).Read();
                gvSongs.DataSource = dtSongs;
                gvSongs.DataBind();
                litCount.Text = dtSongs.Rows.Count + " canción(es)";
            }
            catch (Exception ex)
            {
                gvSongs.DataSource = null;
                gvSongs.DataBind();
                litCount.Text = "0 canción(es)";
                ShowMessage("Error al cargar las canciones: " + ex.Message, false);
            }
        }

        protected void btnSave_Click(object sender, EventArgs e)
        {
            string messageValidations = string.Empty;
            int idSong = Convert.ToInt32(hfIdSong.Value);
            bool isNew = idSong == 0;

            EntityLayer.PoliMusicV3.Song song = new EntityLayer.PoliMusicV3.Song();
            song.ID = idSong;
            song.SongName = txtSongName.Text.Trim();
            song.Plays = 0;

            messageValidations = SongFieldsRequiredValidations(song, isNew);
            if (messageValidations != string.Empty)
            {
                ShowMessage(messageValidations, false);
                return;
            }
            try
            {
                BLL.PoliMusicV3.Song bllSong = new BLL.PoliMusicV3.Song(strConnString);
                messageValidations = bllSong.ValidationsDuplicated(song);
                if (messageValidations != string.Empty)
                {
                    ShowMessage(messageValidations, false);
                    return;
                }
                if (fupSong.HasFile)
                {
                    string newSongName = BuildFileName(song.SongName);
                    messageValidations = new FileManagement().SaveSongOnServer(fupSong, strSongFolder, newSongName);
                    if (messageValidations != string.Empty)
                    {
                        ShowMessage(messageValidations, false);
                        return;
                    }
                    song.SongPath = strSongFolder + newSongName + Path.GetExtension(fupSong.FileName).ToLower();
                }

                if (isNew)
                {
                    bllSong.Save(song);
                    ShowMessage("Canción registrada correctamente.", true);
                }
                else
                {
                    EntityLayer.PoliMusicV3.Song oldSong = bllSong.ReadById(idSong);
                    bllSong.Update(song);
                    if (oldSong != null && !string.IsNullOrEmpty(song.SongPath))
                    {
                        DeleteSongFile(oldSong.SongPath);
                    }
                    ShowMessage("Canción actualizada correctamente.", true);
                }
                ClearForm();
                LoadSongs();
            }
            catch (Exception ex)
            {
                ShowMessage("Error al guardar la canción: " + ex.Message, false);
            }
        }

        protected void btnCancel_Click(object sender, EventArgs e)
        {
            ClearForm();
            pnlMessage.Visible = false;
        }

        protected void gvSongs_RowCommand(object sender, GridViewCommandEventArgs e)
        {
            if (e.CommandName != "EditSong" && e.CommandName != "DeleteSong")
            {
                return;
            }
            int idSong = Convert.ToInt32(e.CommandArgument);
            try
            {
                BLL.PoliMusicV3.Song bllSong = new BLL.PoliMusicV3.Song(strConnString);
                if (e.CommandName == "EditSong")
                {
                    EntityLayer.PoliMusicV3.Song song = bllSong.ReadById(idSong);
                    if (song == null)
                    {
                        ShowMessage("La canción ya no existe.", false);
                        LoadSongs();
                        return;
                    }
                    hfIdSong.Value = song.ID.ToString();
                    txtSongName.Text = song.SongName;
                    litFormTitle.Text = "Editar canción";
                    lblFileRequired.Visible = false;
                    lblCurrentFile.Text = "Archivo actual: " + HttpUtility.HtmlEncode(song.SongPath) + " (déjalo vacío para conservarlo)";
                    btnSave.Text = "Actualizar";
                    pnlMessage.Visible = false;
                }
                else
                {
                    string messageValidations = bllSong.ValidationsDelete(idSong);
                    if (messageValidations != string.Empty)
                    {
                        ShowMessage(messageValidations, false);
                        return;
                    }
                    EntityLayer.PoliMusicV3.Song song = bllSong.ReadById(idSong);
                    bllSong.Delete(idSong);
                    if (song != null)
                    {
                        DeleteSongFile(song.SongPath);
                    }
                    if (hfIdSong.Value == idSong.ToString())
                    {
                        ClearForm();
                    }
                    ShowMessage("Canción eliminada correctamente.", true);
                    LoadSongs();
                }
            }
            catch (Exception ex)
            {
                ShowMessage("Error: " + ex.Message, false);
            }
        }

        public string SongFieldsRequiredValidations(EntityLayer.PoliMusicV3.Song song, bool isNew)
        {
            if (song.SongName == string.Empty)
            {
                return "El nombre de la canción es obligatorio.";
            }
            if (song.SongName.Length > 50)
            {
                return "El nombre de la canción debe tener 50 caracteres o menos.";
            }
            if (isNew && !fupSong.HasFile)
            {
                return "Selecciona un archivo MP3.";
            }
            return string.Empty;
        }

        /// <summary>
        /// Build a safe and unique file name based on the song name
        /// </summary>
        private string BuildFileName(string songName)
        {
            string cleanName = Regex.Replace(songName, @"[^A-Za-z0-9_\-]", string.Empty);
            if (cleanName == string.Empty)
            {
                cleanName = "song";
            }
            return cleanName + "_" + DateTime.Now.ToString("yyyyMMddHHmmss");
        }

        private void DeleteSongFile(string songPath)
        {
            try
            {
                if (string.IsNullOrEmpty(songPath))
                {
                    return;
                }
                string serverPath = Server.MapPath(songPath);
                if (File.Exists(serverPath))
                {
                    File.Delete(serverPath);
                }
            }
            catch (Exception)
            {
                // The record is already updated, a missing file is not critical
            }
        }

        private void ClearForm()
        {
            hfIdSong.Value = "0";
            txtSongName.Text = string.Empty;
            litFormTitle.Text = "Nueva canción";
            lblFileRequired.Visible = true;
            lblCurrentFile.Text = string.Empty;
            btnSave.Text = "Guardar";
        }

        private void ShowMessage(string message, bool success)
        {
            pnlMessage.Visible = true;
            pnlMessage.CssClass = success ? "alert alert-success" : "alert alert-danger";
            lblMessage.Text = HttpUtility.HtmlEncode(message);
        }
    }
}
