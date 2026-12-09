using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;

namespace WebAppPoliMusicV4
{
    public partial class Song : System.Web.UI.Page
    {
        protected void Page_Load(object sender, EventArgs e)
        {
            if (!IsPostBack)
            {
                try
                {
                    BindData();
                    BindDataSet();
                }
                catch (System.ServiceModel.EndpointNotFoundException)
                {
                    ShowError("No hay ningún servicio escuchando en http://localhost:62739/WebServiceSong.asmx. "
                        + "Inicia también el proyecto WebServicePoliMusicV4 (Solution > Configure Startup Projects > "
                        + "Multiple startup projects) y recarga esta página.");
                }
                catch (Exception ex)
                {
                    ShowError("Error al consumir el servicio web: " + ex.Message);
                }
            }
        }
        private void BindData()
        {
            ServiceReferenceSong.Song[] songs = new ServiceReferenceSong.WebServiceSongSoapClient().Read();
            if (songs != null && songs.Length > 0)
            {
                gridViewSong.DataSource = songs;
                gridViewSong.DataBind();
            }
        }
        private void BindDataSet()
        {
            DataTable dtSong = new ServiceReferenceSong.WebServiceSongSoapClient().ReadDataSet().Tables[0];
            if (dtSong != null && dtSong.Rows.Count > 0)
            {
                gridViewSong1.DataSource = dtSong;
                gridViewSong1.DataBind();
            }
        }

        private void ShowError(string message)
        {
            lblError.Visible = true;
            lblError.Text = Server.HtmlEncode(message);
        }
    }


}