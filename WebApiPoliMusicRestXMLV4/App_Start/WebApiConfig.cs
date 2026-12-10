using System.Web.Http;

namespace WebApiPoliMusicRestXMLV4
{
    public static class WebApiConfig
    {
        public static void Register(HttpConfiguration config)
        {
            // Rutas de Web API
            config.MapHttpAttributeRoutes();

            config.Routes.MapHttpRoute(
                name: "DefaultApi",
                routeTemplate: "api/{controller}/{id}",
                defaults: new { id = RouteParameter.Optional }
            );

            // Servicio REST + XML: XmlSerializer para respetar los nombres de las propiedades
            config.Formatters.XmlFormatter.UseXmlSerializer = true;
        }
    }
}