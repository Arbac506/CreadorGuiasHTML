using System;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.RegularExpressions;

namespace CreadorGuiasHTML
{
    class Program
    {
        static void Main(string[] args)
        {
            Console.OutputEncoding = Encoding.UTF8;

            //Rutas de archivos
            string rutaDocx = Path.Combine(AppContext.BaseDirectory, @"..\..\..\EntradasDocx\NuevaGuia.docx"); //Origen docx
            string rutaPlantilla = Path.Combine(AppContext.BaseDirectory, @"..\..\..\PlantillaHTML\plantillaBase1.html");//Plantilla HTML
            string rutaSalida = Path.Combine(AppContext.BaseDirectory, @"..\..\..\SalidaHTML\");//SalidaHTML

            //Veifica existencia del archivo de entrada
            Console.WriteLine("Verificando la existencia del archivo de entrada..... ");
            if (!verificarExistenciaDocumento(rutaDocx))
            {
                Console.WriteLine("❌ No se encontró el archivo de entrada: " + rutaDocx);
                return;
            }

            //Verifica existencia de la plantilla
            Console.WriteLine("Verificando la existencia de la plantilla html..... ");
            if (!verificarExistenciaDocumento(rutaPlantilla))
            {
                Console.WriteLine("❌ No se encontró la plantilla HTML");
                return;
            }

            //Abre el documento y obtiene el cuerpo que es donde está el téxto
            var doc = WordprocessingDocument.Open(rutaDocx, false);
            var cuerpo = doc.MainDocumentPart.Document.Body;

            // Extraer secciones
            List<Paragraph> titulo = ExtraerParrafos(cuerpo, "Título", "FinTítulo");
            List<Paragraph> descripcion = ExtraerParrafos(cuerpo, "Descripción", "FinDescripción");
            List<Paragraph> pasos = ExtraerParrafos(cuerpo, "Pasos", "FinPasos");
            List<Paragraph> video = ExtraerParrafos(cuerpo, "Video", "FinVideo");
            List<Paragraph> consejos = ExtraerParrafos(cuerpo, "Consejos", "FinConsejos");
            List<Paragraph> glosario = ExtraerParrafos(cuerpo, "Glosario", "FinGlosario");

            //Tomamos el HTML creado como base
            string htmlBase = File.ReadAllText(rutaPlantilla, Encoding.UTF8);

            string tituloGuia = string.Concat(titulo[0].Descendants<Text>().Select(t => t.Text)).Trim();
            tituloGuia = formatearTitulo(tituloGuia);

            rutaSalida = rutaSalida + tituloGuia.Replace(" ", "") + ".html";

            //Remplazos de texto.
                        string htmlFinal = htmlBase;

            htmlFinal = consejos.Count() > 0 ? htmlFinal.Replace("[glosario]", formatearParrafos(glosario)) : htmlFinal.Replace(@"<section class=""guia""><h2>Glosario</h2>[glosario]</section>", "");

            htmlFinal = consejos.Count() > 0 ? htmlFinal.Replace("[consejos]", formatearListas(consejos)) : htmlFinal.Replace(@"<section class=""tips""><h2>Consejos</h2><ul>[consejos]</ul></section>", "");

            htmlFinal = video.Count() > 0 ? htmlFinal.Replace("[nombreVideo.mp4]", formatearTexto(video[0])) : htmlFinal.Replace("[nombreVideo.mp4]", "");

             htmlFinal = htmlFinal
                .Replace("[tituloManual]", tituloGuia + ".")
                .Replace("[tituloManualMinuscula]", tituloGuia.ToLower())
                .Replace("[descripcionManual]", formatearTexto(descripcion[0]))
                .Replace("[pasoAPaso]", formatearListas(pasos));

            //Directory.CreateDirectory("Salidas");
            File.WriteAllText(rutaSalida, htmlFinal, Encoding.UTF8);

            Console.WriteLine("✅ Guía generada correctamente en: " + rutaSalida);
        }

        /// <summary>
        /// Este metodo extrae los parrafos de las diferentes secciones
        /// </summary>
        /// <param name="doc">El cuerpo del documento donde está el texto que se va a formatear</param>
        /// <param name="etiquetaInicio">Etiqueta que marca el inicio de la sección</param>
        /// <param name="etiquetaFin">Etiqueta que marca el final del la sección</param>
        /// <returns></returns>
        static List<Paragraph> ExtraerParrafos(Body doc, string etiquetaInicio, string etiquetaFin)
        { 
            List<Paragraph> parrafos = new List<Paragraph>();
            bool parrafoRequerido = false;

            foreach (Paragraph p in doc.Elements<Paragraph>()) 
            {
                string texto = formatearTexto(p);
                
                if (texto == etiquetaFin) break;

                if(parrafoRequerido) parrafos.Add(p);

                if (texto == etiquetaInicio) parrafoRequerido = true;
            }

            return parrafos;
        }

        /// <summary>
        /// Método que toma una lista de párrafos y les da formatos de listas html
        /// </summary>
        /// <param name="parrafos">Lista de párrafos a formatear</param>
        /// <returns>Texto con implepmentación de lista html respetando las gerarquías</returns>
        static string formatearListas(List<Paragraph> parrafos)
        {
            string textoFormateado = string.Empty;
            int nivelActual = 0;
            bool primeraPasada = true;


            foreach (var p in parrafos)
            {
                //Extrae el texto de un párrafo concatenando cada una de sus partes
                string textoParrafo = formatearTexto(p);

                //Obtiene las propiedades de un párrafo
                var pPr = p.Elements<ParagraphProperties>().FirstOrDefault();
                var numPr = pPr?.Elements<NumberingProperties>().FirstOrDefault();
                var level = pPr is not null? numPr.Elements<NumberingLevelReference>().FirstOrDefault()?.Val?.Value : 0;

                //Lógica para cierre de etiquetas y apertura por niveles.
                if (level == nivelActual && !primeraPasada) textoFormateado = textoFormateado + "</li>";
                else if (level > nivelActual)
                {
                    textoFormateado = textoFormateado + "<ul>";
                    nivelActual += 1;
                }
                else if (level < nivelActual)
                {
                    textoFormateado = textoFormateado + "</li></ul></li>";
                    nivelActual -= 1;
                    
                    while (level < nivelActual)
                    {
                        textoFormateado = textoFormateado + "</ul></li>";
                        nivelActual -= 1;
                    }
                }

                //agrega el texto del párrafo
                textoFormateado = textoFormateado + "<li>" + textoParrafo;

                primeraPasada = false;
            }

            //Cierres finales de etiquetas
            textoFormateado = textoFormateado + "</li>";
            while (nivelActual > 0)
            {
                textoFormateado = textoFormateado + "</ul></li>";
                nivelActual -= 1;
            }

            //retorno de texto con el formato de las etiquetas.
            return textoFormateado;
        }

        /// <summary>
        /// Metodo que toma una lista de párrafos y les da formato html.
        /// </summary>
        /// <param name="parrafos">Lista de párraos a formatear</param>
        /// <returns>Texto plano con etiquetas html para párrafos</returns>
        static string formatearParrafos(List<Paragraph> parrafos)
        { 
            string textoFormateado = string.Empty;

            foreach (Paragraph p in parrafos) 
            {
                textoFormateado = textoFormateado + "<p>" + formatearTexto(p) + "</p>";
            }

            return textoFormateado;
        }

        /// <summary>
        /// Metodo que verifica la existencia de un documento por su ruta relativa
        /// </summary>
        /// <param name="ruta">Ruta relativa del documento</param>
        /// <returns>Verdadero en caso de existir, falso en caso contrario</returns>
        static bool verificarExistenciaDocumento(string ruta)
        {
            Console.WriteLine(Path.GetFullPath(ruta));
            return File.Exists(ruta);
        }

        /// <summary>
        /// Elimina el punto final si existe y pone solo la primera letra en mayuscula
        /// </summary>
        /// <param name="titulo">Texto original</param>
        /// <returns>Texto formateado</returns>
        static string formatearTitulo(string titulo)
        {
            titulo = titulo.Trim();
            if (titulo.EndsWith(".")) titulo = titulo.Substring(0, titulo.Length - 1);
            return char.ToUpper(titulo[0]) + titulo.Substring(1).ToLower();
        }

        /// <summary>
        /// Da formato a un texto respetando las negritas e insertando íconos y creando referencia a otros archivos
        /// </summary>
        /// <param name="parrafo">Parrafo al que se le extraerá el texto</param>
        /// <returns>Una cadena de texto con el formato html</returns>
        static string formatearTexto(Paragraph parrafo)
        {
            string textoFormateado = string.Empty;

            var runs = parrafo.Descendants<Run>();

            foreach (Run run in runs)
            {
                var prop = run.RunProperties;
                bool esNegrita = prop?.Bold != null;

                textoFormateado += esNegrita ? "<strong>" + run.InnerText + "</strong>" : run.InnerText;
            }

            return formatearIconos(textoFormateado.Trim());
        }

        /// <summary>
        /// Método encargado de dar formato de icono html al texto
        /// </summary>
        /// <param name="texto">Texto a dar formato</param>
        /// <returns>Téxto ocn formato de ícono</returns>
        static string formatearIconos(string texto)
        {
            string textoFormateado = string.Empty;
            string patron = @"<fa-([a-z0-9\-]+)>";

            bool coincidencia = true;

            while (coincidencia) 
            {
                Match match = Regex.Match(texto, patron);
                if (!match.Success)
                {
                    coincidencia = false;
                    break;
                }
                string icono = match.Value.Substring(1, match.Value.Length - 2);

                texto = texto.Replace(match.Value, @"<i class=""fa " + icono + @"""></i>" );
            }
            return texto;
        }
    }
}