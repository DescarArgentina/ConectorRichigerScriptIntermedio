using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing.Ranges;
using PruebaArbol;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Xml.Linq;
using System.Xml;
using DataRow = PruebaArbol.DataRow;
using System.IO;
using System.Linq;

namespace crucia
{
    public static class Utilidades
    {
        public static void EscribirEnLog(string mensaje)
        {
            // La ruta del log sigue hardcodeada (revisar)
            string rutaLog = "C:\\DescarConector\\Intermedio_log.txt";

            try
            {
                File.AppendAllText(rutaLog, $"{DateTime.Now} - {mensaje}{Environment.NewLine}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error al escribir en eeeeeeeel log: {ex.Message}");
            }
        }

        public static void LimpiarCarpeta(string rutaCarpeta)
        {
            try
            {
                // Asegura que la carpeta de destino exista
                if (!Directory.Exists(rutaCarpeta))
                {
                    Directory.CreateDirectory(rutaCarpeta);
                    Utilidades.EscribirEnLog($"La carpeta de salida {rutaCarpeta} no exist�a y fue creada.");
                }

                // Limpia el contenido
                foreach (string archivo in Directory.GetFiles(rutaCarpeta))
                {
                    File.Delete(archivo);
                }
                Utilidades.EscribirEnLog($"Carpeta de salida {rutaCarpeta} limpiada con �xito.");
            }
            catch (Exception ex)
            {
                Utilidades.EscribirEnLog($"Error al limpiar o crear la carpeta de salida {rutaCarpeta}: {ex.Message}");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            Utilidades.EscribirEnLog("\n\n----------------------------------------------------------------------------------------------------------------------------------\n\n");

            // 1. VALIDACI�N Y OBTENCI�N DE PAR�METROS
            if (args.Length < 2) // Solo se requieren 2 argumentos ahora
            {
                Utilidades.EscribirEnLog("ERROR: Se requieren dos argumentos:\n1) Ruta del XML de entrada (MBOM)\n2) Ruta de la carpeta de salida (XMLs BOPs).");
                return;
            }

            // Argumento 1: Ruta del archivo XML de entrada (MBOM)
            string archivo = args[0];

            // Argumento 2: Ruta de la carpeta de salida de los XMLs (AllXmls)
            string allXmlsPath = args[1];

            // Aseguramos que la ruta de carpeta termine con un separador
            if (!allXmlsPath.EndsWith(Path.DirectorySeparatorChar.ToString()))
            {
                allXmlsPath += Path.DirectorySeparatorChar;
            }

            if (!File.Exists(archivo))
            {
                Utilidades.EscribirEnLog($"ERROR: El archivo XML de entrada no se encontr� en la ruta especificada: {archivo}");
                return;
            }

            // Rutas base: los .bat se generan dentro de la carpeta M-BOM (padre de BOP_Pendientes)
            string directoryBat = Path.GetDirectoryName(allXmlsPath.TrimEnd(Path.DirectorySeparatorChar)) ?? "C:\\DescarConector";
            string baseBatName = "script_export_";
            const int NUM_BATCH_FILES = 10; // N�mero de archivos .bat para paralelizaci�n

            // Crear un objeto XDocument y cargar el contenido desde el archivo
            XDocument xdoc = XDocument.Load(archivo);

            // Base para la configuraci�n de Teamcenter en el .bat
            string tcConfigContent =
"@echo off\r\n" +
"cd /d \"C:\\Siemens\\Teamcenter2412\\tc_menu\"\r\n" +
"call \"C:\\Siemens\\Teamcenter2412\\tc_menu\\config1.bat\"\r\n";

            // Limpiar la carpeta de destino de los XMLs antes de empezar la exportaci�n
            Utilidades.LimpiarCarpeta(allXmlsPath);

            // Lista para almacenar todos los comandos de exportaci�n generados
            List<string> exportCommands = new List<string>();



            // 1. Obtener todos los elementos Product (incluyendo el ra�z de la MBOM)
            var allProductElements = xdoc.Descendants("{http://www.plmxml.org/Schemas/PLMXMLSchema}Product");

            // 2. Usar un HashSet para garantizar la unicidad y evitar procesar duplicados
            var uniqueProductsToExport = new HashSet<(string productId, string subType)>();

            foreach (XElement productElement in allProductElements)
            {
                string productId = productElement.Attribute("productId")?.Value;
                string subtype = productElement.Attribute("subType")?.Value;

                if (!string.IsNullOrEmpty(productId))
                {
                    uniqueProductsToExport.Add((productId, subtype));
                }
            }

            // 3. Generar los comandos de exportaci�n a partir de los items �nicos
            foreach (var productInfo in uniqueProductsToExport)
            {
                string productId = productInfo.productId;
                string subtype = productInfo.subType;
                string itemToExport = "";

                // Aplicar la l�gica de transformaci�n del ID
                if (subtype == "Ric4_Pieza")
                {
                    itemToExport = "P-" + productId;
                }
                else if (subtype == "Ric4_SubCon")
                {
                    if (productId.StartsWith('E'))
                    {
                        itemToExport = "P-" + productId.Substring(1);
                    }
                    else
                    {
                        itemToExport = "P-" + productId;
                    }
                }
                else if (subtype == "Ric4_MBOM")
                {
                    itemToExport = "P-" + productId.Substring(2); // saca el "M-" inicial
                }

                if (!string.IsNullOrEmpty(itemToExport))
                {
                    // Usa la ruta parametrizada para la salida de los XMLs
                    string command = $"\r\nplmxml_export -u=infodba -p=infodba -g=dba -item={itemToExport} -rev_rule=\"Latest Working\" -export_bom=yes -transfermode=ConfiguredDataExportDefault -xml_file=\"{allXmlsPath}{itemToExport}.xml\"";
                    exportCommands.Add(command);
                }
            }

            Utilidades.EscribirEnLog($"Se encontraron {uniqueProductsToExport.Count} �tems �nicos (incluyendo el padre) para exportar.");


            Utilidades.EscribirEnLog($"Se generaron {exportCommands.Count} comandos de exportaci�n para distribuir en {NUM_BATCH_FILES} archivos.");

            List<Process> runningProcesses = new List<Process>();

            for (int i = 0; i < NUM_BATCH_FILES; i++)
            {
                string batFileName = $"{baseBatName}{i + 1}.bat";
                string rutaBat = Path.Combine(directoryBat, batFileName);
                string contenidoBat = tcConfigContent;

                // Distribuci�n equitativa: Asignar al bat 'i' los comandos 'i', 'i+N', 'i+2N', etc.
                for (int j = i; j < exportCommands.Count; j += NUM_BATCH_FILES)
                {
                    contenidoBat += exportCommands[j];
                }

                contenidoBat += "\nexit";

                // Escribir el contenido en el nuevo archivo .bat
                File.WriteAllText(rutaBat, contenidoBat);
                Utilidades.EscribirEnLog($"Archivo {batFileName} creado. Comandos asignados: {exportCommands.Count / NUM_BATCH_FILES + (i < exportCommands.Count % NUM_BATCH_FILES ? 1 : 0)}");


                // 3. EJECUCI�N PARALELA DE CADA BATCH FILE
                var ProcesosStarInfo = new ProcessStartInfo();
                ProcesosStarInfo.FileName = rutaBat;
                ProcesosStarInfo.WorkingDirectory = directoryBat;
                ProcesosStarInfo.UseShellExecute = false;
                ProcesosStarInfo.RedirectStandardOutput = true;

                var proceso = new Process();
                proceso.StartInfo = ProcesosStarInfo;
                proceso.EnableRaisingEvents = true;

                // Manejo de la salida est�ndar (cada proceso tendr� su log)
                proceso.OutputDataReceived += (sender, e) =>
                {
                    if (e.Data != null)
                    {
                        Utilidades.EscribirEnLog($"[{batFileName}] Salida del proceso: {e.Data}");
                    }
                };

                proceso.Start();
                proceso.BeginOutputReadLine();
                runningProcesses.Add(proceso);
            }

            // 4. ESPERAR A QUE TODOS LOS PROCESOS TERMINEN
            foreach (var proceso in runningProcesses)
            {
                proceso.WaitForExit();
                Utilidades.EscribirEnLog($"Proceso {proceso.StartInfo.FileName} ha terminado con c�digo {proceso.ExitCode}.");
            }

            Utilidades.EscribirEnLog("Todos los procesos de exportaci�n paralelos han finalizado.");


        }


        // --------------------------------------------- Metodos no utilizados por el Main() (Carga en Base de datos de BOP) ---------------------------------------------


        static bool ParseNode(XmlNode node, Dictionary<string, List<DataRow>> groupedDataRows, string parentNodeName = "")
        {
            // Crear una lista de nombres de nodos a ignorar
            var listaIgnorados = new List<string> { "ApplicationRef", "AssociatedDataSet", "AttributeContext", "DataSet",
                                                     "ExternalFile", "Folder", "InstanceGraph", "ProductDef", "ProductInstance",
                                                     "ProductRevisionView", "RevisionRule", "Site", "Transform", "View" };
            try
            {
                if (node.NodeType == XmlNodeType.Element && !listaIgnorados.Contains(node.Name))
                {
                    string nodeName = node.Name;

                    DataRow dataRow = new DataRow();
                    dataRow.NombreNodo = nodeName;


                    dataRow.Atributos = new List<string>();

                    foreach (XmlAttribute attribute in node.Attributes)
                    {
                        dataRow.Atributos.Add(attribute.Name);
                    }

                    dataRow.XmlNode = node;
                    string tableName = GetTableName(nodeName, dataRow.Atributos, parentNodeName);

                    if (!groupedDataRows.ContainsKey(tableName))
                    {
                        groupedDataRows[tableName] = new List<DataRow>();
                    }
                    groupedDataRows[tableName].Add(dataRow);

                    foreach (XmlNode childNode in node.ChildNodes)
                    {
                        ParseNode(childNode, groupedDataRows, nodeName); //recursividad
                    }
                    return true;
                }
                return false;
            }
            catch (Exception ea)
            {
                Utilidades.EscribirEnLog("Excepcion controlada en el metodo ParseNode: " + ea.Message);
                return false;
            }

        }

        static string GetTableName(string nodeName, List<string> attributes, string parentNodeName)
        {
            string tableName = nodeName;
            if (!attributes.Contains("id") && tableName != "PLMXML")
            {

                tableName = $"{nodeName}_{parentNodeName}";
            }
            return tableName;
        }




        
    }


}
