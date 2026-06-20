import { useState, useEffect } from 'react';
import * as XLSX from 'xlsx';
import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
import { saveAs } from 'file-saver';
import JSZip from 'jszip'; // <--- ¡Importamos la nueva librería para el ZIP!

function App() {
  const [excelData, setExcelData] = useState([]);
  const [archivoExcelNombre, setArchivoExcelNombre] = useState("");
  const [cargando, setCargando] = useState(false);
  const [progreso, setProgreso] = useState({ actual: 0, total: 0 });
  const [darkMode, setDarkMode] = useState(false);

  useEffect(() => {
    if (darkMode) {
      document.documentElement.classList.add('dark');
    } else {
      document.documentElement.classList.remove('dark');
    }
  }, [darkMode]);

  const obtenerValorColumna = (fila, palabraClave) => {
    const claveEncontrada = Object.keys(fila).find(key => 
      key.toLowerCase().replace(/\s+/g, '').includes(palabraClave.toLowerCase())
    );
    return claveEncontrada ? fila[claveEncontrada] : "";
  };

  const handleExcelUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;

    setArchivoExcelNombre(file.name);
    const reader = new FileReader();
    reader.onload = (event) => {
      const workbook = XLSX.read(event.target.result, { type: 'binary' });
      const sheetName = workbook.SheetNames[0];
      const data = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);
      setExcelData(data);
    };
    reader.readAsBinaryString(file);
  };

  const procesarYGenerarCartas = async () => {
    if (excelData.length === 0) {
      alert("Por favor, sube un archivo de Excel con datos primero.");
      return;
    }

    setCargando(true);
    setProgreso({ actual: 0, total: excelData.length });

    try {
      const respuesta = await fetch('/plantilla.docx');
      
      // Verificamos que realmente estemos leyendo el archivo de Word y no un HTML de error
      const tipoContenido = respuesta.headers.get("content-type");
      if (tipoContenido && tipoContenido.includes("text/html")) {
        throw new Error("No se encuentra 'plantilla.docx' en la carpeta public.");
      }

      if (!respuesta.ok) {
        throw new Error("No se pudo cargar la plantilla.");
      }
      
      const plantillaBuffer = await respuesta.arrayBuffer();

      const fechaActual = new Date();
      const dia = fechaActual.getDate();
      const meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
      const mes = meses[fechaActual.getMonth()];

      // Creamos la instancia del contenedor ZIP externo si hay más de una fila
      const zipContenedor = new JSZip();
      const esMasDeUno = excelData.length > 1;

      excelData.forEach((fila, index) => {
        try {
          const zipFila = new PizZip(plantillaBuffer);
          const doc = new Docxtemplater(zipFila, {
            paragraphLoop: true,
            linebreaks: true,
          });

          const nombresFormateados = obtenerValorColumna(fila, "nombre") || `Suscrito_${index + 1}`;

          const datosParaWord = {
            NOMBRES: nombresFormateados,
            DNI: obtenerValorColumna(fila, "doc") || obtenerValorColumna(fila, "numero") || "",
            EMPRESA: obtenerValorColumna(fila, "empresa") || "",
            RUC: obtenerValorColumna(fila, "ruc") || "20614009021",
            MONTO: obtenerValorColumna(fila, "monto") || obtenerValorColumna(fila, "aprobado") || "0",
            DIA: dia,
            MES: mes
          };

          doc.render(datosParaWord);

          const out = doc.getZip().generate({
            type: "blob",
            mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          });

          const nombreArchivo = `Autorizacion_${datosParaWord.NOMBRES.replace(/[/\\?%*:|"<>\s]+/g, '_')}.docx`;

          if (esMasDeUno) {
            // Si es más de uno, metemos el archivo generado dentro de nuestro ZIP virtual
            zipContenedor.file(nombreArchivo, out);
          } else {
            // Si es solo uno, lo descargamos directo para ahorrar tiempo
            saveAs(out, nombreArchivo);
          }
          
          setProgreso(prev => ({ ...prev, actual: index + 1 }));
        } catch (err) {
          console.error(`Error en la fila ${index + 1}:`, err);
        }
      });

      // Si acumulamos múltiples archivos en el ZIP, ahora procedemos a empaquetarlo y descargarlo
      if (esMasDeUno) {
        const zipFinalBlob = await zipContenedor.generateAsync({ type: "blob" });
        saveAs(zipFinalBlob, "Cartas_Generadas.zip");
      }

      alert(`¡Listo! Se han procesado ${excelData.length} registros con éxito.`);

    } catch (error) {
      console.error(error);
      alert(error.message || "Hubo un error al procesar los archivos.");
    } finally {
      setCargando(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 dark:bg-slate-900 flex items-center justify-center p-4 font-sans text-slate-800 dark:text-slate-200 transition-colors duration-300">
      
      <div className="bg-white dark:bg-slate-800 w-full max-w-xl rounded-2xl shadow-xl dark:shadow-2xl overflow-hidden border border-slate-200 dark:border-slate-700 transition-colors duration-300 relative">
        
        {/* Botón Switch de Modo Claro/Oscuro */}
        <button 
          onClick={() => setDarkMode(!darkMode)}
          className="absolute top-4 right-4 p-2 rounded-full bg-blue-700/20 hover:bg-blue-700/40 dark:bg-slate-800 dark:hover:bg-slate-700 text-white transition-all duration-200 z-10"
        >
          {darkMode ? (
            <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5 text-yellow-400" fill="none" viewBox="0 0 24 24" stroke="currentColor">
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 3v1m0 16v1m9-9h-1M4 12H3m15.364 6.364l-.707-.707M6.343 6.343l-.707-.707m12.728 0l-.707.707M6.343 17.657l-.707.707M16 12a4 4 0 11-8 0 4 4 0 018 0z" />
            </svg>
          ) : (
            <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5 text-blue-100" fill="none" viewBox="0 0 24 24" stroke="currentColor">
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M20.354 15.354A9 9 0 018.646 3.646 9.003 9.003 0 0012 21a9.003 9.003 0 008.354-5.646z" />
            </svg>
          )}
        </button>

        {/* Cabecera */}
        <div className="bg-blue-600 dark:bg-slate-950 p-6 text-center border-b border-transparent dark:border-slate-700 transition-colors duration-300">
          <h1 className="text-2xl font-bold tracking-wide text-white">
            Generador de Cartas
          </h1>
          <p className="text-blue-100 dark:text-slate-400 mt-2 text-sm">
            Sube tu Excel y obtén tus documentos listos en segundos.
          </p>
        </div>

        <div className="p-8 space-y-6">
          
          {/* Alerta Informativa */}
          <div className="bg-blue-50 dark:bg-blue-900/30 border-l-4 border-blue-500 p-4 rounded-r-lg text-sm text-blue-800 dark:text-blue-200 leading-relaxed shadow-sm transition-colors duration-300">
            La plantilla ya está configurada de fondo. Solo necesitas cargar tu base de datos y el sistema autocompletará los espacios por ti.
          </div>

          {/* Zona de Carga */}
          <div className="border-2 border-dashed border-slate-300 dark:border-slate-600 hover:border-blue-500 dark:hover:border-blue-500 rounded-xl p-6 transition-all bg-slate-50 hover:bg-slate-100 dark:bg-slate-900/50 dark:hover:bg-slate-900/80 text-center relative group">
            <input 
              type="file" 
              accept=".xlsx, .xls" 
              onChange={handleExcelUpload} 
              className="absolute inset-0 w-full h-full opacity-0 cursor-pointer z-10"
              disabled={cargando}
            />
            <div className="space-y-2 group-hover:scale-[1.02] transition-transform">
              <svg xmlns="http://www.w3.org/2000/svg" className="h-10 w-10 mx-auto text-slate-400 dark:text-slate-500 group-hover:text-blue-500 dark:group-hover:text-blue-400 transition-colors" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z" />
              </svg>
              <p className="text-sm font-semibold text-slate-600 dark:text-slate-300">
                {archivoExcelNombre ? archivoExcelNombre : "Haz clic aquí o arrastra tu archivo Excel"}
              </p>
              <p className="text-xs text-slate-500 dark:text-slate-500">Formatos soportados: .xlsx y .xls</p>
            </div>
          </div>

          {/* Confirmación de datos */}
          {excelData.length > 0 && !cargando && (
            <div className="bg-emerald-50 dark:bg-emerald-900/30 border border-emerald-200 dark:border-emerald-800 text-emerald-700 dark:text-emerald-300 text-sm p-3 rounded-lg flex items-center justify-between font-medium transition-colors duration-300">
              <span>Archivo cargado correctamente</span>
              <span className="bg-emerald-200 dark:bg-emerald-800/80 text-emerald-800 dark:text-emerald-200 px-2 py-0.5 rounded text-xs">
                {excelData.length} {excelData.length === 1 ? 'fila detectada' : 'filas detectadas'}
              </span>
            </div>
          )}

          {/* Barra de progreso */}
          {cargando && (
            <div className="space-y-2">
              <div className="w-full bg-slate-200 dark:bg-slate-700 rounded-full h-2.5 overflow-hidden transition-colors duration-300">
                <div 
                  className="bg-blue-600 dark:bg-blue-500 h-2.5 rounded-full transition-all duration-150 relative" 
                  style={{ width: `${(progreso.actual / progreso.total) * 100}%` }}
                >
                  <div className="absolute inset-0 bg-white/20 animate-pulse"></div>
                </div>
              </div>
              <p className="text-xs text-center text-slate-500 dark:text-slate-400 font-medium">
                {excelData.length > 1 ? 'Comprimiendo documentos: ' : 'Generando documento: '} 
                {progreso.actual} de {progreso.total}
              </p>
            </div>
          )}

          {/* Botón */}
          <button 
            onClick={procesarYGenerarCartas}
            disabled={cargando || excelData.length === 0}
            className={`w-full font-semibold py-3 px-4 rounded-xl transition-all duration-200 shadow-md flex justify-center items-center gap-2 text-white
              ${cargando || excelData.length === 0 
                ? 'bg-slate-300 dark:bg-slate-700 text-slate-500 dark:text-slate-500 shadow-none cursor-not-allowed' 
                : 'bg-blue-600 hover:bg-blue-700 dark:bg-blue-600 dark:hover:bg-blue-500 dark:hover:shadow-blue-500/20 active:scale-[0.99]'}`}
          >
            {cargando ? (
              <>
                <svg className="animate-spin h-5 w-5 text-white/70" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24">
                  <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4"></circle>
                  <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z"></path>
                </svg>
                {excelData.length > 1 ? 'Creando ZIP...' : 'Procesando...'}
              </>
            ) : (
              <>
                <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5" viewBox="0 0 20 20" fill="currentColor">
                  <path fillRule="evenodd" d="M3 17a1 1 0 011-1h12a1 1 0 110 2H4a1 1 0 01-1-1zm3.293-7.707a1 1 0 011.414 0L9 10.586V3a1 1 0 112 0v7.586l1.293-1.293a1 1 0 111.414 1.414l-3 3a1 1 0 01-1.414 0l-3-3a1 1 0 010-1.414z" clipRule="evenodd" />
                </svg>
                {excelData.length > 1 ? 'Generar y Descargar ZIP' : 'Generar Carta'}
              </>
            )}
          </button>
          
        </div>
      </div>
    </div>
  );
}

export default App;