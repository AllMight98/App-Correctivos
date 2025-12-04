import React, { useState, useMemo, useEffect } from 'react';
import { LineChart, Line, BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, PieChart, Pie, Cell } from 'recharts';
import { Upload, FileSpreadsheet, BarChart2, Calendar, Users, AlertCircle, CheckCircle, Wrench, MapPin, Loader } from 'lucide-react';
// Importación de XLSX eliminada, ahora se carga globalmente a través de un script en el HTML que envuelve a React

// --- CONFIGURACIÓN DE INGENIEROS ---
const INTERNAL_ENGINEERS = [
  "JUAN FLORES",
  "ERICK CARDENAS",
  "MIGUEL MATA",
  "LUCERO RUELAS",
  "IUREN GALLEGOS",
  "AMY RODRÍGUEZ",
  "AMY RODRIGUEZ", // Variante sin acento por si acaso
  "JAQUELINE GRANADOS",
  "JUDITH LUEVANO"
];

// Mapa para normalizar nombres (ej: errores comunes o alias)
const NAME_NORMALIZATION = {
  "JUDIT LUEVANO": "JUDITH LUEVANO"
};

const App = () => {
  const [step, setStep] = useState(1); // 1: Upload, 2: Map Columns, 3: Dashboard
  const [rawData, setRawData] = useState([]);
  const [columns, setColumns] = useState([]);
  const [fileName, setFileName] = useState("");
  const [isLoading, setIsLoading] = useState(false);
  
  // Estado para el mapeo de columnas
  const [columnMapping, setColumnMapping] = useState({
    date: '',
    engineer: '',
    equipment: '',
    area: ''
  });

  // Carga dinámica de la librería XLSX si no está disponible (para entornos de un solo archivo)
  useEffect(() => {
    // Si XLSX ya está en el objeto global (window), no hacemos nada
    if (window.XLSX) return;

    const script = document.createElement('script');
    script.src = 'https://unpkg.com/xlsx/dist/xlsx.full.min.js';
    script.onload = () => console.log('XLSX library loaded successfully.');
    script.onerror = () => console.error('Error loading XLSX library.');
    document.head.appendChild(script);

    return () => {
      document.head.removeChild(script);
    };
  }, []);


  // --- 1. MANEJO DE CARGA DE ARCHIVO ---
  const handleFileUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;

    if (!window.XLSX) {
      alert("La librería XLSX aún no está cargada. Por favor, espera un momento e inténtalo de nuevo.");
      return;
    }

    setIsLoading(true);
    setFileName(file.name);

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target.result;
        // Usamos window.XLSX ya que se carga globalmente
        const wb = window.XLSX.read(bstr, { type: 'binary', cellDates: true, dateNF: 'yyyy-mm-dd' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        // Forzar la conversión de fechas a formato ISO para un procesamiento más fácil en JS
        const data = window.XLSX.utils.sheet_to_json(ws, { 
            defval: "", 
            raw: false, // Importante para manejar fechas como strings formateados
            dateNF: "YYYY-MM-DD" // Formato de fecha para la salida JSON
        });

        if (data.length > 0) {
          setRawData(data);
          setColumns(Object.keys(data[0]));
          setStep(2); // Pasar al mapeo
        } else {
          console.error("No se encontraron datos en la hoja de cálculo.");
        }
      } catch (error) {
        console.error("Error al procesar el archivo:", error);
      } finally {
        setIsLoading(false);
      }
    };
    reader.readAsBinaryString(file);
  };

  // --- 2. LÓGICA DE ANÁLISIS DE DATOS ---
  const stats = useMemo(() => {
    if (step !== 3 || rawData.length === 0) return null;

    let totalCorrectives = 0;
    const monthlyCounts = {};
    const equipmentCounts = {};
    const areaCounts = {};
    const engineerTypeCounts = { internal: 0, external: 0 };
    
    rawData.forEach(row => {
      // 1. Obtener valores usando el mapeo
      const dateKey = columnMapping.date;
      const engineerKey = columnMapping.engineer;
      const equipmentKey = columnMapping.equipment;
      const areaKey = columnMapping.area;

      let dateVal = row[dateKey];
      let engineerVal = String(row[engineerKey] || "").toUpperCase().trim();
      const equipmentVal = String(row[equipmentKey] || "N/A").trim();
      const areaVal = String(row[areaKey] || "Sin Área").trim();

      // Normalización de nombre
      if (NAME_NORMALIZATION[engineerVal]) {
        engineerVal = NAME_NORMALIZATION[engineerVal];
      }

      // Si no hay fecha o ingeniero, saltamos (limpieza básica)
      if (!dateVal) return;

      totalCorrectives++;

      // 2. Procesar Fecha (Ahora debería ser un string 'YYYY-MM-DD' gracias a la configuración de XLSX)
      let dateObj = new Date(dateVal);
      
      // Formato Mes-Año (YYYY-MM para ordenar, luego formatear)
      if (!isNaN(dateObj) && dateObj.getFullYear() > 1900) { // Validación de fecha básica
        const monthKey = dateObj.toISOString().slice(0, 7); // "2023-11"
        monthlyCounts[monthKey] = (monthlyCounts[monthKey] || 0) + 1;
      }

      // 3. Conteos por Equipo y Área
      equipmentCounts[equipmentVal] = (equipmentCounts[equipmentVal] || 0) + 1;
      areaCounts[areaVal] = (areaCounts[areaVal] || 0) + 1;

      // 4. Ingenieros Internos vs Externos
      if (engineerVal) {
        if (INTERNAL_ENGINEERS.includes(engineerVal)) {
          engineerTypeCounts.internal++;
        } else {
          engineerTypeCounts.external++;
        }
      }
    });

    // --- PROCESAMIENTO FINAL PARA GRÁFICAS ---

    // Meses
    const monthlyData = Object.keys(monthlyCounts).sort().map(key => {
      const [year, month] = key.split('-');
      const monthNames = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"];
      return {
        fullKey: key,
        name: `${monthNames[parseInt(month) - 1]} ${year}`,
        cantidad: monthlyCounts[key]
      };
    });

    // Mes con mayor cantidad
    const topMonth = monthlyData.reduce((prev, current) => (prev.cantidad > current.cantidad) ? prev : current, { name: "N/A", cantidad: 0 });

    // Equipos (Top 10)
    const equipmentData = Object.entries(equipmentCounts)
      .map(([name, count]) => ({ name, count }))
      .sort((a, b) => b.count - a.count)
      .slice(0, 10);
    
    const topEquipment = equipmentData.length > 0 ? equipmentData[0] : { name: "N/A", count: 0 };

    // Áreas (Top 10)
    const areaData = Object.entries(areaCounts)
      .map(([name, count]) => ({ name, count }))
      .sort((a, b) => b.count - a.count)
      .slice(0, 10);

    const topArea = areaData.length > 0 ? areaData[0] : { name: "N/A", count: 0 };

    // Ingenieros Data
    const engineerData = [
      { name: 'Internos', value: engineerTypeCounts.internal },
      { name: 'Externos', value: engineerTypeCounts.external },
    ];

    return {
      totalCorrectives,
      monthlyData,
      topMonth,
      equipmentData,
      topEquipment,
      areaData,
      topArea,
      engineerData,
    };

  }, [step, rawData, columnMapping]);

  // Colores para gráficas
  const COLORS = ['#3B82F6', '#EF4444', '#10B981', '#F59E0B'];

  // --- RENDERIZADO ---

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 font-sans p-4 md:p-8">
      <div className="max-w-7xl mx-auto space-y-8">
        
        {/* Header */}
        <header className="bg-white p-6 rounded-xl shadow-sm border border-slate-200 flex flex-col md:flex-row justify-between items-center gap-4">
          <div className="flex items-center gap-3">
            <div className="bg-blue-600 p-2 rounded-lg">
              <BarChart2 className="text-white w-6 h-6" />
            </div>
            <div>
              <h1 className="text-2xl font-bold text-slate-900">Dashboard de Correctivos</h1>
              <p className="text-sm text-slate-500">Análisis inteligente de mantenimiento</p>
            </div>
          </div>
          {(step === 3 || step === 2) && (
             <button 
               onClick={() => { setStep(1); setFileName(""); setRawData([]); setColumnMapping({ date: '', engineer: '', equipment: '', area: '' }); }}
               className="flex items-center gap-2 text-sm text-blue-600 hover:text-blue-800 font-medium bg-blue-50 px-4 py-2 rounded-lg transition"
             >
               <FileSpreadsheet className="w-4 h-4" />
               Subir otro archivo
             </button>
          )}
        </header>

        {/* STEP 1: UPLOAD & LOADING */}
        {step === 1 && (
          <div className="flex flex-col items-center justify-center h-96 bg-white border-2 border-dashed border-slate-300 rounded-xl hover:border-blue-500 transition-colors group relative">
            {isLoading ? (
              <div className="flex flex-col items-center">
                <Loader className="w-8 h-8 text-blue-600 animate-spin" />
                <p className="text-slate-700 mt-4">Procesando archivo...</p>
              </div>
            ) : (
              <>
                <input 
                  type="file" 
                  accept=".xlsx, .xls" 
                  onChange={handleFileUpload}
                  className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
                />
                <div className="bg-blue-50 p-4 rounded-full mb-4 group-hover:bg-blue-100 transition">
                  <Upload className="w-8 h-8 text-blue-600" />
                </div>
                <h3 className="text-xl font-semibold text-slate-700">Carga tu archivo Excel</h3>
                <p className="text-slate-500 mt-2 text-center max-w-sm">
                  Arrastra tu reporte de correctivos aquí (.xlsx)
                </p>
              </>
            )}
          </div>
        )}

        {/* STEP 2: COLUMN MAPPING */}
        {step === 2 && (
          <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-200 max-w-2xl mx-auto">
            <h2 className="text-xl font-bold mb-6 flex items-center gap-2">
              <CheckCircle className="text-blue-600" />
              Configurar Columnas
            </h2>
            <p className="mb-6 text-slate-600">Archivo "{fileName}" cargado. Identifica qué columna corresponde a cada dato:</p>
            
            <div className="space-y-4">
              {[
                { label: 'Columna de Fecha (para la Tendencia Mensual)', key: 'date', icon: Calendar },
                { label: 'Columna de Equipo (para Top Equipos)', key: 'equipment', icon: Wrench },
                { label: 'Columna de Área (para Top Áreas)', key: 'area', icon: MapPin },
                { label: 'Columna de Ingeniero/Técnico (para Internos/Externos)', key: 'engineer', icon: Users },
              ].map((field) => (
                <div key={field.key}>
                  <label className="block text-sm font-medium text-slate-700 mb-1 flex items-center gap-2">
                    <field.icon className="w-4 h-4 text-slate-400" /> {field.label}
                  </label>
                  <select
                    className="w-full p-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500 outline-none"
                    value={columnMapping[field.key]}
                    onChange={(e) => setColumnMapping({...columnMapping, [field.key]: e.target.value})}
                  >
                    <option value="">-- Selecciona una columna --</option>
                    {columns.map(col => (
                      <option key={col} value={col}>{col}</option>
                    ))}
                  </select>
                </div>
              ))}
            </div>

            <button
              disabled={!columnMapping.date || !columnMapping.engineer || !columnMapping.equipment || !columnMapping.area}
              onClick={() => setStep(3)}
              className="mt-8 w-full bg-blue-600 hover:bg-blue-700 text-white font-bold py-3 rounded-xl disabled:opacity-50 disabled:cursor-not-allowed transition"
            >
              Generar Análisis
            </button>
          </div>
        )}

        {/* STEP 3: DASHBOARD */}
        {step === 3 && stats && (
          <div className="animate-fade-in space-y-8">
            
            {/* Título de Archivo */}
            <p className="text-sm text-slate-500 italic">Analizando datos de: <span className="font-semibold text-slate-700">{fileName}</span></p>

            {/* KPI Cards */}
            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
              
              <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-100">
                <div className="flex justify-between items-start mb-4">
                  <div>
                    <p className="text-sm font-medium text-slate-500">Total Correctivos</p>
                    <h3 className="text-3xl font-bold text-slate-800 mt-1">{stats.totalCorrectives}</h3>
                  </div>
                  <div className="bg-blue-100 p-2 rounded-lg">
                    <AlertCircle className="w-5 h-5 text-blue-600" />
                  </div>
                </div>
                <div className="text-xs text-slate-400">Total de registros analizados</div>
              </div>

              <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-100">
                <div className="flex justify-between items-start mb-4">
                  <div>
                    <p className="text-sm font-medium text-slate-500">Mes con Más Fallas</p>
                    <h3 className="text-xl font-bold text-slate-800 mt-1">{stats.topMonth.name}</h3>
                  </div>
                  <div className="bg-red-100 p-2 rounded-lg">
                    <Calendar className="w-5 h-5 text-red-600" />
                  </div>
                </div>
                <div className="text-xs font-medium text-red-500">
                  {stats.topMonth.cantidad} correctivos
                </div>
              </div>

              <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-100">
                <div className="flex justify-between items-start mb-4">
                  <div>
                    <p className="text-sm font-medium text-slate-500">Equipo Crítico</p>
                    <h3 className="text-xl font-bold text-slate-800 mt-1 truncate max-w-[150px]" title={stats.topEquipment.name}>
                      {stats.topEquipment.name}
                    </h3>
                  </div>
                  <div className="bg-orange-100 p-2 rounded-lg">
                    <Wrench className="w-5 h-5 text-orange-600" />
                  </div>
                </div>
                <div className="text-xs font-medium text-orange-500">
                  {stats.topEquipment.count} correctivos
                </div>
              </div>

              <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-100">
                <div className="flex justify-between items-start mb-4">
                  <div>
                    <p className="text-sm font-medium text-slate-500">Área Crítica</p>
                    <h3 className="text-xl font-bold text-slate-800 mt-1 truncate max-w-[150px]" title={stats.topArea.name}>
                      {stats.topArea.name}
                    </h3>
                  </div>
                  <div className="bg-purple-100 p-2 rounded-lg">
                    <MapPin className="w-5 h-5 text-purple-600" />
                  </div>
                </div>
                <div className="text-xs font-medium text-purple-500">
                  {stats.topArea.count} correctivos
                </div>
              </div>
            </div>

            {/* Charts Section 1 */}
            <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
              
              {/* Trend Chart (Large) */}
              <div className="lg:col-span-2 bg-white p-6 rounded-xl shadow-sm border border-slate-100">
                <h3 className="text-lg font-bold text-slate-800 mb-6">Tendencia de Correctivos por Mes</h3>
                <div className="h-80">
                  <ResponsiveContainer width="100%" height="100%">
                    <LineChart data={stats.monthlyData}>
                      <CartesianGrid strokeDasharray="3 3" vertical={false} />
                      <XAxis dataKey="name" axisLine={false} tickLine={false} dy={10} />
                      <YAxis axisLine={false} tickLine={false} />
                      <Tooltip contentStyle={{ borderRadius: '8px', border: 'none', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)' }} />
                      <Legend />
                      <Line type="monotone" dataKey="cantidad" name="Correctivos" stroke="#3B82F6" strokeWidth={3} dot={{ r: 4 }} activeDot={{ r: 8 }} />
                    </LineChart>
                  </ResponsiveContainer>
                </div>
              </div>

              {/* Internal vs External Pie */}
              <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-100">
                <h3 className="text-lg font-bold text-slate-800 mb-6">Correctivos por Ingenieros Internos vs Externos</h3>
                <div className="h-64">
                  <ResponsiveContainer width="100%" height="100%">
                    <PieChart>
                      <Pie
                        data={stats.engineerData}
                        cx="50%"
                        cy="50%"
                        innerRadius={60}
                        outerRadius={80}
                        paddingAngle={5}
                        dataKey="value"
                      >
                        <Cell fill="#3B82F6" /> {/* Internos */}
                        <Cell fill="#94A3B8" /> {/* Externos */}
                      </Pie>
                      <Tooltip />
                      <Legend verticalAlign="bottom" height={36}/>
                    </PieChart>
                  </ResponsiveContainer>
                </div>
                <div className="mt-4 space-y-2">
                  <div className="flex justify-between text-sm">
                    <span className="flex items-center gap-2"><span className="w-3 h-3 rounded-full bg-blue-500"></span> Internos</span>
                    <span className="font-bold">{stats.engineerData[0].value}</span>
                  </div>
                  <div className="flex justify-between text-sm">
                    <span className="flex items-center gap-2"><span className="w-3 h-3 rounded-full bg-slate-400"></span> Externos</span>
                    <span className="font-bold">{stats.engineerData[1].value}</span>
                  </div>
                </div>
              </div>
            </div>

            {/* Charts Section 2 */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 pb-12">
              
              {/* Top Equipment */}
              <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-100">
                <h3 className="text-lg font-bold text-slate-800 mb-6">Top 10 Equipos con Más Fallas</h3>
                <div className="h-80">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart layout="vertical" data={stats.equipmentData} margin={{ left: 40, right: 30 }}>
                      <CartesianGrid strokeDasharray="3 3" horizontal={true} vertical={false} />
                      <XAxis type="number" axisLine={false} tickLine={false} />
                      <YAxis dataKey="name" type="category" width={100} tick={{fontSize: 12}} axisLine={false} tickLine={false} />
                      <Tooltip cursor={{fill: 'transparent'}} />
                      <Bar dataKey="count" name="Cantidad" fill="#F59E0B" radius={[0, 4, 4, 0]} barSize={20} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>

              {/* Top Areas */}
              <div className="bg-white p-6 rounded-xl shadow-sm border border-slate-100">
                <h3 className="text-lg font-bold text-slate-800 mb-6">Top 10 Áreas Problemáticas</h3>
                <div className="h-80">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={stats.areaData}>
                      <CartesianGrid strokeDasharray="3 3" vertical={false} />
                      <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{fontSize: 11}} interval={0} angle={-15} textAnchor="end" height={60} />
                      <YAxis axisLine={false} tickLine={false} />
                      <Tooltip />
                      <Bar dataKey="count" name="Cantidad" fill="#10B981" radius={[4, 4, 0, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>

            </div>
          </div>
        )}
      </div>
    </div>
  );
};

export default App;