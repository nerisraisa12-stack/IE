import React, { useState, useRef } from 'react';
import * as XLSX from 'xlsx';
import { 
  Upload, 
  FileSpreadsheet, 
  Edit, 
  Printer, 
  ChevronLeft, 
  Plus, 
  Trash2, 
  RefreshCw, 
  FileText 
} from 'lucide-react';
interface OPItem {
  id: string;
  cantidad: number;
  descripcion: string;
  abbrev: string;
  detail: string;
}
interface OPData {
  cliente: string;
  cotizacion: string;
  ordenCompra: string;
  fechaEmision: string;
  opNumber: string;
  fechaPromesa: string;
  requierePlanos: boolean; // para el checklist (SI / NO)
  items: OPItem[];
}
interface OrdenesProduccionProps {
  user: { email: string; role: 'Compras' | 'Ventas' | 'Producción' | 'Administrador' | 'Proyectos'; name: string };
  onBackToMenu: () => void;
}
export const OrdenesProduccion: React.FC<OrdenesProduccionProps> = ({ onBackToMenu }) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [editing, setEditing] = useState(false);
  const [dragActive, setDragActive] = useState(false);
  // Datos del Formulario
  const [opData, setOpData] = useState<OPData>({
    cliente: '',
    cotizacion: '',
    ordenCompra: '',
    fechaEmision: new Date().toISOString().split('T')[0],
    opNumber: '',
    fechaPromesa: '',
    requierePlanos: false,
    items: []
  });
  // Lista de abreviaturas
  const abbrevMappings = [
    { key: 'ITA', label: 'Interruptor de Transferencia Automático', patterns: ['transferencia automatico', 'transferencia automatica', 'transferencia automático', 'transferencia automática', 'ita'] },
    { key: 'EB', label: 'Enclosed Breaker', patterns: ['enclosed breaker', 'enclosed breaker', 'enclosed', 'eb'] },
    { key: 'PB', label: 'Panelboard', patterns: ['panelboard', 'panel board', 'pb'] },
    { key: 'SB', label: 'Switchboard', patterns: ['switchboard', 'switch board', 'sb'] },
    { key: 'SD', label: 'Seccionadora', patterns: ['seccionadora', 'sd'] },
    { key: 'ES', label: 'Esctructuras', patterns: ['estructura', 'estructuras'] },
    { key: 'ITM', label: 'Interruptor de Transferencia Manual', patterns: ['transferencia manual', 'itm'] },
    { key: 'CCI', label: 'Centro de Control de Iluminación', patterns: ['control de iluminacion', 'control de iluminación', 'centro de control de iluminacion', 'cci'] },
    { key: 'ARR', label: 'Arrancadores de motores', patterns: ['arrancador de motor', 'arrancadores de motores'] },
    { key: 'CCM', label: 'Centro de Control de Motores', patterns: ['control de motores', 'centro de control de motores', 'ccm'] },
    { key: 'GB', label: 'Gabinete de Batería', patterns: ['gabinete de bateria', 'gabinete de batería', 'gb'] },
    { key: 'GM', label: 'Gabinete Metálico', patterns: ['gabinete metalico', 'gabinete metálico', 'gm'] },
    { key: 'MDM', label: 'Módulo de Medición', patterns: ['modulo de medicion', 'módulo de medición', 'mdm'] },
    { key: 'MDT', label: 'Módulo de Transferencia', patterns: ['modulo de transferencia', 'módulo de transferencia', 'mdt']},
    { key: 'SC', label: 'Sincronizador', patterns: ['sincronizador', 'sc'] },
    { key: 'BP', label: 'Bypass', patterns: ['bypass', 'by-pass', 'bp'] },
    { key: 'CC', label: 'Caja de Conexión', patterns: ['caja de conexion', 'caja de conexión', 'caja conexion', 'cc'] }
  ];
  // Función para determinar sigla y detalles
  const normalize = (s: string) =>
  s
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "");

    const processDescription = (desc: string): { abbrev: string; detail: string } => {
      const text = desc.replace(/\r/g, '').trim();
      const dNorm = normalize(text);
    
      let abbrev = '';
    
      // 1. Identificar la sigla/abreviatura recorriendo los patrones sin modificar el texto original
      for (const mapping of abbrevMappings) {
        const match = mapping.patterns.some(p => dNorm.includes(normalize(p)));
        if (match) {
          abbrev = mapping.key;
          break;
        }
      }
    
      // 2. SOLUClÓN: Forzamos a que el detail conserve el 100% de la cadena, incluyendo (PBCN3), el encabezado y lo que sigue después del "Con:"
      let detail = text;
    
      return { abbrev, detail };
    };
  
  // Cargar Cotización de Muestra para StackBlitz
  const handleLoadSample = () => {
    const sampleData: OPData = {
      cliente: 'Consorcio Energético Herrera S.A.',
      cotizacion: 'COT-2026-8941',
      ordenCompra: 'OC-98412-IE',
      fechaEmision: new Date().toISOString().split('T')[0],
      opNumber: '26-084',
      fechaPromesa: new Date(Date.now() + 15 * 24 * 60 * 60 * 1000).toISOString().split('T')[0], // 15 días
      requierePlanos: true,
      items: [
        {
          id: 'IE-ITA-150',
          cantidad: 1,
          descripcion: 'Interruptor de Transferencia AUTOMATICO en Barra de 150A, 3PH, 120/208V, N-1, Con:\n- 02 Breaker 150A, 3PH Hyundai\n- Enclavamiento frontal para Breakers\n- 02 Luces Indicadoras de estado de Breakers\n- Juego de barra para conexión de breaker\n- Barra con sus conectores para Neutro\n- Barra con sus conectores para Tierra\n- Gabinete metálico, con Dimensiones 25" x 18" x 8" , pintado con pintura electrostática en polvo, secado al horno.',
          abbrev: 'ITA',
          detail: '02 Breaker 150A, 3PH Hyundai\nEnclavamiento frontal para Breakers\n02 Luces Indicadoras de estado de Breakers\nJuego de barra para conexión de breaker\nBarra con sus conectores para Neutro\nBarra con sus conectores para Tierra\nGabinete metálico, con Dimensiones 25" x 18" x 8" , pintado con pintura electrostática en polvo, secado al horno.'
        },
        {
          id: 'IE-EB-250',
          cantidad: 2,
          descripcion: 'Enclosed Breaker en Gabinete NEMA 1, Con:\n- 01 Breaker Caja Moldeada 250A 3PH Hyundai\n- Conectores mecánicos para entrada y salida\n- Gabinete metálico pintura electrostática en polvo.',
          abbrev: 'EB',
          detail: '01 Breaker Caja Moldeada 250A 3PH Hyundai\nConectores mecánicos para entrada y salida\nGabinete metálico pintura electrostática en polvo.'
        }
      ]
    };
    setOpData(sampleData);
    setErrorMsg('');
  };
  const [errorMsg, setErrorMsg] = useState('');
  // Lector de archivos Excel
  const handleExcelUpload = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        
        // Convertimos a matriz de celdas para buscar palabras clave
        const json: any[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
        
        let cliente = '';
        let cotizacion = '';
        let ordenCompra = '';
        let fechaEmision = new Date().toISOString().split('T')[0];
        let opNumber = '';
        let fechaPromesa = '';
        let requierePlanos = false;
        let items: OPItem[] = [];
        // Buscar campos clave recorriendo las celdas
        for (let r = 0; r < json.length; r++) {
          for (let c = 0; c < json[r].length; c++) {
            const cellValue = String(json[r][c] || '').trim().toLowerCase();
            
            // Facturar A -> Cliente
            if (cellValue.includes('facturar a') || cellValue.includes('cliente:')) {
              cliente = String(json[r][c + 1] || json[r + 1]?.[c] || '').trim();
            }
            // Cotización
            if (cellValue.includes('cotizacion') || cellValue === 'cotizacion') {
              cotizacion = String(json[r][c + 1] || '').trim();
            }
            // Orden de Compra
            if (cellValue.includes('orden de compra') || cellValue.includes('orden compra') || cellValue === 'o/c' || cellValue === 'oc') {
              ordenCompra = String(json[r][c + 1] || '').trim();
            }
            // Fecha de OP -> Fecha de Emision
            if (cellValue.includes('fecha de op') || cellValue.includes('fecha op')) {
              const val = json[r][c + 1];
              fechaEmision = val ? formatExcelDate(val) : fechaEmision;
            }
            // No. de OP -> OP #
            if (cellValue.includes('no. de op') || cellValue.includes('op no') || cellValue.includes('op #')) {
              opNumber = String(json[r][c + 1] || '').trim();
            }
            // Fecha Entrega -> Fecha Promesa
            if (cellValue.includes('fecha entrega') || cellValue.includes('fecha de entrega') || cellValue.includes('fecha promesa')) {
              const val = json[r][c + 1];
              fechaPromesa = val ? formatExcelDate(val) : '';
            }
            // Checklist aprobación planos
            if (cellValue.includes('aprobacion de planos') || cellValue.includes('aprobación de planos') || cellValue.includes('planos')) {
              const noteText = String(json[r][c + 1] || json[r][c] || '').toLowerCase();
              if (noteText.includes('requiere') && !noteText.includes('no requiere')) {
                requierePlanos = true;
              }
            }
          }
        }
        // Si en alguna nota general de la hoja dice "requiere aprobacion de planos"
        const fullSheetText = JSON.stringify(json).toLowerCase();
        if (fullSheetText.includes('requiere aprobacion de planos') || fullSheetText.includes('requiere aprobación de planos')) {
          requierePlanos = true;
        }
        // Buscar la tabla de ítems
        // Típicamente tiene columnas: ID / Código, Cantidad / Cant, Descripción / Descripcion
   // --- REEMPLAZAR DESDE AQUÍ ---
       // Buscar la tabla de ítems con criterios ultra flexibles
       let itemHeaderRow = -1;
       let idColIdx = 0;
       let qtyColIdx = 1;
       let descColIdx = 2;

       for (let r = 0; r < json.length; r++) {
         let foundId = false;
         let foundDesc = false;
         let foundQty = false;

         for (let c = 0; c < (json[r]?.length || 0); c++) {
           const val = String(json[r][c] || '').trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
           
           if (val === 'id' || val === 'codigo' || val === 'item' || val === 'no' || val === 'no.') {
             idColIdx = c;
             foundId = true;
           }
           if (val.includes('desc') || val.includes('detall') || val.includes('equipo') || val.includes('concep')) {
             descColIdx = c;
             foundDesc = true;
           }
           if (val.includes('cant') || val === 'qty') {
             qtyColIdx = c;
             foundQty = true;
           }
         }
         // Si encontramos al menos la descripción o la cantidad, asumimos que es la fila de cabecera
         if (foundDesc || (foundId && foundQty)) {
           itemHeaderRow = r;
           break;
         }
       }

       // Si no se encontró una fila de cabecera clara, forzamos a que empiece a leer desde la fila 4 o 5 (típico de cotizaciones)
       const startRow = itemHeaderRow !== -1 ? itemHeaderRow + 1 : 4;

       // Extraer, acumular y purgar los ítems consecutivamente
       // Extraer, acumular y purgar los ítems consecutivamente
       for (let r = startRow; r < json.length; r++) {
        if (!json[r]) continue;
        
        const idVal = String(json[r][idColIdx] || '').trim();
        const qtyVal = parseFloat(json[r][qtyColIdx]);
        const descVal = String(json[r][descColIdx] ?? json[r][descColIdx + 1] ?? json[r][descColIdx - 1] ?? '').trim();

        // Ignorar filas completamente vacías o notas administrativas finales
        if (!idVal && !descVal) continue;
        const descMin = descVal.toLowerCase();
        if (descMin.includes('contacto:') || descMin.includes('aprobado por') || descMin.includes('nota:')) continue;

        if (descVal && descVal.length > 2) {
          const { abbrev, detail } = processDescription(descVal);
          
          // EXPRESIÓN REGULAR: Evalúa si el ID es un número real o formato secuencial (ej: 1, 2, 1.01, 2.00)
          const esNuevoItemSecuencial = /^[0-9]+(\.[0-9]+)?$/.test(idVal);

          // CONDICIÓN DE AGRUPACIÓN: Si NO tiene un ID numerico secuencial nuevo y ya hay un ítem previo, lo concatenamos
          if (!esNuevoItemSecuencial && items.length > 0) {
            const lastItem = items[items.length - 1];
            // Concatenamos respetando el salto de línea para mantener el bloque limpio
            lastItem.descripcion += '\n' + descVal;
            
            // Si el ítem principal original no tenía sigla y esta línea sí la tiene, la actualizamos
            if ((lastItem.abbrev === 'EQ' || !lastItem.abbrev) && abbrev) {
              lastItem.abbrev = abbrev;
            }
            
            const updated = processDescription(lastItem.descripcion);
            lastItem.detail = updated.detail;
          } else {
            // Si cumple con tener un ID secuencial nuevo (1, 2, 1.01), genera una fila/celda nueva
            items.push({
              id: idVal || `ITM-${items.length + 1}`,
              cantidad: isNaN(qtyVal) ? 1 : qtyVal,
              descripcion: descVal,
              abbrev: abbrev || 'EQ',
              detail: detail
            });
          }
        }
      }

       // Si al final el arreglo de ítems sigue totalmente vacío, usamos el texto crudo del Excel en lugar de "Gabinete Metálico"
       if (items.length === 0) {
         let textoRespaldo = '';
         for (let r = 4; r < Math.min(json.length, 15); r++) {
           const celda = String(json[r]?.[2] || json[r]?.[1] || '');
           if (celda.length > 10) textoRespaldo += (textoRespaldo ? '\n' : '') + celda;
         }
         if (textoRespaldo) {
           const { abbrev, detail } = processDescription(textoRespaldo);
           items.push({
             id: '1',
             cantidad: 1,
             descripcion: textoRespaldo,
             abbrev: abbrev || 'ITA',
             detail: detail
           });
         }
       }

       setOpData({
         cliente: cliente || 'Cliente Pendiente',
         cotizacion: cotizacion || 'N/A',
         ordenCompra: ordenCompra || 'N/A',
         fechaEmision: fechaEmision,
         opNumber: opNumber || 'OP-NUEVA',
         fechaPromesa: fechaPromesa || new Date(Date.now() + 10 * 24 * 60 * 60 * 1000).toISOString().split('T')[0],
         requierePlanos: requierePlanos,
         items: items
       });
       setErrorMsg('');
     } catch (err) {
       console.error(err);
       setErrorMsg('Error al procesar el archivo Excel.');
     }
   };
   reader.readAsArrayBuffer(file);
 };
 // --- HASTA AQUÍ ---
  // Formateador de Fechas de Excel
  const formatExcelDate = (excelDate: any): string => {
    if (excelDate instanceof Date) {
      return excelDate.toISOString().split('T')[0];
    }
    if (typeof excelDate === 'number') {
      // Excel epoch starts on Jan 1 1900
      const date = new Date((excelDate - 25569) * 86400 * 1000);
      return date.toISOString().split('T')[0];
    }
    const cleanStr = String(excelDate).trim();
    if (cleanStr.match(/^\d{4}-\d{2}-\d{2}$/)) {
      return cleanStr;
    }
    // Intentar formatear fechas comunes latinas DD/MM/AAAA
    const parts = cleanStr.split('/');
    if (parts.length === 3) {
      const d = parts[0].padStart(2, '0');
      const m = parts[1].padStart(2, '0');
      const y = parts[2].length === 2 ? `20${parts[2]}` : parts[2];
      return `${y}-${m}-${d}`;
    }
    return cleanStr;
  };
  const handleDrag = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.type === 'dragenter' || e.type === 'dragover') {
      setDragActive(true);
    } else if (e.type === 'dragleave') {
      setDragActive(false);
    }
  };
  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setDragActive(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleExcelUpload(e.dataTransfer.files[0]);
    }
  };
  // Cambiar campos básicos
  const handleFieldChange = (field: keyof OPData, value: any) => {
    setOpData(prev => ({
      ...prev,
      [field]: value
    }));
  };
  // Cambiar ítems
  const handleItemChange = (index: number, field: keyof OPItem, value: any) => {
    const updatedItems = [...opData.items];
    updatedItems[index] = {
      ...updatedItems[index],
      [field]: value
    };
    // Si editan la descripción manualmente, re-calcular sigla y detalle
    if (field === 'descripcion') {
      const { abbrev, detail } = processDescription(value);
      updatedItems[index].abbrev = abbrev;
      updatedItems[index].detail = detail;
    }
    setOpData(prev => ({
      ...prev,
      items: updatedItems
    }));
  };

  setOpData(prev => ({
    ...prev,
    items: [
      ...prev.items,
      { 
        id: "un-id-unico", 
        cantidad: 1, 
        abbrev: "SIGLA", 
        descripcion: "Texto técnico" 
      } as OPItem // ← Con esto fuerzas a TypeScript a aceptarlo sin chistar
    ]
  }));
  
  const handleRemoveItem = (index: number) => {
    setOpData(prev => ({
      ...prev,
      items: prev.items.filter((_, i) => i !== index)
    }));
  };
  const handlePrint = () => {
    window.print();
  };
  return (
    <div style={{
      minHeight: '100vh',
      backgroundColor: 'var(--color-bg-darkest)',
      display: 'flex',
      flexDirection: 'column'
    }}>
      {/* Barra de Navegación superior (No Imprimible) */}
      <header className="no-print" style={{
        display: 'flex',
        justifyContent: 'space-between',
        alignItems: 'center',
        padding: '16px 24px',
        backgroundColor: 'var(--color-bg-darker)',
        borderBottom: '1px solid var(--color-border)'
      }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '16px' }}>
          <button 
            onClick={onBackToMenu}
            className="btn btn-secondary"
            style={{ padding: '8px 12px', display: 'flex', alignItems: 'center', gap: '6px' }}
          >
            <ChevronLeft size={16} /> Menú Principal
          </button>
          <div style={{ borderLeft: '1px solid var(--color-border)', height: '24px' }}></div>
          <h2 style={{ fontSize: '1.25rem', fontWeight: '800', display: 'flex', alignItems: 'center', gap: '8px', color: '#FFFFFF' }}>
            <FileSpreadsheet size={20} style={{ color: 'var(--color-brand-primary)' }} />
            Módulo de Compras: Órdenes de Producción
          </h2>
        </div>
        <div style={{ display: 'flex', gap: '12px' }}>
          <button 
            onClick={handleLoadSample} 
            className="btn btn-secondary"
            style={{ fontSize: '0.85rem' }}
          >
            <RefreshCw size={14} /> Cargar Muestra
          </button>
          
          {opData.cliente && (
            <>
              <button 
                onClick={() => setEditing(!editing)} 
                className={`btn ${editing ? 'btn-primary btn-electric' : 'btn-secondary'}`}
                style={{ fontSize: '0.85rem' }}
              >
                <Edit size={14} /> {editing ? 'Finalizar Edición' : 'Editar Datos'}
              </button>
              <button 
                onClick={handlePrint} 
                className="btn btn-primary btn-electric"
                style={{ fontSize: '0.85rem' }}
              >
                <Printer size={14} /> Imprimir OP
              </button>
            </>
          )}
        </div>
      </header>
      {/* Contenedor Principal Split: Editor a la Izquierda, Vista Previa a la Derecha */}
      <div style={{
        flex: 1,
        display: 'flex',
        flexDirection: 'row',
        position: 'relative',
        flexWrap: 'wrap'
      }}>
        {/* Lado Izquierdo: Carga y Edición de Datos (No Imprimible) */}
        <div className="no-print" style={{
          flex: '1 1 450px',
          padding: '24px',
          borderRight: '1px solid var(--color-border)',
          maxHeight: 'calc(100vh - 73px)',
          overflowY: 'auto',
          backgroundColor: '#131A26'
        }}>
          {/* Zona de Arrastre de Archivos */}
          <div 
            className="uploader-zone"
            onDragEnter={handleDrag}
            onDragOver={handleDrag}
            onDragLeave={handleDrag}
            onDrop={handleDrop}
            onClick={() => fileInputRef.current?.click()}
            style={{
              padding: '40px 20px',
              textAlign: 'center',
              borderRadius: 'var(--radius-md)',
              marginBottom: '24px',
              border: dragActive ? '2px dashed var(--color-brand-primary)' : '2px dashed var(--color-border)',
              backgroundColor: dragActive ? 'rgba(245, 196, 0, 0.05)' : 'rgba(30, 41, 59, 0.2)'
            }}
          >
            <input 
              type="file" 
              ref={fileInputRef} 
              onChange={(e) => e.target.files?.[0] && handleExcelUpload(e.target.files[0])}
              style={{ display: 'none' }}
              accept=".xlsx, .xls, .csv"
            />
            <Upload size={36} style={{ color: 'var(--color-brand-primary)', marginBottom: '12px' }} />
            <h4 style={{ color: '#FFFFFF', marginBottom: '6px' }}>Cargue la Cotización en Excel</h4>
            <p style={{ fontSize: '0.8rem', color: 'var(--color-text-secondary)' }}>
              Arrastre y suelte el archivo aquí, o haga clic para examinar
            </p>
          </div>
          {errorMsg && (
            <div style={{
              backgroundColor: 'rgba(239, 68, 68, 0.15)',
              border: '1px solid rgba(239, 68, 68, 0.3)',
              borderRadius: 'var(--radius-sm)',
              padding: '12px',
              marginBottom: '20px',
              color: '#FCA5A5',
              fontSize: '0.85rem'
            }}>
              {errorMsg}
            </div>
          )}
          {/* Formulario de Edición */}
          {opData.cliente ? (
            <div className="animate-fade-in">
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                <h3 style={{ fontSize: '1.1rem', color: '#FFFFFF', borderBottom: '2px solid var(--color-brand-primary)', paddingBottom: '4px' }}>
                  Datos Generales de la OP
                </h3>
              </div>
              <div className="form-group">
                <label className="form-label">Cliente</label>
                <input 
                  type="text" 
                  className="form-input" 
                  value={opData.cliente} 
                  onChange={(e) => handleFieldChange('cliente', e.target.value)} 
                />
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                <div className="form-group">
                  <label className="form-label">Nº Cotización</label>
                  <input 
                    type="text" 
                    className="form-input" 
                    value={opData.cotizacion} 
                    onChange={(e) => handleFieldChange('cotizacion', e.target.value)} 
                  />
                </div>
                <div className="form-group">
                  <label className="form-label">Orden de Compra</label>
                  <input 
                    type="text" 
                    className="form-input" 
                    value={opData.ordenCompra} 
                    onChange={(e) => handleFieldChange('ordenCompra', e.target.value)} 
                  />
                </div>
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                <div className="form-group">
                  <label className="form-label">Fecha de Emisión (Anterior Fecha OP)</label>
                  <input 
                    type="date" 
                    className="form-input" 
                    value={opData.fechaEmision} 
                    onChange={(e) => handleFieldChange('fechaEmision', e.target.value)} 
                  />
                </div>
                <div className="form-group">
                  <label className="form-label">Fecha Promesa (Anterior Fecha Entrega)</label>
                  <input 
                    type="date" 
                    className="form-input" 
                    value={opData.fechaPromesa} 
                    onChange={(e) => handleFieldChange('fechaPromesa', e.target.value)} 
                  />
                </div>
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: '1.2fr 0.8fr', gap: '16px', alignItems: 'center' }}>
                <div className="form-group">
                  <label className="form-label">Número de OP (OP #)</label>
                  <input 
                    type="text" 
                    className="form-input" 
                    value={opData.opNumber} 
                    placeholder="Ej. 26-084"
                    onChange={(e) => handleFieldChange('opNumber', e.target.value)} 
                    style={{ fontWeight: 'bold', color: 'var(--color-brand-primary)' }}
                  />
                </div>
                <div className="form-group" style={{ display: 'flex', flexDirection: 'column', height: '100%', justifyContent: 'center' }}>
                  <label className="form-label">Aprobación Planos</label>
                  <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', color: '#FFF', fontSize: '0.9rem' }}>
                    <input 
                      type="checkbox" 
                      checked={opData.requierePlanos}
                      onChange={(e) => handleFieldChange('requierePlanos', e.target.checked)}
                      style={{ width: '18px', height: '18px', accentColor: 'var(--color-brand-primary)' }}
                    />
                    Requiere Aprobación
                  </label>
                </div>
              </div>
              {/* Sección de Ítems */}
              <div style={{ marginTop: '24px', marginBottom: '16px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <h3 style={{ fontSize: '1.1rem', color: '#FFFFFF', borderBottom: '2px solid var(--color-brand-primary)', paddingBottom: '4px' }}>
                  Especificaciones del Equipo ({opData.items.length})
                </h3>
                <button 
                  
                  className="btn btn-secondary"
                  style={{ padding: '6px 12px', fontSize: '0.75rem', display: 'flex', alignItems: 'center', gap: '4px' }}
                >
                  <Plus size={14} /> Añadir Ítem
                </button>
              </div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
                {opData.items.map((item, index) => (
                  <div key={index} style={{
                    backgroundColor: 'rgba(255,255,255,0.02)',
                    border: '1px solid var(--color-border)',
                    borderRadius: 'var(--radius-sm)',
                    padding: '16px'
                  }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '12px' }}>
                      <span style={{ fontWeight: '700', color: 'var(--color-brand-primary)', fontSize: '0.85rem' }}>
                        ÍTEM #{index + 1}
                      </span>
                      <button 
                        onClick={() => handleRemoveItem(index)}
                        style={{ background: 'none', border: 'none', color: '#EF4444', cursor: 'pointer' }}
                        title="Eliminar ítem"
                      >
                        <Trash2 size={16} />
                      </button>
                    </div>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px', marginBottom: '12px' }}>
                      <div>
                        <label className="form-label" style={{ fontSize: '0.75rem' }}>ID</label>
                        <input 
                          type="text" 
                          className="form-input" 
                          style={{ padding: '6px 10px', fontSize: '0.85rem' }}
                          value={item.id} 
                          onChange={(e) => handleItemChange(index, 'id', e.target.value)} 
                        />
                      </div>
                      <div>
                        <label className="form-label" style={{ fontSize: '0.75rem' }}>Cantidad</label>
                        <input 
                          type="number" 
                          className="form-input" 
                          style={{ padding: '6px 10px', fontSize: '0.85rem' }}
                          value={item.cantidad} 
                          onChange={(e) => handleItemChange(index, 'cantidad', parseInt(e.target.value) || 1)} 
                        />
                      </div>
                    </div>
                    <div className="form-group" style={{ marginBottom: '12px' }}>
                      <label className="form-label" style={{ fontSize: '0.75rem' }}>Descripción Completa (Entrada Excel)</label>
                      <textarea 
                        className="form-input"
                        rows={3}
                        style={{ fontSize: '0.85rem', resize: 'vertical' }}
                        value={item.descripcion}
                        onChange={(e) => handleItemChange(index, 'descripcion', e.target.value)}
                        placeholder="Pegue la descripción larga aquí. El sistema detectará las siglas automáticamente."
                      />
                    </div>
                    {/* Previsualización del Mapeo de descripción */}
                    <div style={{
                      backgroundColor: 'rgba(245, 196, 0, 0.05)',
                      border: '1px dashed rgba(245, 196, 0, 0.3)',
                      borderRadius: 'var(--radius-sm)',
                      padding: '10px',
                      fontSize: '0.8rem'
                    }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '6px', marginBottom: '4px', fontWeight: 'bold' }}>
                        <span>Sigla auto-detectada:</span>
                        {item.abbrev ? (
                          <span style={{ fontSize: '1rem', color: 'var(--color-brand-primary)', fontWeight: '900' }}>
                            {item.abbrev}
                          </span>
                        ) : (
                          <span style={{ color: 'var(--color-text-muted)', fontStyle: 'italic' }}>Ninguna (se mostrará texto completo)</span>
                        )}
                      </div>
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                        <span className="form-label" style={{ fontSize: '0.65rem', margin: 0 }}>Texto de Especificaciones (Tamaño 14):</span>
                        <textarea
                          className="form-input"
                          rows={2}
                          style={{ padding: '4px 8px', fontSize: '0.8rem', background: '#0b0f17' }}
                          value={item.detail}
                          onChange={(e) => handleItemChange(index, 'detail', e.target.value)}
                          placeholder="Sub-ítems o componentes"
                        />
                      </div>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          ) : (
            <div style={{
              textAlign: 'center',
              padding: '40px 20px',
              color: 'var(--color-text-secondary)',
              border: '1px dashed var(--color-border)',
              borderRadius: 'var(--radius-md)',
              marginTop: '40px'
            }}>
              <FileText size={48} style={{ color: 'var(--color-text-muted)', marginBottom: '16px', opacity: 0.5 }} />
              <h3>No hay datos activos</h3>
              <p style={{ fontSize: '0.85rem', marginTop: '8px' }}>
                Suba una cotización en formato Excel (.xlsx) o haga clic en "Cargar Muestra" en la esquina superior derecha para generar una orden de producción de demostración.
              </p>
            </div>
          )}
        </div>
        {/* Lado Derecho: Previsualización de Impresión Profesional (US Letter) */}
        <div style={{
          flex: '1 1 500px',
          padding: '24px',
          maxHeight: '100%',
          overflowY: 'auto',
          backgroundColor: '#0F172A',
          display: 'flex',
          justifyContent: 'center',
        }}>
          {opData.cliente ? (
            <div 
              className="op-card print-container animate-fade-in"
              style={{
                width: '216mm', /* Ancho de hoja Letter/Carta */
    maxWidth: '100%', 
    minHeight: '279mm', /* Altura mínima inicial de una página */
    height: 'auto', /* SOLUCIÓN: Permite que la hoja crezca si hay muchos breakers e información */
    backgroundColor: '#FFFFFF',
    color: '#000000',
    padding: '20mm',
    boxSizing: 'border-box',
    boxShadow: '0 4px 20px rgba(0,0,0,0.15)',
    display: 'flex',
    flexDirection: 'column',
    gap: '20px'
              }}
            >
              {/* Contenido Superior de la OP */}
              <div>
                {/* Cabecera de la Orden de Producción */}
                <div className="op-header" style={{
                  display: 'flex',
                  justifyContent: 'space-between',
                  alignItems: 'flex-start',
                  borderBottom: '3px solid #000000',
                  paddingBottom: '20px',
                  marginBottom: '28px'
                }}>
                 <img
  src="/logo-ie.png"
  alt="IE Industrial Electric"
  style={{ height: 70 }}
/>
                  
                  {/* Título de Documento y Nº OP Grande */}
                  <div style={{ textAlign: 'right' }}>
                    <h1 style={{
                      fontFamily: "'Outfit', sans-serif",
                      fontSize: '1.4rem',
                      fontWeight: '900',
                      textTransform: 'uppercase',
                      letterSpacing: '1px',
                      color: '#000000',
                      marginBottom: '4px'
                    }}>
                      Orden de Producción
                    </h1>
                    
                    {/* OP # en grande 48px */}
                    <div className="op-number-print" style={{
                      fontSize: '72px',
                      fontWeight: '900',
                      color: '#000000',
                      lineHeight: '1',
                      marginTop: '4px'
                    }}>
                      OP # {opData.opNumber || '---'}
                    </div>
                  </div>
                </div>
                {/* Grid de Metadatos del Cliente y Fechas */}
                <div style={{
                  display: 'grid',
                  gridTemplateColumns: '1.5fr 1fr',
                  gap: '24px',
                  marginBottom: '32px'
                }}>
                  {/* Datos del Cliente y Referencias */}
                  <div style={{
                    display: 'flex',
                    flexDirection: 'column',
                    gap: '10px'
                  }}>
                    <div>
                      <span style={{ fontSize: '0.75rem', fontWeight: '800', textTransform: 'uppercase', color: '#64748B', display: 'block' }}>
                        Cliente:
                      </span>
                      <strong style={{ fontSize: '1.05rem', color: '#000000' }}>{opData.cliente || '---'}</strong>
                    </div>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px', marginTop: '6px' }}>
                      <div>
                        <span style={{ fontSize: '0.75rem', fontWeight: '800', textTransform: 'uppercase', color: '#64748B', display: 'block' }}>
                          Cotización:
                        </span>
                        <span style={{ fontSize: '0.9rem', fontWeight: '700', color: '#000000' }}>{opData.cotizacion || '---'}</span>
                      </div>
                      <div>
                        <span style={{ fontSize: '0.75rem', fontWeight: '800', textTransform: 'uppercase', color: '#64748B', display: 'block' }}>
                          Orden de Compra:
                        </span>
                        <span style={{ fontSize: '0.9rem', fontWeight: '700', color: '#000000' }}>{opData.ordenCompra || '---'}</span>
                      </div>
                    </div>
                  </div>
                  {/* Fechas e Indicador de Planos */}
                  <div style={{
                    display: 'flex',
                    flexDirection: 'column',
                    gap: '10px',
                    borderLeft: '2px solid #E2E8F0',
                    paddingLeft: '20px'
                  }}>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                      <div>
                        <span style={{ fontSize: '0.75rem', fontWeight: '800', textTransform: 'uppercase', color: '#64748B', display: 'block' }}>
                          Fecha Emisión:
                        </span>
                        <span style={{ fontSize: '0.9rem', fontWeight: '600', color: '#000000' }}>{opData.fechaEmision || '---'}</span>
                      </div>
                      <div>
                        <span style={{ fontSize: '0.75rem', fontWeight: '800', textTransform: 'uppercase', color: '#64748B', display: 'block' }}>
                          Fecha Promesa:
                        </span>
                        <span style={{ fontSize: '0.9rem', fontWeight: '700', color: '#000000' }}>{opData.fechaPromesa || '---'}</span>
                      </div>
                    </div>
                    {/* Checklist Nota: Aprobacion Planos SI / NO */}
                    <div style={{ marginTop: '8px' }}>
                      <span style={{ fontSize: '0.75rem', fontWeight: '800', textTransform: 'uppercase', color: '#64748B', display: 'block', marginBottom: '4px' }}>
                        ¿Requiere Aprobación de Planos?
                      </span>
                      <div style={{ display: 'flex', gap: '16px', marginTop: '2px' }}>
                        <label style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '0.85rem', fontWeight: '700', color: '#000000' }}>
                          <span style={{
                            display: 'inline-flex',
                            alignItems: 'center',
                            justifyContent: 'center',
                            width: '18px',
                            height: '18px',
                            border: '2px solid #000000',
                            borderRadius: '3px',
                            fontWeight: 'bold',
                            backgroundColor: opData.requierePlanos ? '#000000' : 'transparent',
                            color: '#ffffff',
                            fontSize: '11px'
                          }}>
                            {opData.requierePlanos ? '✓' : ''}
                          </span>
                          SÍ
                        </label>
                        <label style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '0.85rem', fontWeight: '700', color: '#000000' }}>
                          <span style={{
                            display: 'inline-flex',
                            alignItems: 'center',
                            justifyContent: 'center',
                            width: '18px',
                            height: '18px',
                            border: '2px solid #000000',
                            borderRadius: '3px',
                            fontWeight: 'bold',
                            backgroundColor: !opData.requierePlanos ? '#ffffff' : 'black',
                            color: '#000000',
                            fontSize: '11px'
                          }}>
                            {!opData.requierePlanos ? 'X' : ''}
                          </span>
                          NO
                        </label>
                      </div>
                    </div>
                  </div>
                </div>
                {/* Tabla de Especificaciones Técnicas */}
                <table style={{
                  width: '100%',
                  borderCollapse: 'collapse',
                  marginTop: '10px',

                  marginBottom: '40px'
                }}>
                  <thead>
                    <tr style={{ borderBottom: '2px solid #000000', borderTop: '2px solid #000000' }}>
                    <th style={{ padding: '10px 8px', textAlign: 'left', fontSize: '0.8rem', fontWeight: '800', width: '1%', color: '#000' }}>ID:</th>
                      <th style={{ padding: '10px 8px', textAlign: 'left', fontSize: '0.8rem', fontWeight: '800', width: '12%', color: '#000' }}>DESCRIPCIÓN: </th>
                      <th style={{ padding: '10px 8px', textAlign: 'center', fontSize: '0.8rem', fontWeight: '800', width: '1%', color: '#000' }}>CANT.:</th>
                    </tr>
                  </thead>
                  <tbody>
  {opData.items.map((item, index) => (
    <tr key={index} style={{ borderBottom: '1px solid #E2E8F0' }}>

      {/* ID */}
      <td style={{ padding: '16px 8px', verticalAlign: 'top', fontSize: '0.9rem', fontWeight: '600', color: '#000' }}>
        {item.id}
      </td>

      {/* Descripción */}
      <td style={{ padding: '12px 8px', verticalAlign: 'top' }}>
  
  {/* 1. LA SIGLA FLOTANTE */}
  {item.abbrev && (
    <div
      className="op-siglas"
      style={{
        float: 'left',            // SOLUClÓN: Hace que la sigla flote a la izquierda
        marginRight: '5px',      // Separa la sigla del texto de la derecha
        marginBottom: '6px',      // Evita que el texto de abajo se pegue al bloque de la sigla
        fontSize: '48px',
        fontWeight: '900',
        color: '#000',
        lineHeight: '0.9',
        fontFamily: "'Outfit', sans-serif",
        letterSpacing: '-2px',
        minWidth: '130px',
        textTransform: 'uppercase'
      }}
    >
      {item.abbrev}
    </div>
  )}

  {/* 2. EL TEXTO DE LA DESCRIPCIÓN: Se renderiza como un bloque que envuelve a la sigla */}
  <span style={{ fontSize: '0.85rem', whiteSpace: 'pre-line', display: 'block', color: '#000000' }}>
    {(() => {
      // Busca la palabra "con:" sin importar mayúsculas o minúsculas
      const matchCon = item.descripcion.match(/([\s\S]*?)\b(con:)([\s\S]*)/i);
      
      if (matchCon) {
        const antesDeCon = matchCon[1];   // Ejemplo: (PBCN3) Panelboard en barra de 300A...
        const conPalabra = matchCon[2];   // Con:
        const despuesDeCon = matchCon[3]; // Todo lo que sigue (01 breaker, etc.)
        
        return (
          <>
            <strong>{antesDeCon}{conPalabra}</strong>
            {despuesDeCon}
          </>
        );
      }
      
      // Si la descripción no contiene la palabra "Con:", se muestra normal
      return item.descripcion;
    })()}
  </span>

  {/* 3. LIMPIADOR OBLIGATORIO: Asegura que el flotado no dañe el alto de la fila */}
  <div style={{ clear: 'both' }}></div>
</td>
      {/* Cantidad */}
      <td
        style={{
          padding: '16px 8px',
          verticalAlign: 'top',
          textAlign: 'center',
          fontSize: '1rem',
          fontWeight: '800',
          color: '#000',
          width: '90px'
        }}
      >
        {item.cantidad}
      </td>

    </tr>
  ))}
</tbody>
                </table>
              </div>
              {/* Nota al pie y área de firmas oficial (Reemplaza los textos viejos eliminados) */}
              <div className="op-footer-note" style={{
                marginTop: 'auto',
                borderTop: '2px solid #000000',
                paddingTop: '20px'
              }}>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '40px', marginTop: '20px' }}>
                  <div style={{ textAlign: 'center' }}>
                    <div style={{ width: '80%', borderBottom: '1px solid #94A3B8', margin: '0 auto 8px auto', height: '40px' }}></div>
                    <span style={{ fontSize: '0.75rem', fontWeight: '700', color: '#64748B', textTransform: 'uppercase' }}>
                      Preparado por:
                    </span>
                  </div>
                  <div style={{ textAlign: 'center' }}>
                    <div style={{ width: '80%', borderBottom: '1px solid #94A3B8', margin: '0 auto 8px auto', height: '40px' }}></div>
                    <span style={{ fontSize: '0.75rem', fontWeight: '700', color: '#64748B', textTransform: 'uppercase' }}>
                      Recibido por:
                    </span>
                  </div>
                </div>
                <div style={{
                  textAlign: 'center',
                  fontSize: '0.7rem',
                  color: '#94A3B8',
                  marginTop: '30px',
                  textTransform: 'uppercase',
                  letterSpacing: '1px'
                }}>
                  Documento de Control Interno - IE Industrial Electric S.R.L
                </div>
              </div>
            </div>
          ) : (
            <div style={{
              display: 'flex',
              flexDirection: 'column',
              alignItems: 'center',
              justifyContent: 'center',
              color: 'var(--color-text-secondary)',
              height: '300px'
            }}>
              <Printer size={64} style={{ opacity: 0.2, marginBottom: '16px' }} />
              <p>Cargue o configure datos en el editor para previsualizar la orden de producción impresa.</p>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};