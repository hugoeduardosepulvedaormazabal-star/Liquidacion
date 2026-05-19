
import React, { useRef, useState } from 'react';
import { Upload, CheckCircle2, Loader2 } from 'lucide-react';
import { MasterDataEntry, ComunaMapping, UrbanRate, InterurbanRate } from '../types';
import { normalizeSector, parseChileanNumber } from '../services/calculator';
import * as XLSX from 'https://esm.sh/xlsx@0.18.5';

type UploadType = 'MASTER_DATA' | 'COMUNA_MATRIX' | 'RATES_MATRIX' | 'INTERURBAN_MATRIX';

interface DatabaseUploadProps {
  onDataLoaded: (data: MasterDataEntry[] | ComunaMapping[] | UrbanRate[] | InterurbanRate[]) => void;
  type: UploadType;
}

const DatabaseUpload: React.FC<DatabaseUploadProps> = ({ onDataLoaded, type }) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [loading, setLoading] = useState(false);
  const [lastFileName, setLastFileName] = useState<string | null>(null);

  const formatDateForInput = (dateVal: any): string => {
    if (!dateVal) return new Date().toISOString().split('T')[0];
    let d: Date;
    if (dateVal instanceof Date) d = dateVal;
    else if (typeof dateVal === 'number') d = new Date((dateVal - 25569) * 86400 * 1000);
    else {
      const parts = String(dateVal).split(/[-/]/);
      if (parts.length === 3) {
        if (parts[0].length === 4) d = new Date(parseInt(parts[0]), parseInt(parts[1]) - 1, parseInt(parts[2]));
        else d = new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
      } else d = new Date(dateVal);
    }
    return isNaN(d.getTime()) ? new Date().toISOString().split('T')[0] : d.toISOString().split('T')[0];
  };

  const processWorkbook = (workbook: XLSX.WorkBook) => {
    // CASO TARIFAS (Especial por ser matriz bidimensional)
    if (type === 'RATES_MATRIX') {
      let consolidatedRates: UrbanRate[] = [];
      const ws = workbook.Sheets[workbook.SheetNames[0]];
      const jsonData: any[] = XLSX.utils.sheet_to_json(ws, { header: 1 });
      
      if (jsonData.length < 2) return;
      
      const headerRow = jsonData[0];
      const weightThresholds: number[] = [];
      headerRow.forEach((cell: any, idx: number) => {
        if (idx === 0) return;
        const val = parseChileanNumber(cell);
        if (val > 0) weightThresholds.push(val);
      });

      for (let i = 1; i < jsonData.length; i++) {
        const row = jsonData[i];
        const sectorName = normalizeSector(row[0]);
        if (!sectorName) continue;
        weightThresholds.forEach((weight, wIdx) => {
          const price = parseChileanNumber(row[wIdx + 1]);
          if (price > 0) {
            consolidatedRates.push({
              sector: sectorName,
              minWeight: wIdx === 0 ? 0 : weightThresholds[wIdx - 1] + 1,
              maxWeight: weight,
              price: price
            });
          }
        });
      }
      onDataLoaded(consolidatedRates);
      return;
    }

    const ws = workbook.Sheets[workbook.SheetNames[0]];
    const jsonData: any[] = XLSX.utils.sheet_to_json(ws, { defval: "" });
    if (jsonData.length === 0) return;

    const keys = Object.keys(jsonData[0]);
    
    // Función de búsqueda de llaves mejorada para ignorar caracteres especiales comunes en Excel y tildes
    const findKey = (searchTerms: string[]) => {
      return keys.find(k => {
        const normalizedKey = k.toLowerCase()
          .normalize("NFD").replace(/[\u0300-\u036f]/g, "") // Quitar tildes
          .replace(/[^a-z0-9]/g, ''); // Quitar todo lo que no sea letra o número
        return searchTerms.some(term => normalizedKey.includes(term.toLowerCase()));
      });
    };

    if (type === 'MASTER_DATA') {
      const mapped: MasterDataEntry[] = jsonData.map(row => {
        const guideKey = findKey(['guia', 'documento', 'id', 'num', 'entrega', 'nro', 'numero']);
        const billKey = findKey(['boleta', 'factura', 'bill', 'invoice', 'ref', 'bol', 'fact']);
        const originKey = findKey(['local', 'origen', 'tienda', 'store', 'procedencia', 'sucursal']);
        const addressKey = findKey(['direccion', 'calle', 'domicilio', 'address', 'dir', 'destino']);
        const comunaKey = findKey(['comuna', 'ciudad', 'district', 'pueblo', 'com']);
        const weightKey = findKey(['peso', 'kg', 'kilos', 'weight', 'ton']);
        const dateKey = findKey(['fecha', 'entrega', 'fec', 'date']);
        const driverKey = findKey(['conductor', 'chofer', 'driver', 'operario', 'nombre']);
        const obsKey = findKey(['observacion', 'notas', 'obs', 'detalle', 'comentario']);

        const getVal = (key: string | undefined) => (key && row[key] !== undefined && row[key] !== null) ? String(row[key]).trim() : '';

        return {
          guideNumber: getVal(guideKey),
          billNumber: getVal(billKey),
          originLocation: getVal(originKey) || 'Desconocido',
          address: getVal(addressKey),
          comuna: getVal(comunaKey),
          weight: weightKey ? parseChileanNumber(row[weightKey]) : 0,
          deliveryDate: dateKey ? formatDateForInput(row[dateKey]) : new Date().toISOString().split('T')[0],
          driver: getVal(driverKey) || 'No asignado',
          observation: getVal(obsKey)
        };
      }).filter(item => item.guideNumber !== '');
      
      onDataLoaded(mapped);

    } else if (type === 'COMUNA_MATRIX') {
      const mapped: ComunaMapping[] = jsonData.map(row => {
        const cKey = findKey(['comuna', 'ciudad', 'district']);
        const sKey = findKey(['sector', 'zona', 'mapeo', 'area']);
        return {
          comuna: (cKey && row[cKey]) ? String(row[cKey]).trim().toUpperCase() : '',
          sector: (sKey && row[sKey]) ? normalizeSector(row[sKey]) : ''
        };
      }).filter(item => item.comuna !== '' && item.sector !== '');
      onDataLoaded(mapped);

    } else if (type === 'INTERURBAN_MATRIX') {
      const mapped: InterurbanRate[] = jsonData.map(row => {
        const minK = findKey(['min', 'desde', 'peso1']);
        const maxK = findKey(['max', 'hasta', 'peso2']);
        const priceK = findKey(['precio', 'valor', 'km', 'costo', 'tarifa']);
        return {
          minWeight: minK ? parseChileanNumber(row[minK]) : 0,
          maxWeight: maxK ? parseChileanNumber(row[maxK]) : 999999,
          pricePerKm: priceK ? parseChileanNumber(row[priceK]) : 0
        };
      }).filter(item => item.pricePerKm > 0);
      onDataLoaded(mapped);
    }
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    setLastFileName(file.name);
    
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary', cellDates: true });
        processWorkbook(wb);
      } catch (err) {
        console.error(err);
        alert("Error procesando el archivo Excel.");
      } finally {
        setLoading(false);
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = ''; 
  };

  const details = {
    MASTER_DATA: { label: 'Subir Base de Guías' },
    COMUNA_MATRIX: { label: 'Mapeo Comunas' },
    RATES_MATRIX: { label: 'Tabla Tarifas' },
    INTERURBAN_MATRIX: { label: 'Interurbano' }
  }[type];

  return (
    <div 
      onClick={() => !loading && fileInputRef.current?.click()}
      className={`border-2 border-dashed rounded-xl p-4 flex flex-col items-center justify-center transition-all h-24 ${
        loading ? 'bg-slate-50 border-slate-200 opacity-50' : 'border-slate-300 cursor-pointer hover:border-blue-400 hover:bg-blue-50'
      }`}
    >
      {loading ? (
        <Loader2 size={24} className="text-blue-500 animate-spin" />
      ) : lastFileName ? (
        <div className="text-center">
           <CheckCircle2 size={24} className="text-green-500 mx-auto mb-1" />
           <p className="text-[10px] font-black text-slate-700 uppercase leading-none truncate max-w-[150px]">{lastFileName}</p>
        </div>
      ) : (
        <div className="text-center">
          <Upload size={24} className="text-slate-400 mx-auto mb-1" />
          <p className="text-[10px] font-black text-slate-700 uppercase tracking-tighter">{details.label}</p>
        </div>
      )}
      <input type="file" ref={fileInputRef} className="hidden" accept=".xlsx,.xls,.csv" onChange={handleFileChange} />
    </div>
  );
};

export default DatabaseUpload;
