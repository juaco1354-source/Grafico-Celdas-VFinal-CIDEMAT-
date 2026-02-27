import React, { useState, useCallback, useMemo } from 'react';
import html2canvas from 'html2canvas';
import { 
  Upload, 
  Settings, 
  BarChart3, 
  FileSpreadsheet, 
  Play, 
  Trash2, 
  ChevronRight,
  Info,
  Download,
  Activity,
  Image as ImageIcon,
  FileText
} from 'lucide-react';
import { 
  LineChart, 
  Line, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  Legend, 
  ResponsiveContainer,
  ReferenceLine,
  Label
} from 'recharts';
import { motion, AnimatePresence } from 'framer-motion';
import * as XLSX from 'xlsx';
import Spline from 'cubic-spline';
import { brent, linspace } from './utils/math';

// --- Types ---

interface Metrics {
  jsc: number;
  voc: number;
  ff: number;
  pce: number;
  rs: number;
  rsh: number;
  pmax: number;
  v_mpp: number;
  j_mpp: number;
}

interface ScanData {
  forward: Metrics | null;
  backward: Metrics | null;
  rawData: {
    forward: any[];
    backward: any[];
  };
}

interface AnalysisResult {
  fileName: string;
  group: string;
  cellNum: string;
  subNum: string;
  metrics: ScanData;
}

// --- Components ---

const Card = ({ children, className = "", id }: { children: React.ReactNode; className?: string; id?: string }) => (
  <div id={id} className={`bg-white border border-zinc-200 rounded-xl shadow-sm overflow-hidden ${className}`}>
    {children}
  </div>
);

const MetricBadge = ({ label, value, unit }: { label: string; value: number; unit: string }) => (
  <div className="flex flex-col p-3 bg-zinc-50 border border-zinc-100 rounded-lg">
    <span className="text-[10px] uppercase tracking-wider font-semibold text-zinc-500 mb-1">{label}</span>
    <div className="flex items-baseline gap-1">
      <span className="text-lg font-mono font-bold text-zinc-900">{value.toFixed(2)}</span>
      <span className="text-xs text-zinc-400 font-medium">{unit}</span>
    </div>
  </div>
);

interface Condition {
  id: string;
  name: string;
  cells: string;
}

export default function App() {
  const [files, setFiles] = useState<File[]>([]);
  const [conditions, setConditions] = useState<Condition[]>([
    { id: '1', name: 'Control', cells: '5,6' }
  ]);
  const [newCondName, setNewCondName] = useState("");
  const [newCondCells, setNewCondCells] = useState("");
  const [pin, setPin] = useState(100);
  const [isPinArch, setIsPinArch] = useState(true);
  const [scanMode, setScanMode] = useState<'both' | 'for' | 'bac'>('both');
  const [results, setResults] = useState<AnalysisResult[]>([]);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [activeTab, setActiveTab] = useState<'upload' | 'results' | 'charts'>('upload');
  const [selectedResult, setSelectedResult] = useState<AnalysisResult | null>(null);

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files) {
      setFiles(prev => [...prev, ...Array.from(e.target.files!)]);
    }
  };

  const removeFile = (index: number) => {
    setFiles(prev => prev.filter((_, i) => i !== index));
  };

  const addCondition = () => {
    if (newCondName && newCondCells) {
      setConditions(prev => [...prev, { 
        id: Math.random().toString(36).substr(2, 9), 
        name: newCondName, 
        cells: newCondCells 
      }]);
      setNewCondName("");
      setNewCondCells("");
    }
  };

  const removeCondition = (id: string) => {
    setConditions(prev => prev.filter(c => c.id !== id));
  };

  const runAnalysis = async () => {
    if (files.length === 0) return;
    setIsAnalyzing(true);
    
    const newResults: AnalysisResult[] = [];

    try {
      await Promise.all(files.map(async (file) => {
        return new Promise<void>((resolve, reject) => {
          const reader = new FileReader();
          reader.onload = (e) => {
            try {
              const data = new Uint8Array(e.target?.result as ArrayBuffer);
              const workbook = XLSX.read(data, { type: 'array' });
              const sheetName = workbook.SheetNames[0];
              const worksheet = workbook.Sheets[sheetName];
              const jsonData = XLSX.utils.sheet_to_json(worksheet);

              const metrics = analyzeJVData(jsonData, pin, isPinArch, scanMode);
              
              const stem = file.name.split('.')[0];
              
              // Extract all digits from the filename stem
              const allDigits = stem.replace(/\D/g, '');
              // The last digit is ALWAYS the subcell. Everything before it is the cell number.
              const cellNum = allDigits.length > 1 ? allDigits.slice(0, -1) : "0";
              const subNum = allDigits.length > 0 ? allDigits.slice(-1) : "0";

              let matchedCond = conditions.find(c => {
                const ids = c.cells.split(',').map(id => id.trim());
                // Match exactly against the calculated cell number
                return ids.includes(cellNum);
              });

              const group = matchedCond ? matchedCond.name : "Other";

              newResults.push({
                fileName: file.name,
                group,
                cellNum,
                subNum,
                metrics
              });
              resolve();
            } catch (err) {
              console.error(`Error parsing ${file.name}:`, err);
              resolve();
            }
          };
          reader.onerror = reject;
          reader.readAsArrayBuffer(file);
        });
      }));

      setResults(newResults);
      setActiveTab('results');
    } catch (error: any) {
      console.error('Analysis failed:', error);
      alert(`Analysis failed: ${error.message}`);
    } finally {
      setIsAnalyzing(false);
    }
  };

  const analyzeJVData = (data: any[], lightIntensity: number, isPin: boolean, mode: string): ScanData => {
    // 1. Extract raw V, I, and Area
    const getVal = (row: any, keys: string[]) => {
      for (const key of keys) {
        if (row[key] !== undefined) return Number(row[key]);
        const foundKey = Object.keys(row).find(k => k.toLowerCase() === key.toLowerCase());
        if (foundKey) return Number(row[foundKey]);
      }
      return NaN;
    };

    const getArea = (df: any[]) => {
      for (const row of df) {
        const a = getVal(row, ['A', 'Area']);
        if (!isNaN(a) && a > 0) return a;
      }
      return NaN;
    };

    const area_mm2 = getArea(data);
    
    const splitIdx = Math.floor(data.length / 2);
    const forDataRaw = data.slice(0, splitIdx);
    const bacDataRaw = data.slice(splitIdx);

    const processScan = (df: any[]): { metrics: Metrics | null, plotData: any[] } => {
      if (df.length < 2) return { metrics: null, plotData: [] };
      
      let v_raw = df.map(d => getVal(d, ['AnodeV', 'V', 'Voltage', 'Voltaje']));
      let i_raw = df.map(d => getVal(d, ['AnodeI', 'I', 'Current', 'Corriente']));
      let j_raw = df.map(d => getVal(d, ['J', 'CurrentDensity', 'Jsc', 'Density']));

      // Calculate J if not present but I and Area are
      if (j_raw.every(val => isNaN(val)) && !i_raw.every(val => isNaN(val)) && !isNaN(area_mm2)) {
        j_raw = i_raw.map(i => (i / area_mm2) * 100000.0);
      }

      // Filter valid points
      const valid = v_raw.map((v, idx) => ({ v, j: j_raw[idx] }))
        .filter(p => !isNaN(p.v) && !isNaN(p.j));
      
      if (valid.length < 2) return { metrics: null, plotData: [] };

      let V = valid.map(p => p.v);
      let J = valid.map(p => p.j);

      // 2. Apply Architecture Logic (PIN/NIP)
      if (isPin) {
        V = V.map(v => -v);
      } else {
        J = J.map(j => -j);
      }

      // 3. Normalize (PhD v179 Logic: force positive mean to ensure positive quadrant)
      const v_mean = V.reduce((a, b) => a + b, 0) / V.length;
      const j_mean = J.reduce((a, b) => a + b, 0) / J.length;
      if (v_mean < 0) V = V.map(v => -v);
      if (j_mean < 0) J = J.map(j => -j);

      // 4. Metrics (PhD v179 Logic)
      // Jsc = interp(0, V, J)
      let jsc_exact = 0;
      let foundJsc = false;
      for (let i = 0; i < V.length - 1; i++) {
        if ((V[i] <= 0 && V[i+1] >= 0) || (V[i] >= 0 && V[i+1] <= 0)) {
          const dV = V[i+1] - V[i];
          jsc_exact = Math.abs(dV !== 0 ? J[i] + (0 - V[i]) * (J[i+1] - J[i]) / dV : J[i]);
          foundJsc = true;
          break;
        }
      }
      if (!foundJsc) jsc_exact = Math.abs(J[0]);

      // Voc = robust_voc
      let voc_exact = 0;
      let foundVoc = false;
      for (let i = 0; i < V.length - 1; i++) {
        if (J[i] * J[i+1] < 0) {
          voc_exact = Math.abs(V[i] - J[i] * (V[i+1] - V[i]) / (J[i+1] - J[i]));
          foundVoc = true;
          break;
        }
      }
      if (!foundVoc) voc_exact = Math.abs(V[V.length - 1]);

      // Pmax = argmax(V * J)
      let pmax = 0;
      let v_mpp = 0;
      let j_mpp = 0;
      V.forEach((v, idx) => {
        const power = v * J[idx];
        if (power > pmax) {
          pmax = power;
          v_mpp = v;
          j_mpp = J[idx];
        }
      });

      const ff = (voc_exact * jsc_exact !== 0) ? (pmax / (voc_exact * jsc_exact)) * 100 : 0;
      const pce = (pmax / lightIntensity) * 100;

      // Rs/Rsh from columns if present
      let rs = getVal(df[0], ['RS', 'Rs']);
      let rsh = getVal(df[0], ['RSH', 'Rsh']);
      if (isNaN(rs)) rs = 0;
      if (isNaN(rsh)) rsh = 0;

      if (rs === 0 || rsh === 0) {
        if (V.length > 2) {
          const dv_rs = V[V.length - 1] - V[V.length - 2];
          const dj_rs = J[J.length - 1] - J[J.length - 2];
          rs = dj_rs !== 0 ? Math.abs(dv_rs / dj_rs) : 0;

          const dv_rsh = V[1] - V[0];
          const dj_rsh = J[1] - J[0];
          rsh = dj_rsh !== 0 ? Math.abs(dv_rsh / dj_rsh) : 0;
        }
      }

      const metrics: Metrics = { jsc: jsc_exact, voc: voc_exact, ff, pce, rs, rsh, pmax, v_mpp, j_mpp };
      
      // Plot data: always positive as requested for v179 Doctoral Suite
      const plotData = V.map((v, idx) => ({
        V_plot: v,
        J_plot: J[idx]
      }));

      return { metrics, plotData };
    };

    const forProcessed = mode === 'bac' ? { metrics: null, plotData: [] } : processScan(forDataRaw);
    const bacProcessed = mode === 'for' ? { metrics: null, plotData: [] } : processScan(bacDataRaw);

    return {
      forward: forProcessed.metrics,
      backward: bacProcessed.metrics,
      rawData: {
        forward: forProcessed.plotData,
        backward: bacProcessed.plotData
      }
    };
  };

  const calculateStats = useCallback(() => {
    const groups = Array.from(new Set(results.map(r => r.group)));
    return groups.map(group => {
      const groupResults = results.filter(r => r.group === group);
      const metrics = groupResults.map(r => r.metrics.backward || r.metrics.forward).filter(Boolean) as Metrics[];
      
      const getStat = (key: keyof Metrics) => {
        const vals = metrics.map(m => m[key] as number);
        const mean = vals.reduce((a, b) => a + b, 0) / vals.length;
        const std = Math.sqrt(vals.map(x => Math.pow(x - mean, 2)).reduce((a, b) => a + b, 0) / vals.length);
        return { mean, std };
      };

      return {
        group,
        n: groupResults.length,
        pce: getStat('pce'),
        voc: getStat('voc'),
        jsc: getStat('jsc'),
        ff: getStat('ff'),
        rs: getStat('rs'),
        rsh: getStat('rsh')
      };
    });
  }, [results]);

  const exportAsPNG = async (elementId: string, fileName: string) => {
    const element = document.getElementById(elementId);
    if (!element) return;
    
    const canvas = await html2canvas(element, {
      backgroundColor: '#ffffff',
      scale: 4, // High resolution (approx 400 DPI)
      logging: false,
      useCORS: true
    });
    
    const link = document.createElement('a');
    link.download = `${fileName}.png`;
    link.href = canvas.toDataURL('image/png');
    link.click();
  };

  const exportDoctoralReport = () => {
    const wb = XLSX.utils.book_new();
    const groupOrder = conditions.map(c => c.name);
    
    // Sort results by group order and cell/subcell
    const sortedResults = [...results].sort((a, b) => {
      const groupA = groupOrder.indexOf(a.group);
      const groupB = groupOrder.indexOf(b.group);
      if (groupA !== groupB) return groupA - groupB;
      return a.cellNum.localeCompare(b.cellNum) || a.subNum.localeCompare(b.subNum);
    });

    const finalRows: any[] = [{}]; // Start with an empty row as per original logic

    groupOrder.forEach(groupName => {
      const groupResults = sortedResults.filter(r => r.group === groupName);
      if (groupResults.length > 0) {
        groupResults.forEach(r => {
          // Backward first, then Forward
          const scans = [
            { dir: 'Backward', metrics: r.metrics.backward },
            { dir: 'Forward', metrics: r.metrics.forward }
          ];

          scans.forEach(scan => {
            if (scan.metrics) {
              finalRows.push({
                'Group': r.group,
                'Cell': r.cellNum,
                'Subcell': r.subNum,
                'Scan dir.': scan.dir,
                'Voc (V)': scan.metrics.voc,
                'Jsc (mA/cm2)': scan.metrics.jsc,
                'FF (%)': scan.metrics.ff,
                'PCE (%)': scan.metrics.pce,
                'Rs (ohm.cm2)': scan.metrics.rs,
                'Rsh (ohm.cm2)': scan.metrics.rsh,
                'V at MPP (V)': scan.metrics.v_mpp,
                'J at MPP (mA/cm2)': scan.metrics.j_mpp,
              });
            }
          });
        });
        // Insert empty row after each group
        finalRows.push({});
      }
    });

    const ws = XLSX.utils.json_to_sheet(finalRows, { skipHeader: false });
    XLSX.utils.book_append_sheet(wb, ws, "Reporte Doctoral");
    
    XLSX.writeFile(wb, "report_completo.xlsx");
  };

  // Champions logic
  const champions = useMemo(() => {
    const groupMap = new Map<string, AnalysisResult>();
    results.forEach(r => {
      const currentChamp = groupMap.get(r.group);
      const metrics = r.metrics.backward || r.metrics.forward;
      const pce = metrics?.pce || 0;
      
      const currentMetrics = currentChamp?.metrics.backward || currentChamp?.metrics.forward;
      const currentPce = currentMetrics?.pce || 0;
      
      if (!currentChamp || pce > currentPce) {
        groupMap.set(r.group, r);
      }
    });
    return Array.from(groupMap.values());
  }, [results]);

  // Dynamic Steps Logic v179 Doctoral
  const getNiceStep = (maxVal: number) => {
    if (maxVal <= 0) return 1.0;
    const rawStep = maxVal / 5.0;
    const niceSteps = [0.1, 0.2, 0.5, 1, 2, 5, 10, 20, 50, 100];
    return niceSteps.reduce((prev, curr) => 
      Math.abs(curr - rawStep) < Math.abs(prev - rawStep) ? curr : prev
    );
  };

  const getDynamicSteps = (maxV: number, maxJ: number) => {
    return { stepX: getNiceStep(maxV), stepY: getNiceStep(maxJ) };
  };

  // Generate ticks for Recharts to mimic MultipleLocator
  const generateTicks = (max: number, step: number) => {
    const ticks = [];
    for (let i = 0; i <= max + (step * 0.1); i += step) {
      ticks.push(Number(i.toFixed(2)));
    }
    return ticks;
  };

  // Intercept Logic for JV Curves: Filter data to stay within (0,0) and (Voc, Jsc)
  // Extended slightly to avoid "weirdly cut" look as requested
  const getCleanJVData = (rawData: any[], metrics: Metrics | null) => {
    if (!metrics || !rawData) return [];
    const voc = metrics.voc;
    // Include points slightly outside [0, Voc] so the line physically touches the axes
    // We filter to a reasonable range to avoid plotting unnecessary data
    return rawData.filter(d => d.V_plot >= -0.1 && d.V_plot <= voc + 0.1);
  };

  const chartColors = ["#4C72B0", "#DD8452", "#55A868", "#C44E52", "#8172B3", "#937860", "#8172B3"];

  const BoxPlot = ({ 
    id, 
    title, 
    yLabel, 
    dataKey, 
    results, 
  }: { 
    id: string; 
    title: string; 
    yLabel: string; 
    dataKey: keyof Metrics; 
    results: AnalysisResult[];
  }) => {
    const groups = Array.from(new Set(results.map(r => r.group)));
    const allValues = results.map(r => (r.metrics.backward?.[dataKey] || r.metrics.forward?.[dataKey] || 0) as number);
    const rawMax = Math.max(...allValues);
    
    const stepY = getNiceStep(rawMax);
    const globalMax = rawMax * 1.15;
    const globalMin = 0; 
    
    // SVG Dimensions
    const width = 800;
    const height = 500;
    const margin = { top: 40, right: 40, left: 100, bottom: 100 };
    const plotWidth = width - margin.left - margin.right;
    const plotHeight = height - margin.top - margin.bottom;

    const yScale = (val: number) => plotHeight - ((val - globalMin) / (globalMax - globalMin)) * plotHeight;
    const xScale = (idx: number) => (idx + 0.5) * (plotWidth / groups.length);

    const yTicks = generateTicks(globalMax, stepY).filter(v => v >= globalMin && v <= globalMax);

    return (
      <Card className="p-6 bg-white overflow-hidden">
        <div className="flex items-center justify-between mb-4">
          <h3 className="text-sm font-bold flex items-center gap-2 text-zinc-800">
            <BarChart3 className="w-4 h-4 text-zinc-400" />
            {title}
          </h3>
          <button 
            onClick={() => exportAsPNG(`${id}-content`, id.replace(/-/g, '_'))}
            className="p-2 hover:bg-zinc-100 rounded-full transition-colors text-zinc-400 hover:text-zinc-900"
            title="Export as PNG"
          >
            <ImageIcon className="w-4 h-4" />
          </button>
        </div>
        
        <div id={`${id}-content`} className="relative w-full overflow-x-auto bg-white p-4">
          <svg viewBox={`0 0 ${width} ${height}`} className="w-full h-auto font-sans">
            {/* Plot Area Background & Grid */}
            <g transform={`translate(${margin.left}, ${margin.top})`}>
              {yTicks.map(tick => (
                <line 
                  key={tick}
                  x1={0} y1={yScale(tick)} x2={plotWidth} y2={yScale(tick)}
                  stroke="#ccc" strokeDasharray="3,3" strokeOpacity={0.4}
                />
              ))}
              
              {/* Box Frame */}
              <rect x={0} y={0} width={plotWidth} height={plotHeight} fill="none" stroke="#000" strokeWidth="2.5" />
              
              {/* Y-Axis Ticks (Inward) */}
              {yTicks.map(tick => (
                <React.Fragment key={tick}>
                  <line x1={0} y1={yScale(tick)} x2={10} y2={yScale(tick)} stroke="#000" strokeWidth="2.5" />
                  <line x1={plotWidth} y1={yScale(tick)} x2={plotWidth - 10} y2={yScale(tick)} stroke="#000" strokeWidth="2.5" />
                  {/* Minor Ticks */}
                  <line x1={0} y1={yScale(tick + stepY/2)} x2={5} y2={yScale(tick + stepY/2)} stroke="#000" strokeWidth="1.5" opacity={0.6} />
                  <line x1={plotWidth} y1={yScale(tick + stepY/2)} x2={plotWidth - 5} y2={yScale(tick + stepY/2)} stroke="#000" strokeWidth="1.5" opacity={0.6} />
                  
                  <text x={-15} y={yScale(tick)} textAnchor="end" alignmentBaseline="middle" className="text-[16px] font-bold fill-zinc-900">
                    {tick.toFixed(dataKey === 'voc' ? 2 : 1)}
                  </text>
                </React.Fragment>
              ))}

              {/* X-Axis Label */}
              <text x={plotWidth/2} y={plotHeight + 80} textAnchor="middle" className="text-[18px] font-bold fill-zinc-900 italic">
                Condition
              </text>

              {/* Y-Axis Label */}
              <text transform={`translate(-80, ${plotHeight/2}) rotate(-90)`} textAnchor="middle" className="text-[20px] font-bold fill-zinc-900 italic">
                {yLabel}
              </text>

              {/* Groups */}
              {groups.map((group, idx) => {
                const groupResults = results.filter(r => r.group === group);
                const vals = groupResults.map(r => (r.metrics.backward?.[dataKey] || r.metrics.forward?.[dataKey] || 0) as number);
                const max = Math.max(...vals);
                const min = Math.min(...vals);
                const avg = vals.reduce((a, b) => a + b, 0) / vals.length;
                const sorted = [...vals].sort((a, b) => a - b);
                const q1 = sorted[Math.floor(sorted.length * 0.25)];
                const q3 = sorted[Math.floor(sorted.length * 0.75)];
                const median = sorted[Math.floor(sorted.length * 0.5)];
                const color = chartColors[idx % chartColors.length];
                const x = xScale(idx);

                return (
                  <g key={group}>
                    {/* X-Axis Ticks (Inward) */}
                    <line x1={x} y1={plotHeight} x2={x} y2={plotHeight - 10} stroke="#000" strokeWidth="2.5" />
                    <line x1={x} y1={0} x2={x} y2={10} stroke="#000" strokeWidth="2.5" />

                    {/* Group Label */}
                    <text transform={`translate(${x}, ${plotHeight + 15}) rotate(45)`} textAnchor="start" className="text-[14px] font-bold fill-zinc-900">
                      {group}
                    </text>
                    
                    {/* Sample Count (n) at the top */}
                    <text x={x} y={-10} textAnchor="middle" className="text-[12px] font-bold fill-zinc-600">
                      n = {vals.length}
                    </text>

                    {/* Mean Label */}
                    <text x={x} y={yScale(max) - 15} textAnchor="middle" className="text-[14px] font-bold fill-zinc-900">
                      {avg.toFixed(2)}
                    </text>

                    {/* Whisker */}
                    <line x1={x} y1={yScale(min)} x2={x} y2={yScale(max)} stroke="#444" strokeWidth="1.5" />
                    <line x1={x - 15} y1={yScale(min)} x2={x + 15} y2={yScale(min)} stroke="#444" strokeWidth="1.5" />
                    <line x1={x - 15} y1={yScale(max)} x2={x + 15} y2={yScale(max)} stroke="#444" strokeWidth="1.5" />

                    {/* Box (Wider: 80px) */}
                    <rect 
                      x={x - 40} y={yScale(q3)} width={80} height={yScale(q1) - yScale(q3)} 
                      fill={color} stroke="#000" strokeWidth="2"
                    />
                    
                    {/* Median */}
                    <line x1={x - 40} y1={yScale(median)} x2={x + 40} y2={yScale(median)} stroke="#000" strokeWidth="2.5" />

                    {/* Swarm Points */}
                    {vals.map((v, vIdx) => (
                      <circle 
                        key={vIdx}
                        cx={x + (Math.sin(vIdx * 123.45) * 20)}
                        cy={yScale(v)}
                        r={4.5}
                        fill={color}
                        stroke="rgba(0,0,0,0.3)"
                        strokeWidth="1"
                        filter="brightness(0.6)"
                      />
                    ))}

                    {/* Mean Dot */}
                    <circle cx={x} cy={yScale(avg)} r={5} fill="#fff" stroke="#000" strokeWidth="2" />
                  </g>
                );
              })}
            </g>
          </svg>
        </div>
      </Card>
    );
  };

  return (
    <div className="min-h-screen bg-zinc-50 text-zinc-900 font-sans selection:bg-zinc-900 selection:text-white">
      {/* Header */}
      <header className="bg-white border-b border-zinc-200 sticky top-0 z-50">
        <div className="max-w-7xl mx-auto px-6 h-16 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 bg-zinc-900 rounded-lg flex items-center justify-center">
              <Activity className="text-white w-6 h-6" />
            </div>
            <div>
              <h1 className="text-lg font-bold tracking-tight">Solar Cell Analyzer</h1>
              <p className="text-[10px] text-zinc-500 uppercase tracking-widest font-semibold">Doctoral Research Suite v2.0</p>
            </div>
          </div>
          
          <nav className="flex items-center gap-1 bg-zinc-100 p-1 rounded-lg">
            <button 
              onClick={() => setActiveTab('upload')}
              className={`px-4 py-1.5 text-sm font-medium rounded-md transition-all ${activeTab === 'upload' ? 'bg-white shadow-sm text-zinc-900' : 'text-zinc-500 hover:text-zinc-700'}`}
            >
              Upload
            </button>
            <button 
              onClick={() => setActiveTab('results')}
              disabled={results.length === 0}
              className={`px-4 py-1.5 text-sm font-medium rounded-md transition-all ${activeTab === 'results' ? 'bg-white shadow-sm text-zinc-900' : 'text-zinc-500 hover:text-zinc-700 disabled:opacity-50'}`}
            >
              Results
            </button>
            <button 
              onClick={() => setActiveTab('charts')}
              disabled={results.length === 0}
              className={`px-4 py-1.5 text-sm font-medium rounded-md transition-all ${activeTab === 'charts' ? 'bg-white shadow-sm text-zinc-900' : 'text-zinc-500 hover:text-zinc-700 disabled:opacity-50'}`}
            >
              Analytics
            </button>
          </nav>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-6 py-8">
        <AnimatePresence mode="wait">
          {activeTab === 'upload' && (
            <motion.div 
              key="upload"
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
              className="grid grid-cols-1 lg:grid-cols-3 gap-8"
            >
              {/* Configuration */}
              <div className="lg:col-span-1 space-y-6">
                <Card className="p-6">
                  <div className="flex items-center gap-2 mb-6">
                    <Settings className="w-5 h-5 text-zinc-400" />
                    <h2 className="font-bold">Condition Manager</h2>
                  </div>
                  
                  <div className="space-y-4">
                    <div className="p-3 bg-zinc-50 rounded-lg border border-zinc-100 space-y-3">
                      <div>
                        <label className="block text-[10px] font-bold text-zinc-400 uppercase tracking-widest mb-1">Condition Name</label>
                        <input 
                          type="text" 
                          value={newCondName}
                          onChange={(e) => setNewCondName(e.target.value)}
                          className="w-full px-3 py-1.5 bg-white border border-zinc-200 rounded-md focus:outline-none focus:ring-2 focus:ring-zinc-900/5 text-sm"
                          placeholder="e.g. Control"
                        />
                      </div>
                      <div>
                        <label className="block text-[10px] font-bold text-zinc-400 uppercase tracking-widest mb-1">Cell IDs (CSV)</label>
                        <input 
                          type="text" 
                          value={newCondCells}
                          onChange={(e) => setNewCondCells(e.target.value)}
                          className="w-full px-3 py-1.5 bg-white border border-zinc-200 rounded-md focus:outline-none focus:ring-2 focus:ring-zinc-900/5 text-sm font-mono"
                          placeholder="e.g. 5,6,7"
                        />
                      </div>
                      <button 
                        onClick={addCondition}
                        className="w-full py-2 bg-zinc-100 hover:bg-zinc-200 text-zinc-900 text-xs font-bold rounded-md transition-colors"
                      >
                        + Add Condition
                      </button>
                    </div>

                    <div className="space-y-2 max-h-[200px] overflow-y-auto pr-1">
                      {conditions.map(c => (
                        <div key={c.id} className="flex items-center justify-between p-2 bg-white border border-zinc-100 rounded-md shadow-sm">
                          <div className="truncate pr-2">
                            <p className="text-xs font-bold truncate">{c.name}</p>
                            <p className="text-[10px] text-zinc-400 font-mono truncate">Cells: {c.cells}</p>
                          </div>
                          <button onClick={() => removeCondition(c.id)} className="text-zinc-300 hover:text-red-500 transition-colors">
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      ))}
                    </div>
                    
                    <div className="pt-2 border-t border-zinc-100 space-y-4">
                      <div>
                        <label className="block text-[10px] font-bold text-zinc-400 uppercase tracking-widest mb-2">Architecture</label>
                        <div className="flex bg-zinc-100 p-1 rounded-lg">
                          <button 
                            onClick={() => setIsPinArch(true)}
                            className={`flex-1 py-1.5 text-xs font-bold rounded-md transition-all ${isPinArch ? 'bg-white shadow-sm text-zinc-900' : 'text-zinc-500'}`}
                          >
                            PIN
                          </button>
                          <button 
                            onClick={() => setIsPinArch(false)}
                            className={`flex-1 py-1.5 text-xs font-bold rounded-md transition-all ${!isPinArch ? 'bg-white shadow-sm text-zinc-900' : 'text-zinc-500'}`}
                          >
                            NIP
                          </button>
                        </div>
                      </div>

                      <div>
                        <label className="block text-[10px] font-bold text-zinc-400 uppercase tracking-widest mb-2">Scan Mode</label>
                        <select 
                          value={scanMode}
                          onChange={(e) => setScanMode(e.target.value as any)}
                          className="w-full px-3 py-2 bg-zinc-50 border border-zinc-200 rounded-lg focus:outline-none text-sm font-medium"
                        >
                          <option value="both">Both Scans</option>
                          <option value="for">Forward Only</option>
                          <option value="bac">Backward Only</option>
                        </select>
                      </div>

                      <div>
                        <label className="block text-[10px] font-bold text-zinc-400 uppercase tracking-widest mb-2">Standard Pin (mW/cm²)</label>
                        <input 
                          type="number" 
                          value={pin}
                          onChange={(e) => setPin(Number(e.target.value))}
                          className="w-full px-3 py-2 bg-zinc-50 border border-zinc-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-zinc-900/10 focus:border-zinc-900 transition-all font-mono text-sm"
                        />
                      </div>
                    </div>

                    <div className="pt-2">
                      <button 
                        onClick={runAnalysis}
                        disabled={files.length === 0 || isAnalyzing || conditions.length === 0}
                        className="w-full bg-zinc-900 text-white py-3 rounded-xl font-bold flex items-center justify-center gap-2 hover:bg-zinc-800 transition-all disabled:opacity-50 disabled:cursor-not-allowed"
                      >
                        {isAnalyzing ? (
                          <div className="w-5 h-5 border-2 border-white/30 border-t-white rounded-full animate-spin" />
                        ) : (
                          <Play className="w-4 h-4 fill-current" />
                        )}
                        {isAnalyzing ? "Processing..." : "Run Analysis"}
                      </button>
                    </div>
                  </div>
                </Card>

                <div className="p-4 bg-zinc-900 text-white rounded-xl shadow-lg">
                  <div className="flex items-start gap-3">
                    <Info className="w-5 h-5 text-zinc-400 mt-0.5" />
                    <div>
                      <h3 className="text-sm font-bold mb-1">Experimental Manager</h3>
                      <p className="text-xs text-zinc-400 leading-relaxed">
                        Files should follow the pattern: <br/>
                        <code className="text-emerald-400">{"{CellID}{SubcellID}.xls"}</code>
                      </p>
                    </div>
                  </div>
                </div>
              </div>

              {/* File Dropzone */}
              <div className="lg:col-span-2 space-y-6">
                <div 
                  className="relative group border-2 border-dashed border-zinc-200 rounded-2xl p-12 flex flex-col items-center justify-center bg-white hover:bg-zinc-50 hover:border-zinc-300 transition-all cursor-pointer"
                  onClick={() => document.getElementById('file-upload')?.click()}
                >
                  <input 
                    id="file-upload"
                    type="file" 
                    multiple 
                    accept=".xls,.xlsx"
                    className="hidden"
                    onChange={handleFileChange}
                  />
                  <div className="w-16 h-16 bg-zinc-100 rounded-full flex items-center justify-center mb-4 group-hover:scale-110 transition-transform">
                    <Upload className="w-8 h-8 text-zinc-400" />
                  </div>
                  <h3 className="text-lg font-bold mb-1">Upload JV Data</h3>
                  <p className="text-sm text-zinc-500">Drag and drop your Excel files here, or click to browse</p>
                </div>

                {files.length > 0 && (
                  <Card>
                    <div className="p-4 border-b border-zinc-100 flex items-center justify-between bg-zinc-50/50">
                      <h3 className="text-sm font-bold flex items-center gap-2">
                        <FileSpreadsheet className="w-4 h-4 text-zinc-400" />
                        Queue ({files.length} files)
                      </h3>
                      <button 
                        onClick={() => setFiles([])}
                        className="text-xs font-bold text-red-500 hover:text-red-600 flex items-center gap-1"
                      >
                        <Trash2 className="w-3 h-3" /> Clear All
                      </button>
                    </div>
                    <div className="max-h-[400px] overflow-y-auto divide-y divide-zinc-100">
                      {files.map((file, idx) => (
                        <div key={idx} className="p-4 flex items-center justify-between hover:bg-zinc-50 transition-colors">
                          <div className="flex items-center gap-3">
                            <div className="w-8 h-8 bg-emerald-50 text-emerald-600 rounded flex items-center justify-center text-[10px] font-bold">XLS</div>
                            <div>
                              <p className="text-sm font-medium truncate max-w-[300px]">{file.name}</p>
                              <p className="text-[10px] text-zinc-400 uppercase font-bold">{(file.size / 1024).toFixed(1)} KB</p>
                            </div>
                          </div>
                          <button 
                            onClick={(e) => { e.stopPropagation(); removeFile(idx); }}
                            className="p-2 text-zinc-400 hover:text-red-500 transition-colors"
                          >
                            <Trash2 className="w-4 h-4" />
                          </button>
                        </div>
                      ))}
                    </div>
                  </Card>
                )}
              </div>
            </motion.div>
          )}

          {activeTab === 'results' && (
            <motion.div 
              key="results"
              initial={{ opacity: 0, x: 20 }}
              animate={{ opacity: 1, x: 0 }}
              exit={{ opacity: 0, x: -20 }}
              className="space-y-6"
            >
              <div className="flex items-center justify-between">
                <div>
                  <h2 className="text-2xl font-bold tracking-tight">Analysis Results</h2>
                  <p className="text-sm text-zinc-500">Overview of all processed solar cell samples</p>
                </div>
                <button 
                  onClick={exportDoctoralReport}
                  className="bg-white border border-zinc-200 px-4 py-2 rounded-lg text-sm font-bold flex items-center gap-2 hover:bg-zinc-50 transition-all shadow-sm"
                >
                  <Download className="w-4 h-4" /> Export Report
                </button>
              </div>

              <div className="grid grid-cols-1 xl:grid-cols-4 gap-8">
                {/* Results List */}
                <div className="xl:col-span-1 space-y-4">
                  <Card className="max-h-[700px] overflow-y-auto">
                    <div className="sticky top-0 bg-white p-4 border-b border-zinc-100 z-10">
                      <h3 className="text-xs font-bold text-zinc-400 uppercase tracking-widest">Samples</h3>
                    </div>
                    <div className="divide-y divide-zinc-100">
                      {results.map((res, idx) => (
                        <button 
                          key={idx}
                          onClick={() => setSelectedResult(res)}
                          className={`w-full p-4 text-left flex items-center justify-between hover:bg-zinc-50 transition-all ${selectedResult?.fileName === res.fileName ? 'bg-zinc-50 border-r-4 border-zinc-900' : ''}`}
                        >
                          <div>
                            <p className="text-xs font-bold text-zinc-400 mb-1">{res.group}</p>
                            <p className="text-sm font-bold truncate max-w-[150px]">{res.fileName}</p>
                          </div>
                          <div className="text-right">
                            <p className="text-xs font-mono font-bold text-emerald-600">
                              {((res.metrics.backward?.pce || res.metrics.forward?.pce) || 0).toFixed(1)}%
                            </p>
                            <ChevronRight className="w-4 h-4 text-zinc-300 ml-auto" />
                          </div>
                        </button>
                      ))}
                    </div>
                  </Card>
                </div>

                {/* Detail View */}
                <div className="xl:col-span-3">
                  {selectedResult ? (
                    <div className="space-y-6">
                      <Card className="p-8">
                        <div className="flex flex-col md:flex-row md:items-end justify-between gap-6 mb-8 pb-8 border-b border-zinc-100">
                          <div>
                            <span className="inline-block px-2 py-1 bg-zinc-900 text-white text-[10px] font-bold rounded uppercase tracking-widest mb-3">
                              {selectedResult.group}
                            </span>
                            <h2 className="text-3xl font-bold tracking-tight">{selectedResult.fileName}</h2>
                            <p className="text-zinc-500 mt-1">Cell: {selectedResult.cellNum} • Subcell: {selectedResult.subNum}</p>
                          </div>
                          <div className="flex items-center gap-4">
                            <div className="text-right">
                              <p className="text-[10px] font-bold text-zinc-400 uppercase tracking-widest">Champion PCE</p>
                              <p className="text-4xl font-mono font-black text-zinc-900">
                                {((selectedResult.metrics.backward?.pce || selectedResult.metrics.forward?.pce) || 0).toFixed(2)}%
                              </p>
                            </div>
                          </div>
                        </div>

                        <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-8">
                          {(() => {
                            const m = selectedResult.metrics.backward || selectedResult.metrics.forward;
                            return (
                              <>
                                <MetricBadge label="Voc" value={m?.voc || 0} unit="V" />
                                <MetricBadge label="Jsc" value={m?.jsc || 0} unit="mA/cm²" />
                                <MetricBadge label="FF" value={m?.ff || 0} unit="%" />
                                <MetricBadge label="Rs" value={m?.rs || 0} unit="Ω·cm²" />
                              </>
                            );
                          })()}
                        </div>

                        <div className="h-[400px] w-full mt-8">
                          <h3 className="text-sm font-bold mb-4 flex items-center gap-2">
                            <Activity className="w-4 h-4 text-zinc-400" />
                            JV Characteristic Curve ({isPinArch ? 'PIN' : 'NIP'} Architecture)
                          </h3>
                          {(() => {
                            const metrics = selectedResult.metrics.backward || selectedResult.metrics.forward;
                            const maxV = (metrics?.voc || 1) * 1.1;
                            const maxJ = (metrics?.jsc || 20) * 1.1;
                            const { stepX, stepY } = getDynamicSteps(maxV, maxJ);
                            const xTicks = generateTicks(maxV, stepX);
                            const yTicks = generateTicks(maxJ, stepY);

                            return (
                              <ResponsiveContainer width="100%" height="100%">
                                <LineChart margin={{ top: 10, right: 30, left: 20, bottom: 30 }}>
                                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f0f0f0" />
                                  <XAxis 
                                    dataKey="V_plot" 
                                    type="number" 
                                    domain={[0, maxV]}
                                    ticks={xTicks}
                                    tickFormatter={(val) => val.toFixed(2)}
                                    tick={{ fontSize: 14, fontWeight: 500, fill: '#000' }}
                                    label={{ value: 'Voltage (V)', position: 'bottom', offset: 10, style: { fontWeight: 700, fontSize: 16, fill: '#000' } }}
                                    axisLine={{ strokeWidth: 2.2, stroke: '#000' }}
                                    tickLine={{ strokeWidth: 2.2, stroke: '#000', transform: 'translate(0, -6)' }}
                                  />
                                  <YAxis 
                                    domain={[0, maxJ]}
                                    ticks={yTicks}
                                    tickFormatter={(val) => val.toFixed(1)}
                                    tick={{ fontSize: 14, fontWeight: 500, fill: '#000' }}
                                    label={{ value: 'Current Density (mA/cm²)', angle: -90, position: 'insideLeft', offset: 0, style: { fontWeight: 700, fontSize: 16, fill: '#000' } }}
                                    axisLine={{ strokeWidth: 2.2, stroke: '#000' }}
                                    tickLine={{ strokeWidth: 2.2, stroke: '#000', transform: 'translate(6, 0)' }}
                                  />
                                  <Tooltip 
                                    contentStyle={{ borderRadius: '8px', border: '1px solid #e5e5e5' }}
                                    formatter={(val: number) => [val.toFixed(2), 'Current']}
                                  />
                                  <Legend verticalAlign="top" align="right" iconType="plainline" />
                                  <ReferenceLine y={0} stroke="#000" strokeWidth={2.2} />
                                  <ReferenceLine x={0} stroke="#000" strokeWidth={2.2} />
                                  
                                  <Line 
                                    data={getCleanJVData(selectedResult.metrics.rawData.backward, selectedResult.metrics.backward)}
                                    type="monotone" 
                                    dataKey="J_plot" 
                                    name="Backward Scan" 
                                    stroke="#000" 
                                    strokeWidth={3} 
                                    dot={false}
                                    connectNulls
                                  />
                                  <Line 
                                    data={getCleanJVData(selectedResult.metrics.rawData.forward, selectedResult.metrics.forward)}
                                    type="monotone" 
                                    dataKey="J_plot" 
                                    name="Forward Scan" 
                                    stroke="#E64B35" 
                                    strokeWidth={2.2} 
                                    strokeDasharray="5 5"
                                    dot={false} 
                                    connectNulls
                                  />
                                </LineChart>
                              </ResponsiveContainer>
                            );
                          })()}
                        </div>
                      </Card>
                    </div>
                  ) : (
                    <div className="h-full flex flex-col items-center justify-center text-zinc-400 border-2 border-dashed border-zinc-200 rounded-2xl p-12">
                      <BarChart3 className="w-12 h-12 mb-4 opacity-20" />
                      <p className="font-medium">Select a sample to view detailed metrics and curves</p>
                    </div>
                  )}
                </div>
              </div>
            </motion.div>
          )}

          {activeTab === 'charts' && (
            <motion.div 
              key="charts"
              initial={{ opacity: 0, scale: 0.98 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.98 }}
              className="space-y-8"
            >
              <div className="flex items-center justify-between">
                <div>
                  <h2 className="text-2xl font-bold tracking-tight">Comparative Analytics</h2>
                  <p className="text-sm text-zinc-500">Publication-ready scientific visualizations (v179 Doctoral Suite)</p>
                </div>
              </div>

              <div className="grid grid-cols-1 gap-8">
                {/* Champions JV */}
                <Card className="p-6 bg-white" id="jv-curves-chart">
                  <div className="flex items-center justify-between mb-6">
                    <h3 className="text-sm font-bold flex items-center gap-2 text-zinc-800">
                      <Activity className="w-4 h-4 text-zinc-400" />
                      Champion JV Curves
                    </h3>
                    <button 
                      onClick={() => exportAsPNG('jv-curves-chart', 'Champion_JV_Curves')}
                      className="p-2 hover:bg-zinc-100 rounded-full transition-colors text-zinc-400 hover:text-zinc-900"
                      title="Export as PNG"
                    >
                      <ImageIcon className="w-4 h-4" />
                    </button>
                  </div>
                  <div className="h-[600px] relative">
                    {(() => {
                      const maxV_raw = Math.max(...champions.map(c => {
                        const m = c.metrics.backward || c.metrics.forward;
                        return m?.voc || 0;
                      }));
                      const maxJ_raw = Math.max(...champions.map(c => {
                        const m = c.metrics.backward || c.metrics.forward;
                        return m?.jsc || 0;
                      }));
                      
                      const { stepX, stepY } = getDynamicSteps(maxV_raw, maxJ_raw);
                      
                      const maxV = maxV_raw * 1.15;
                      const maxJ = maxJ_raw * 1.15;
                      
                      const xTicks = generateTicks(maxV, stepX);
                      const yTicks = generateTicks(maxJ, stepY);

                      // SVG Dimensions
                      const width = 900;
                      const height = 600;
                      const margin = { top: 50, right: 50, left: 100, bottom: 100 };
                      const plotWidth = width - margin.left - margin.right;
                      const plotHeight = height - margin.top - margin.bottom;

                      const xScale = (v: number) => (v / maxV) * plotWidth;
                      const yScale = (j: number) => plotHeight - (j / maxJ) * plotHeight;

                      return (
                        <div className="w-full h-full flex flex-col items-center justify-center bg-white rounded-xl p-4">
                          <div className="w-full flex justify-end mb-2">
                            <button 
                              onClick={() => exportAsPNG('champion-jv-chart-content', 'champion_jv_curves')}
                              className="p-2 hover:bg-zinc-100 rounded-full transition-colors text-zinc-400 hover:text-zinc-900"
                              title="Export as PNG"
                            >
                              <ImageIcon className="w-5 h-5" />
                            </button>
                          </div>
                          <div id="champion-jv-chart-content" className="bg-white p-4">
                            <svg viewBox={`0 0 ${width} ${height}`} className="w-full h-auto font-sans select-none">
                            <g transform={`translate(${margin.left}, ${margin.top})`}>
                              {/* Grid Lines */}
                              {yTicks.map(tick => (
                                <line 
                                  key={`grid-y-${tick}`}
                                  x1={0} y1={yScale(tick)} x2={plotWidth} y2={yScale(tick)}
                                  stroke="#eee" strokeWidth="1"
                                />
                              ))}
                              {xTicks.map(tick => (
                                <line 
                                  key={`grid-x-${tick}`}
                                  x1={xScale(tick)} y1={0} x2={xScale(tick)} y2={plotHeight}
                                  stroke="#eee" strokeWidth="1"
                                />
                              ))}

                              {/* Box Frame */}
                              <rect x={0} y={0} width={plotWidth} height={plotHeight} fill="none" stroke="#000" strokeWidth="3" />

                              {/* Ticks & Labels - Y Axis */}
                              {yTicks.map(tick => (
                                <React.Fragment key={`tick-y-${tick}`}>
                                  <line x1={0} y1={yScale(tick)} x2={12} y2={yScale(tick)} stroke="#000" strokeWidth="3" />
                                  <line x1={plotWidth} y1={yScale(tick)} x2={plotWidth - 12} y2={yScale(tick)} stroke="#000" strokeWidth="3" />
                                  <text x={-15} y={yScale(tick)} textAnchor="end" alignmentBaseline="middle" className="text-[18px] font-bold fill-black">
                                    {tick.toFixed(1)}
                                  </text>
                                </React.Fragment>
                              ))}

                              {/* Ticks & Labels - X Axis */}
                              {xTicks.map(tick => (
                                <React.Fragment key={`tick-x-${tick}`}>
                                  <line x1={xScale(tick)} y1={plotHeight} x2={xScale(tick)} y2={plotHeight - 12} stroke="#000" strokeWidth="3" />
                                  <line x1={xScale(tick)} y1={0} x2={xScale(tick)} y2={12} stroke="#000" strokeWidth="3" />
                                  <text x={xScale(tick)} y={plotHeight + 30} textAnchor="middle" className="text-[18px] font-bold fill-black">
                                    {tick.toFixed(2)}
                                  </text>
                                </React.Fragment>
                              ))}

                              {/* Axis Titles - Perfectly Centered */}
                              <text 
                                x={plotWidth / 2} 
                                y={plotHeight + 80} 
                                textAnchor="middle" 
                                className="text-[24px] font-bold italic fill-black"
                              >
                                Voltage (V)
                              </text>
                              <text 
                                transform={`translate(-75, ${plotHeight / 2}) rotate(-90)`} 
                                textAnchor="middle" 
                                className="text-[24px] font-bold italic fill-black"
                              >
                                Current Density (mA/cm²)
                              </text>

                              {/* JV Curves - Clipped to Box */}
                              <defs>
                                <clipPath id="plot-clip">
                                  <rect x={0} y={0} width={plotWidth} height={plotHeight} />
                                </clipPath>
                              </defs>
                              
                              <g clipPath="url(#plot-clip)">
                                {champions.map((champ, idx) => {
                                  const metrics = champ.metrics.backward || champ.metrics.forward;
                                  const rawData = champ.metrics.rawData.backward.length > 0 
                                    ? champ.metrics.rawData.backward 
                                    : champ.metrics.rawData.forward;
                                    
                                  const data = getCleanJVData(rawData, metrics);
                                  if (data.length < 2) return null;
                                  
                                  const points = data
                                    .map(d => `${xScale(d.V_plot)},${yScale(d.J_plot)}`)
                                    .join(' ');

                                  return (
                                    <polyline 
                                      key={idx}
                                      points={points}
                                      fill="none"
                                      stroke={chartColors[idx % chartColors.length]}
                                      strokeWidth="4"
                                      strokeLinejoin="round"
                                      strokeLinecap="round"
                                    />
                                  );
                                })}
                              </g>

                              {/* Legend - Inside the Box */}
                              <g transform={`translate(${plotWidth - 250}, 30)`}>
                                <rect 
                                  x={0} y={0} width={230} height={champions.length * 30 + 20} 
                                  fill="white" stroke="#000" strokeWidth="2" fillOpacity="0.95"
                                />
                                {champions.map((champ, idx) => {
                                  const metrics = champ.metrics.backward || champ.metrics.forward;
                                  return (
                                    <g key={idx} transform={`translate(15, ${idx * 30 + 25})`}>
                                      <line x1={0} y1={0} x2={30} y2={0} stroke={chartColors[idx % chartColors.length]} strokeWidth="4" />
                                      <text x={40} y={5} className="text-[14px] font-bold fill-black">
                                        {`${champ.group} (${(metrics?.pce || 0).toFixed(1)}%)`}
                                      </text>
                                    </g>
                                  );
                                })}
                              </g>
                            </g>
                          </svg>
                          </div>
                        </div>
                      );
                    })()}
                  </div>
                </Card>

                <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                  <BoxPlot 
                    id="jsc-distribution" 
                    title="Jsc Distribution (mA/cm²)" 
                    yLabel="J_SC (mA/cm²)" 
                    dataKey="jsc" 
                    results={results} 
                  />

                  <BoxPlot 
                    id="voc-distribution" 
                    title="Voc Distribution (V)" 
                    yLabel="V_OC (V)" 
                    dataKey="voc" 
                    results={results} 
                  />

                  <BoxPlot 
                    id="ff-distribution" 
                    title="Fill Factor Distribution (%)" 
                    yLabel="FF (%)" 
                    dataKey="ff" 
                    results={results} 
                  />

                  <BoxPlot 
                    id="pce-distribution" 
                    title="PCE Distribution (%)" 
                    yLabel="PCE (%)" 
                    dataKey="pce" 
                    results={results} 
                  />
                </div>
              </div>

              {/* Summary Statistics Table */}
              <Card className="p-8 bg-white overflow-hidden border-zinc-200">
                <div className="flex items-center justify-between mb-8">
                  <div className="flex items-center gap-3">
                    <div className="p-2 bg-zinc-900 rounded-lg">
                      <FileText className="w-5 h-5 text-white" />
                    </div>
                    <div>
                      <h3 className="text-lg font-bold text-zinc-900">Summary Statistics</h3>
                      <p className="text-xs text-zinc-500">Mean ± Standard Deviation per group</p>
                    </div>
                  </div>
                  <button 
                    onClick={() => exportAsPNG('summary-stats-table-content', 'Summary_Statistics')}
                    className="flex items-center gap-2 px-4 py-2 bg-zinc-100 hover:bg-zinc-200 text-zinc-900 rounded-full transition-all text-xs font-bold"
                  >
                    <ImageIcon className="w-4 h-4" />
                    Export Table PNG
                  </button>
                </div>

                <div id="summary-stats-table-content" className="overflow-x-auto bg-white p-4">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="border-b-2 border-zinc-900">
                        <th className="py-4 px-4 text-[11px] font-black uppercase tracking-widest text-zinc-400">Group</th>
                        <th className="py-4 px-4 text-[11px] font-black uppercase tracking-widest text-zinc-400 text-center">n</th>
                        <th className="py-4 px-4 text-[11px] font-black uppercase tracking-widest text-zinc-400">PCE (%)</th>
                        <th className="py-4 px-4 text-[11px] font-black uppercase tracking-widest text-zinc-400">Voc (V)</th>
                        <th className="py-4 px-4 text-[11px] font-black uppercase tracking-widest text-zinc-400">Jsc (mA/cm²)</th>
                        <th className="py-4 px-4 text-[11px] font-black uppercase tracking-widest text-zinc-400">FF (%)</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-zinc-100">
                      {calculateStats().map((stat, i) => (
                        <tr key={i} className="hover:bg-zinc-50/50 transition-colors">
                          <td className="py-4 px-4 font-bold text-zinc-900">{stat.group}</td>
                          <td className="py-4 px-4 text-center font-mono text-zinc-500">{stat.n}</td>
                          <td className="py-4 px-4 font-mono text-sm">
                            <span className="font-bold">{stat.pce.mean.toFixed(2)}</span>
                            <span className="text-zinc-400 ml-1">± {stat.pce.std.toFixed(2)}</span>
                          </td>
                          <td className="py-4 px-4 font-mono text-sm">
                            <span className="font-bold">{stat.voc.mean.toFixed(3)}</span>
                            <span className="text-zinc-400 ml-1">± {stat.voc.std.toFixed(3)}</span>
                          </td>
                          <td className="py-4 px-4 font-mono text-sm">
                            <span className="font-bold">{stat.jsc.mean.toFixed(2)}</span>
                            <span className="text-zinc-400 ml-1">± {stat.jsc.std.toFixed(2)}</span>
                          </td>
                          <td className="py-4 px-4 font-mono text-sm">
                            <span className="font-bold">{stat.ff.mean.toFixed(2)}</span>
                            <span className="text-zinc-400 ml-1">± {stat.ff.std.toFixed(2)}</span>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </Card>
            </motion.div>
          )}
        </AnimatePresence>
      </main>

      {/* Footer */}
      <footer className="mt-auto py-12 border-t border-zinc-200">
        <div className="max-w-7xl mx-auto px-6 flex flex-col md:flex-row items-center justify-between gap-6">
          <div className="flex items-center gap-3 opacity-40">
            <Activity className="w-5 h-5" />
            <span className="text-xs font-bold uppercase tracking-widest">Solar Cell Analyzer Suite</span>
          </div>
          <div className="text-[10px] text-zinc-400 uppercase tracking-widest font-bold text-center md:text-right">
            Designed for Precision Research & Scientific Publication Standards
          </div>
        </div>
      </footer>
    </div>
  );
}
