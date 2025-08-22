
import React, { useState, useEffect, useMemo, useRef } from 'react';
import ReactDOM from 'react-dom/client';
import { GoogleGenAI } from "@google/genai";

declare var Chart: any;
declare var XLSX: any;

// --- CONSTANTS ---
const COLORS = {
    primary: '#6a0dad', // Deep lilac for primary elements
    primary_light: '#c3a1e0',
    secondary: '#f4f7fa', // Light grey background
    white: '#ffffff',
    text_primary: '#2c3e50',
    text_secondary: '#555',
    border: '#e0e0e0',
    shadow: 'rgba(106, 13, 173, 0.1)',
    success: '#27ae60',
    warning: '#f39c12',
    danger: '#c0392b',
};

// --- HELPER FUNCTIONS ---
const formatCurrency = (value) => new Intl.NumberFormat('es-AR', { style: 'currency', currency: 'ARS' }).format(value || 0);
const formatNumber = (value) => new Intl.NumberFormat('es-AR').format(value || 0);

// --- STYLES COMPONENT ---
const AppStyles = () => (
    <style>{`
        :root {
            --primary-color: ${COLORS.primary};
            --primary-light-color: ${COLORS.primary_light};
            --secondary-color: ${COLORS.secondary};
            --white-color: ${COLORS.white};
            --text-primary-color: ${COLORS.text_primary};
            --text-secondary-color: ${COLORS.text_secondary};
            --border-color: ${COLORS.border};
            --shadow-light: 0 6px 18px ${COLORS.shadow};
            --shadow-heavy: 0 10px 25px rgba(106, 13, 173, 0.15);
        }
        * { box-sizing: border-box; }
        #root {
            width: 100%;
            min-height: 100vh;
            padding: 2rem;
            display: block;
        }
        .app-container {
            max-width: 1600px;
            margin: 0 auto;
            display: flex;
            flex-direction: column;
            gap: 2rem;
        }
        .header {
            display: flex;
            justify-content: space-between;
            align-items: flex-start;
            background: var(--white-color);
            padding: 1.5rem 2rem;
            border-radius: 12px;
            box-shadow: var(--shadow-light);
            border: 1px solid var(--border-color);
            flex-wrap: wrap;
            gap: 1.5rem;
        }
        .header-branding {
            flex-grow: 1;
        }
        .header-title {
            color: var(--primary-color);
            font-size: 2.5rem;
            font-weight: 800;
            margin: 0;
            line-height: 1;
        }
        .header-subtitle {
            font-size: 1rem;
            color: var(--text-secondary-color);
            margin: 0.25rem 0 0 0;
            font-weight: 400;
        }
        .header-nav-and-controls {
            display: flex;
            flex-direction: column;
            align-items: flex-end;
            gap: 1rem;
            flex-shrink: 0;
        }
        .view-selector {
            display: flex;
            gap: 0.5rem;
            background-color: var(--secondary-color);
            padding: 0.5rem;
            border-radius: 10px;
        }
        .btn-view {
            padding: 0.6rem 1.2rem;
            border: none;
            border-radius: 8px;
            font-size: 0.95rem;
            font-weight: 600;
            cursor: pointer;
            transition: all 0.2s ease-in-out;
            background-color: transparent;
            color: var(--text-secondary-color);
        }
        .btn-view.active {
            background-color: var(--white-color);
            color: var(--primary-color);
            box-shadow: 0 2px 6px rgba(0,0,0,0.1);
        }
        .controls {
            display: flex;
            gap: 1rem;
            flex-wrap: wrap;
        }
        .btn {
            padding: 0.75rem 1.5rem;
            border: none;
            border-radius: 8px;
            font-size: 1rem;
            font-weight: 600;
            cursor: pointer;
            transition: all 0.2s ease-in-out;
            text-align: center;
        }
        .btn-primary {
            background-color: var(--primary-color);
            background-image: linear-gradient(45deg, #6a0dad 0%, #8a2be2 100%);
            color: var(--white-color);
            box-shadow: 0 2px 8px rgba(106, 13, 173, 0.3);
        }
        .btn-primary:hover {
            opacity: 1;
            transform: translateY(-2px);
            box-shadow: 0 4px 12px rgba(106, 13, 173, 0.4);
        }
        .btn-secondary {
            background-color: #e0e0e0;
            color: var(--text-primary-color);
            border: 1px solid #ccc;
        }
        .btn-secondary:hover {
            background-color: #d1d1d1;
            transform: translateY(-2px);
        }
        .btn:disabled, .btn-secondary:disabled:hover {
            background-color: #ccc;
            cursor: not-allowed;
            transform: none;
            opacity: 0.7;
            color: #888;
            box-shadow: none;
        }
        input[type="file"] {
            display: none;
        }
        .dashboard-grid {
            display: grid;
            grid-template-columns: repeat(12, 1fr);
            gap: 2rem;
        }
        .card {
            background: var(--white-color);
            padding: 1.5rem;
            border-radius: 12px;
            box-shadow: var(--shadow-light);
            border: 1px solid var(--border-color);
            display: flex;
            flex-direction: column;
            transition: transform 0.3s ease, box-shadow 0.3s ease;
        }
        .card:hover {
            transform: translateY(-5px);
            box-shadow: var(--shadow-heavy);
        }

        /* Spanning grid items */
        .kpi-card { grid-column: span 3; }
        .chart-card-pie { grid-column: span 4; }
        .chart-card-bar { grid-column: span 8; }
        .chart-card-hbar { grid-column: span 4; }
        .chart-card-line { grid-column: span 8; }
        .table-card { grid-column: span 12; }

        /* Responsive Grid */
        @media (max-width: 1200px) {
            .kpi-card { grid-column: span 6; }
            .chart-card-pie, .chart-card-bar, .chart-card-hbar, .chart-card-line { 
                grid-column: span 12; 
            }
        }
        @media (max-width: 992px) {
             .header {
                flex-direction: column;
                align-items: stretch;
             }
             .header-nav-and-controls {
                flex-direction: row;
                justify-content: space-between;
                align-items: center;
                width: 100%;
             }
        }
        @media (max-width: 768px) {
            #root { padding: 1rem; }
            .header { flex-direction: column; gap: 1.5rem; align-items: stretch; }
            .header-branding { text-align: center; }
            .header-nav-and-controls {
                flex-direction: column;
                align-items: stretch;
            }
            .view-selector { justify-content: center;}
            .controls { flex-direction: column; width: 100%; align-items: stretch; }
            .dashboard-grid { grid-template-columns: 1fr; }
            .kpi-card, .chart-card-pie, .chart-card-bar, .chart-card-hbar, .chart-card-line, .table-card {
                grid-column: span 1 !important;
            }
        }

        .kpi-card h3 {
            margin: 0 0 0.5rem 0;
            color: var(--text-secondary-color);
            font-size: 1rem;
            font-weight: 500;
        }
        .kpi-card .value {
            font-size: 2.25rem;
            font-weight: 700;
            color: var(--primary-color);
            margin: 0;
            display: flex;
            align-items: baseline;
        }
        .kpi-card .value .unit {
            font-size: 1.25rem;
            font-weight: 500;
            color: var(--text-secondary-color);
            margin-left: 0.5rem;
        }
        .kpi-card .value.good { color: ${COLORS.success}; }
        .kpi-card .value.warning { color: ${COLORS.warning}; }
        .kpi-card .value.danger { color: ${COLORS.danger}; }
        .kpi-subtitle {
            font-size: 0.85rem;
            color: var(--text-secondary-color);
            margin: -0.25rem 0 0 0;
            font-weight: 400;
        }
        
        .sales-breakdown-card {
            gap: 1rem;
        }
        .sales-breakdown-card h3 {
            margin: 0;
            color: var(--text-secondary-color);
            font-size: 1rem;
            font-weight: 500;
        }
        .breakdown-list {
            display: flex;
            flex-direction: column;
            gap: 0.5rem;
        }
        .breakdown-item {
            display: flex;
            justify-content: space-between;
            align-items: baseline;
            font-size: 1.1rem;
            color: var(--text-primary-color);
            padding: 0.25rem 0;
        }
        .breakdown-item span {
            color: var(--text-secondary-color);
        }
        .breakdown-item strong {
            font-weight: 600;
        }
        .sales-total {
            border-top: 1px solid var(--border-color);
            padding-top: 1rem;
            margin-top: auto;
        }
        .sales-total .value {
            margin-top: 0.25rem;
        }

        .kpi-details-wrapper {
            margin-top: auto;
            padding-top: 0.75rem;
            width: 100%;
            display: flex;
            flex-direction: column;
            gap: 1rem;
            align-items: center;
        }
        .kpi-index-line {
            display: flex;
            justify-content: space-between;
            align-items: center;
            width: 100%;
        }
        .kpi-index-text {
            font-size: 1.1rem;
            color: var(--text-secondary-color);
            font-weight: 500;
        }
        .kpi-parameter-info {
            font-size: 1.1rem;
            color: var(--text-secondary-color);
            font-weight: 500;
            margin: 0;
        }
        .index-indicator {
            padding: 0.5rem 1.25rem;
            border-radius: 20px;
            color: var(--white-color);
            font-size: 1rem;
            font-weight: 700;
        }
        .index-indicator.good { background-color: ${COLORS.success}; }
        .index-indicator.warning { background-color: ${COLORS.warning}; }
        .index-indicator.danger { background-color: ${COLORS.danger}; }
        .card-title {
            margin: 0 0 1.5rem 0;
            font-size: 1.25rem;
            color: var(--text-primary-color);
            font-weight: 600;
        }
        .initial-state {
            text-align: center;
            padding: 4rem;
            border: 2px dashed var(--border-color);
            border-radius: 12px;
            background-color: var(--white-color);
            transition: background-color 0.3s ease;
        }
        .initial-state:hover {
            background-color: #faf8fc;
        }
        .initial-state h2 {
            color: var(--text-primary-color);
            margin-bottom: 1rem;
        }
        .initial-state p {
            color: var(--text-secondary-color);
            margin-bottom: 2rem;
        }
        .table-filters {
            display: flex;
            flex-wrap: wrap;
            gap: 1rem;
            margin-bottom: 1.5rem;
            align-items: center;
        }
        .table-filters select, .table-filters input {
            padding: 0.75rem;
            border-radius: 8px;
            border: 1px solid var(--border-color);
            min-width: 180px;
            font-size: 0.95rem;
            transition: border-color 0.2s ease, box-shadow 0.2s ease;
        }
        .table-filters select:focus, .table-filters input:focus {
            outline: none;
            border-color: var(--primary-color);
            box-shadow: 0 0 0 3px var(--primary-light-color);
        }
        .interactive-table-container {
            width: 100%;
            overflow-x: auto;
        }
        .interactive-table {
            width: 100%;
            border-collapse: collapse;
        }
        .interactive-table th, .interactive-table td {
            padding: 0.75rem 1rem;
            text-align: left;
            border-bottom: 1px solid var(--border-color);
            white-space: nowrap;
        }
        .interactive-table td:first-of-type, .interactive-table th:first-of-type {
            text-align: center;
            width: 40px;
            padding: 0.75rem 0.5rem;
        }
        .interactive-table th:not(:first-of-type),
        .interactive-table td:not(:first-of-type) {
             text-align: right;
        }
        .interactive-table th:nth-child(2), .interactive-table td:nth-child(2) {
            text-align: left;
            white-space: normal;
        }

        .interactive-table thead th {
            background-color: #f8f9fa;
            font-weight: 600;
            color: var(--text-primary-color);
            position: sticky;
            top: 0;
        }
        .interactive-table tbody tr {
            transition: background-color 0.2s ease;
        }
        .interactive-table tbody tr:not(.expanded-details):hover {
            background-color: #f1eef5;
        }
        .sortable-header {
            cursor: pointer;
            transition: color 0.2s ease;
        }
        .sortable-header:hover {
            color: var(--primary-color);
        }
        .sort-icon {
            margin-left: 5px;
            opacity: 0.7;
            display: inline-block;
        }
        .risk-indicator {
            padding: 0.25rem 0.5rem;
            border-radius: 12px;
            color: var(--white-color);
            font-size: 0.8rem;
            font-weight: 600;
            text-align: center;
            display: inline-block;
        }
        .risk-Bajo { background-color: ${COLORS.success}; }
        .risk-Medio { background-color: ${COLORS.warning}; }
        .risk-Alto { background-color: ${COLORS.danger}; }
        
        /* Expandable Table Styles */
        .expandable-row { cursor: pointer; }
        .expand-icon {
            display: inline-block;
            transition: transform 0.2s ease-in-out;
            font-weight: bold;
            font-size: 1.2rem;
            color: var(--primary-color);
        }
        .expand-icon.expanded { transform: rotate(90deg); }
        .expanded-details > td {
            padding: 0 !important;
            background-color: #faf8fc;
            border-bottom: 2px solid var(--primary-light-color);
        }
        .details-table-container {
            padding: 1rem 1.5rem 1.5rem 1.5rem;
        }
        .details-table-container .interactive-table {
            width: 100%;
        }
        .details-table-container .interactive-table th, 
        .details-table-container .interactive-table td {
            white-space: normal;
        }
        .details-table-container .interactive-table td:first-of-type,
        .details-table-container .interactive-table th:first-of-type {
            width: auto;
            text-align: left;
            padding: 0.75rem 1rem;
        }
        .details-table-container .interactive-table thead th {
            background-color: #f1eef5;
            font-size: 0.9em;
        }
        .details-table-container .interactive-table tbody tr:hover {
            background-color: #e9e4ed;
        }

        /* Modal Styles */
        .modal-overlay {
            position: fixed;
            top: 0;
            left: 0;
            right: 0;
            bottom: 0;
            background-color: rgba(0, 0, 0, 0.6);
            display: flex;
            justify-content: center;
            align-items: center;
            z-index: 1000;
            padding: 1rem;
        }
        .modal-content {
            background: var(--white-color);
            padding: 2.5rem;
            border-radius: 12px;
            box-shadow: 0 10px 30px rgba(0, 0, 0, 0.2);
            max-width: 600px;
            width: 100%;
            text-align: left;
            border-top: 5px solid var(--primary-color);
            animation: modal-fade-in 0.3s ease-out;
        }
        @keyframes modal-fade-in {
            from { opacity: 0; transform: translateY(-20px); }
            to { opacity: 1; transform: translateY(0); }
        }
        .modal-content h2 {
            margin: 0 0 1rem 0;
            color: var(--primary-color);
        }
        .modal-content p {
            margin: 0 0 1.5rem 0;
            color: var(--text-secondary-color);
            line-height: 1.6;
        }
        .share-steps {
            padding-left: 1.5rem;
            margin-bottom: 2rem;
            text-align: left;
        }
        .share-steps li {
            margin-bottom: 1rem;
            color: var(--text-primary-color);
        }
        .share-steps strong {
            color: var(--text-primary-color);
            font-weight: 600;
        }
        .share-steps a {
            color: var(--primary-color);
            font-weight: 600;
            text-decoration: none;
        }
        .share-steps a:hover {
            text-decoration: underline;
        }
        .modal-content button {
            display: block;
            margin-left: auto;
        }

        .card-header-collapsible {
            display: flex;
            justify-content: space-between;
            align-items: center;
            cursor: pointer;
            -webkit-tap-highlight-color: transparent;
        }
        .card-header-collapsible:focus-visible {
            outline: 2px solid var(--primary-light-color);
            outline-offset: 4px;
            border-radius: 4px;
        }
        
        /* Monthly Summary table styles */
        .monthly-summary-table .interactive-table th,
        .monthly-summary-table .interactive-table td {
            white-space: normal;
        }
        .monthly-summary-table .interactive-table td:first-of-type, 
        .monthly-summary-table .interactive-table th:first-of-type {
            text-align: left;
            width: auto;
            padding: 0.75rem 1rem;
        }
        .monthly-summary-table .interactive-table-container {
            margin-top: 1.5rem;
            animation: contentFadeIn 0.4s ease;
        }

        @keyframes contentFadeIn {
            from {
                opacity: 0;
                transform: translateY(-10px);
            }
            to {
                opacity: 1;
                transform: translateY(0);
            }
        }
    `}</style>
);

// --- CHART COMPONENT ---
const ChartComponent = ({ type, data, options }) => {
    const chartRef = useRef(null);
    const chartInstance = useRef(null);

    useEffect(() => {
        if (chartInstance.current) {
            chartInstance.current.destroy();
        }
        if (chartRef.current) {
            const ctx = chartRef.current.getContext('2d');
            chartInstance.current = new Chart(ctx, { type, data, options });
        }
        return () => {
            if (chartInstance.current) {
                chartInstance.current.destroy();
            }
        };
    }, [data, type, options]);

    return <canvas ref={chartRef} />;
};


// --- GENERIC TABLE FOR MONTHLY SUMMARY ---
const MonthlyDetailTable = ({ title, data }) => {
    const [isExpanded, setIsExpanded] = useState(false);

    if (!data || data.length === 0) {
        return (
            <div className="card table-card monthly-summary-table">
                <h2 className="card-title">{title}</h2>
                <p>No se encontraron datos para esta sección en el archivo Excel cargado.</p>
            </div>
        );
    }
    
    let headers = Object.keys(data[0]);
    if (title === 'Detalle de Ventas') {
        headers = headers.filter(h => !/fecha/i.test(h));
    }
    const isAmountColumn = (header) => /importe|saldo|total/i.test(header);

    const handleToggle = () => setIsExpanded(prev => !prev);
    const handleKeyDown = (e) => {
        if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            handleToggle();
        }
    };

    return (
        <div className="card table-card monthly-summary-table">
             <div 
                className="card-header-collapsible" 
                onClick={handleToggle} 
                onKeyDown={handleKeyDown} 
                role="button" 
                tabIndex={0} 
                aria-expanded={isExpanded}
                aria-controls={`collapsible-table-${title.replace(/\s+/g, '-')}`}
            >
                <h2 className="card-title" style={{ margin: 0 }}>{title}</h2>
                <span className={`expand-icon ${isExpanded ? 'expanded' : ''}`}>›</span>
            </div>
            
            {isExpanded && (
                 <div className="interactive-table-container" id={`collapsible-table-${title.replace(/\s+/g, '-')}`}>
                    <table className="interactive-table">
                        <thead>
                            <tr>
                                {headers.map(h => <th key={h} style={{textAlign: isAmountColumn(h) ? 'right' : 'left'}}>{h}</th>)}
                            </tr>
                        </thead>
                        <tbody>
                            {data.map((row, index) => (
                                <tr key={index}>
                                    {headers.map(header => {
                                        const value = row[header];
                                        const isAmount = isAmountColumn(header) && typeof value === 'number';
                                        return <td key={header} style={{textAlign: isAmount ? 'right' : 'left'}}>{isAmount ? formatCurrency(value) : value}</td>
                                    })}
                                </tr>
                            ))}
                        </tbody>
                    </table>
                </div>
            )}
        </div>
    );
};

// --- MAIN APP COMPONENT ---
const App = () => {
    const [data, setData] = useState([]);
    const [salesData, setSalesData] = useState([]);
    const [collectionsData, setCollectionsData] = useState([]);
    const [fileName, setFileName] = useState('');
    const [isLoading, setIsLoading] = useState(false);
    const [showShareModal, setShowShareModal] = useState(false);
    const [activeView, setActiveView] = useState('debtControl');
    const [clientTypeFilter, setClientTypeFilter] = useState('Todos'); // 'Todos', 'Asociados', 'Terceros'
    
    // Table state
    const [clientSearch, setClientSearch] = useState('');
    const [sortConfig, setSortConfig] = useState({ key: 'saldoVencido', direction: 'descending' });
    const [expandedClient, setExpandedClient] = useState(null);

    // --- ON-LOAD DATA CHECK ---
    useEffect(() => {
        const embeddedDataEl = document.getElementById('embedded-data');
        if (embeddedDataEl) {
            try {
                const payload = JSON.parse(embeddedDataEl.textContent || '{}');
                if (payload.data && payload.fileName) {
                    setData(payload.data);
                    setSalesData(payload.salesData || []);
                    setCollectionsData(payload.collectionsData || []);
                    setFileName(payload.fileName);
                }
            } catch (error) {
                console.error("Failed to parse embedded data:", error);
                alert("No se pudieron cargar los datos compartidos.");
            }
        }
    }, []);

    // --- DATA PROCESSING ---
    const processData = (rawData) => {
        const today = new Date();
        today.setHours(0, 0, 0, 0); // Normalize today's date

        return rawData.map(row => {
            let fecVto;
            if (typeof row['Fec.Vto'] === 'number') {
                fecVto = new Date(Date.UTC(1899, 11, 30 + row['Fec.Vto']));
            } else if (typeof row['Fec.Vto'] === 'string') {
                 const parts = row['Fec.Vto'].split(/[/.-]/);
                 if (parts.length === 3) {
                     if (parts[0].length <= 2 && parts[1].length <= 2) {
                        fecVto = new Date(parseInt(parts[2], 10), parseInt(parts[1], 10) - 1, parseInt(parts[0], 10));
                     } else {
                        fecVto = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
                     }
                 } else {
                     fecVto = new Date(row['Fec.Vto']);
                 }
            } else {
                fecVto = new Date(row['Fec.Vto']);
            }
            
            if (isNaN(fecVto.getTime())) {
                return { ...row, 'Días Vencidos': 0, Estado: 'Error Fecha', 'Rango de Mora': 'N/A', 'Indicador de riesgo': 'N/A', 'Acción a realizar': 'Revisar' };
            }

            fecVto.setHours(0, 0, 0, 0);
            
            const diffTime = today.getTime() - fecVto.getTime();
            const diasVencidos = Math.ceil(diffTime / (1000 * 60 * 60 * 24));

            let estado = diasVencidos > 0 ? "Vencido" : "Por Vencer";
            
            let rangoMora;
            if (diasVencidos <= 0) rangoMora = "Por Vencer";
            else if (diasVencidos <= 30) rangoMora = "1-30 días";
            else if (diasVencidos <= 60) rangoMora = "31-60 días";
            else if (diasVencidos <= 90) rangoMora = "61-90 días";
            else rangoMora = "> 90 días";

            let indicadorRiesgo;
            if (diasVencidos <= 30) indicadorRiesgo = "Bajo";
            else if (diasVencidos <= 90) indicadorRiesgo = "Medio";
            else indicadorRiesgo = "Alto";
            if (estado === "Por Vencer") indicadorRiesgo = "Bajo";

            let accionRealizar;
            if (estado === "Por Vencer") accionRealizar = "Monitorear";
            else if (indicadorRiesgo === "Bajo") accionRealizar = "Recordatorio Amistoso";
            else if (indicadorRiesgo === "Medio") accionRealizar = "Llamada de Seguimiento";
            else accionRealizar = "Gestion Legal";

            return {
                ...row,
                'Fec.Vto': fecVto.toLocaleDateString('es-AR'),
                'Días Vencidos': diasVencidos,
                'Estado': estado,
                'Rango de Mora': rangoMora,
                'Indicador de riesgo': indicadorRiesgo,
                'Acción a realizar': accionRealizar,
            };
        });
    };
    
    // --- FILE HANDLING ---
    const handleFileUpload = (e) => {
        const file = e.target.files[0];
        if (!file || !file.name.endsWith('.xlsx')) {
            alert("Por favor, suba un archivo con formato .xlsx");
            return;
        }
        setIsLoading(true);
        setFileName(file.name);
        const reader = new FileReader();
        reader.onload = (evt) => {
            const bstr = evt.target.result;
            const wb = XLSX.read(bstr, { type: 'binary' });
            
            // Debt Control Data (assuming first sheet)
            const debtSheetName = wb.SheetNames[0];
            const debtWs = wb.Sheets[debtSheetName];
            const rawDebtData = XLSX.utils.sheet_to_json(debtWs);
            setData(processData(rawDebtData));

            // Sales Data
            const salesSheetName = wb.SheetNames.find(name => name.trim().toLowerCase() === 'ventas mensuales');
            if (salesSheetName) {
                const salesWs = wb.Sheets[salesSheetName];
                setSalesData(XLSX.utils.sheet_to_json(salesWs));
            } else {
                setSalesData([]);
            }

            // Collections Data
            const collectionsSheetName = wb.SheetNames.find(name => /cobranzas/i.test(name));
            if (collectionsSheetName) {
                const collectionsWs = wb.Sheets[collectionsSheetName];
                setCollectionsData(XLSX.utils.sheet_to_json(collectionsWs));
            } else {
                setCollectionsData([]);
            }

            setIsLoading(false);
        };
        reader.readAsBinaryString(file);
        e.target.value = ''; // Reset file input
    };

    const handleClear = () => {
        setData([]);
        setSalesData([]);
        setCollectionsData([]);
        setFileName('');
        setClientSearch('');
        setSortConfig({ key: 'saldoVencido', direction: 'descending' });
        setExpandedClient(null);
        setActiveView('debtControl');
        setClientTypeFilter('Todos');
    };

    const handleShare = () => {
        // 1. Get current page HTML
        let html = document.documentElement.outerHTML;

        // 2. Remove any old embedded data script to prevent duplication
        const scriptRegex = /<script id="embedded-data" type="application\/json">.*?<\/script>/s;
        html = html.replace(scriptRegex, '');

        // 3. Create the data payload to embed
        const payload = {
            data,
            salesData,
            collectionsData,
            fileName,
        };
        const dataScript = `<script id="embedded-data" type="application/json">${JSON.stringify(payload)}</script>`;

        // 4. Inject the new data script before the closing body tag
        html = html.replace('</body>', `${dataScript}</body>`);

        // 5. Create and download the file
        const blob = new Blob([html], { type: 'text/html' });
        const link = document.createElement('a');
        link.href = URL.createObjectURL(blob);
        link.download = 'dashboard_reporte_sve.html';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        URL.revokeObjectURL(link.href);

        setShowShareModal(true);
    };

    const filteredData = useMemo(() => {
        if (clientTypeFilter === 'Todos') {
            return data;
        }
        if (clientTypeFilter === 'Asociados') {
            return data.filter(row => {
                const maestro = String(row.Maestro || '').trim();
                // Use parseInt to handle potential floating point strings from Excel (e.g., "11200000001.0")
                return maestro.startsWith('117') || parseInt(maestro, 10) === 11200000001;
            });
        }
        if (clientTypeFilter === 'Terceros') {
            return data.filter(row => {
                const maestro = String(row.Maestro || '').trim();
                // Use parseInt to handle potential floating point strings from Excel (e.g., "11200000001.0")
                return maestro.startsWith('112') && parseInt(maestro, 10) !== 11200000001;
            });
        }
        return data;
    }, [data, clientTypeFilter]);

    const kpis = useMemo(() => {
        if (!filteredData.length) return { totalCobrar: 0, vencidas: 0, porVencer: 0, antiguedadPromedio: 0 };
        const vencidasData = filteredData.filter(d => d.Estado === 'Vencido');
        return {
            totalCobrar: filteredData.reduce((sum, row) => sum + (row.Saldo || 0), 0),
            vencidas: vencidasData.length,
            porVencer: filteredData.filter(d => d.Estado === 'Por Vencer').length,
            antiguedadPromedio: vencidasData.length > 0 ? vencidasData.reduce((sum, row) => sum + row['Días Vencidos'], 0) / vencidasData.length : 0,
        };
    }, [filteredData]);

    const chartData = useMemo(() => {
        if (!filteredData.length) return {};
        const saldoPorEstado = filteredData.reduce((acc, row) => { acc[row.Estado] = (acc[row.Estado] || 0) + row.Saldo; return acc; }, {});
        const saldoPorRangoMora = filteredData.reduce((acc, row) => { acc[row['Rango de Mora']] = (acc[row['Rango de Mora']] || 0) + row.Saldo; return acc; }, {});
        const saldoPorDeudor = filteredData.reduce((acc, row) => { acc[row['Razón Social']] = (acc[row['Razón Social']] || 0) + row.Saldo; return acc; }, {});
        const topDeudores = Object.entries(saldoPorDeudor).sort(([, a], [, b]) => Number(b) - Number(a)).slice(0, 5);
            
        return {
            pie: { labels: Object.keys(saldoPorEstado), datasets: [{ data: Object.values(saldoPorEstado), backgroundColor: [COLORS.danger, COLORS.success, COLORS.warning] }] },
            bar: { labels: Object.keys(saldoPorRangoMora).sort(), datasets: [{ label: 'Saldo por Rango de Mora', data: Object.values(saldoPorRangoMora), backgroundColor: COLORS.primary_light, borderColor: COLORS.primary, borderWidth: 1, borderRadius: 4 }] },
            hbar: { labels: topDeudores.map(([name]) => name), datasets: [{ label: 'Saldo por Deudor', data: topDeudores.map(([, saldo]) => saldo), backgroundColor: COLORS.primary, borderRadius: 4 }] }
        };
    }, [filteredData]);

    const projectedFlowData = useMemo(() => {
        if (!data.length) return { labels: [], datasets: [], clientLists: [] };

        const monthlyData = data
            .filter(d => d.Estado === 'Por Vencer' && d['Fec.Vto'])
            .reduce((acc, row) => {
                try {
                    const dateParts = row['Fec.Vto'].split('/');
                    const date = new Date(parseInt(dateParts[2], 10), parseInt(dateParts[1], 10) - 1, parseInt(dateParts[0], 10));
                    if (isNaN(date.getTime())) return acc;
                    const key = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
                    const label = new Intl.DateTimeFormat('es-AR', { month: 'short', year: 'numeric' }).format(date);
                    
                    if (!acc[key]) {
                        acc[key] = { total: 0, label: label, clients: [] };
                    }
                    acc[key].total += row.Saldo;
                    if (!acc[key].clients.includes(row['Razón Social'])) {
                        acc[key].clients.push(row['Razón Social']);
                    }
                } catch (e) { /* ignore parse error */ }
                return acc;
            }, {});

        const sortedKeys = Object.keys(monthlyData).sort();
        const labels = sortedKeys.map(key => monthlyData[key].label);
        const chartValues = sortedKeys.map(key => monthlyData[key].total);
        const clientLists = sortedKeys.map(key => monthlyData[key].clients);

        return {
            labels,
            datasets: [{ 
                label: 'Saldo por Vencer', 
                data: chartValues, 
                backgroundColor: COLORS.primary_light,
                borderColor: COLORS.primary,
                borderWidth: 1,
                borderRadius: 4
            }],
            clientLists,
        };
    }, [data]);

    const totalProjectedFlow = useMemo(() => {
        if (!projectedFlowData || !projectedFlowData.datasets || projectedFlowData.datasets.length === 0) {
            return 0;
        }
        return projectedFlowData.datasets[0].data.reduce((sum, value) => sum + value, 0);
    }, [projectedFlowData]);

    const aggregatedData = useMemo(() => {
        if (!filteredData.length) return [];
        const clientMap = new Map();
        const rangos = ["Por Vencer", "1-30 días", "31-60 días", "61-90 días", "> 90 días"];

        filteredData.forEach(row => {
            const clientName = row['Razón Social'];
            if (!clientMap.has(clientName)) {
                clientMap.set(clientName, {
                    razonSocial: clientName,
                    saldoTotal: 0,
                    saldoVencido: 0,
                    ...rangos.reduce((acc, rango) => ({ ...acc, [rango]: 0 }), {})
                });
            }

            const clientData = clientMap.get(clientName);
            const saldo = row.Saldo || 0;
            const rangoMora = row['Rango de Mora'];

            clientData.saldoTotal += saldo;
            if (row.Estado === 'Vencido') {
                clientData.saldoVencido += saldo;
            }
            if (rangos.includes(rangoMora)) {
                clientData[rangoMora] += saldo;
            }
        });

        return Array.from(clientMap.values());
    }, [filteredData]);

    const filteredAndSortedAggregatedData = useMemo(() => {
        let filtered = aggregatedData.filter(item =>
            item.razonSocial.toLowerCase().includes(clientSearch.toLowerCase())
        );
        if (sortConfig.key) {
            filtered.sort((a, b) => {
                const direction = sortConfig.direction === 'ascending' ? 1 : -1;
                if (sortConfig.key === 'razonSocial') {
                    return a.razonSocial.localeCompare(b.razonSocial) * direction;
                }
                const valA = a[sortConfig.key] || 0;
                const valB = b[sortConfig.key] || 0;
                return (valA - valB) * direction;
            });
        }
        return filtered;
    }, [aggregatedData, clientSearch, sortConfig]);
    
    const monthlySummaryKpis = useMemo(() => {
        const findAmount = (row) => {
            for (const key in row) {
                if (/importe|total|monto|valor|saldo/i.test(key)) {
                    const value = parseFloat(row[key]);
                    if (!isNaN(value)) {
                        return value;
                    }
                }
            }
            return 0;
        };
        
        const findSalesAmount = (row) => {
            const salesKey = Object.keys(row).find(k => k.trim().toLowerCase().startsWith('total (ventas'));
            const saleValue = salesKey ? parseFloat(row[salesKey]) : 0;
            return isNaN(saleValue) ? 0 : saleValue;
        };

        let salesTerceros = 0;
        let salesAsociados = 0;

        salesData.forEach(row => {
            const amount = findSalesAmount(row);
            const classificationKey = Object.keys(row).find(k => {
                const lowerCaseKey = k.trim().toLowerCase();
                return lowerCaseKey === 'cliente' || lowerCaseKey === 'tipo de cliente';
            });
            
            if (classificationKey && row[classificationKey]) {
                const classification = String(row[classificationKey]).trim().toLowerCase();
                
                if (classification.includes('tercero')) {
                    salesTerceros += amount;
                } else if (classification.includes('asociado')) {
                    salesAsociados += amount;
                }
            }
        });
        
        const totalSales = salesData.reduce((sum, row) => sum + findSalesAmount(row), 0);
        const totalCollections = collectionsData.reduce((sum, row) => sum + findAmount(row), 0);
        
        let collectionsTerceros = 0;
        let collectionsAsociados = 0;
        const collectionsByPaymentMethod = {};

        collectionsData.forEach(row => {
            const amount = findAmount(row);
            
            const maestroValue = row.Maestro || row.maestro || ''; // Handle potential case variations
            const maestro = String(maestroValue).trim();

            if (maestro) {
                // Use parseInt to handle potential floating point strings from Excel (e.g., "11200000001.0")
                const maestroInt = parseInt(maestro, 10);

                // Asociados: starts with 117 OR is the specific 112...1 maestro
                if (maestro.startsWith('117') || maestroInt === 11200000001) {
                    collectionsAsociados += amount;
                } 
                // Terceros: starts with 112 but is NOT the specific 112...1 maestro
                else if (maestro.startsWith('112') && maestroInt !== 11200000001) {
                    collectionsTerceros += amount;
                }
            }

            const paymentMethodKey = Object.keys(row).find(k => /forma de cobro|metodo de pago/i.test(k));
            if (paymentMethodKey && row[paymentMethodKey]) {
                const method = String(row[paymentMethodKey]).trim();
                collectionsByPaymentMethod[method] = (collectionsByPaymentMethod[method] || 0) + amount;
            }
        });

        const sortedCollectionsByPaymentMethod = Object.entries(collectionsByPaymentMethod)
            .sort(([, a], [, b]) => Number(b) - Number(a))
            .reduce((obj, [key, value]) => {
                obj[key] = value;
                return obj;
            }, {});

        return { 
            totalSales, 
            totalCollections,
            salesTerceros,
            salesAsociados,
            collectionsTerceros,
            collectionsAsociados,
            collectionsByPaymentMethod: sortedCollectionsByPaymentMethod,
        };
    }, [salesData, collectionsData]);


    const requestSort = (key) => {
        let direction = 'ascending';
        if (sortConfig.key === key && sortConfig.direction === 'ascending') {
            direction = 'descending';
        }
        setSortConfig({ key, direction });
    };

    const handleRowToggle = (razonSocial) => {
        setExpandedClient(prev => (prev === razonSocial ? null : razonSocial));
    };

    const getSortIcon = (key) => sortConfig.key !== key ? <span className="sort-icon"></span> : sortConfig.direction === 'ascending' ? <span className="sort-icon">▲</span> : <span className="sort-icon">▼</span>;
    
    let debtQualityClass = 'good';
    if (kpis.antiguedadPromedio > 60) {
        debtQualityClass = 'danger';
    } else if (kpis.antiguedadPromedio > 30) {
        debtQualityClass = 'warning';
    }

    const antiguedadIndex = kpis.antiguedadPromedio > 0 ? kpis.antiguedadPromedio / 30 : 0;
    let indexInfo = { text: 'Positivo', className: 'good' };
    if (antiguedadIndex > 2) {
        indexInfo = { text: 'A Mejorar', className: 'danger' };
    } else if (antiguedadIndex >= 1) {
        indexInfo = { text: 'Aceptable', className: 'warning' };
    }

    const RANGOS_DE_MORA = ["Por Vencer", "1-30 días", "31-60 días", "61-90 días", "> 90 días"];

    return (
        <>
            <AppStyles />
            {showShareModal && (
                <div className="modal-overlay" onClick={() => setShowShareModal(false)}>
                    <div className="modal-content" onClick={(e) => e.stopPropagation()}>
                        <h2>Compartir Reporte</h2>
                        <p>Sigue estos pasos para publicar este reporte y obtener un enlace para compartirlo:</p>
                        <ol className="share-steps">
                            <li>Se ha descargado el archivo <strong>dashboard_reporte_sve.html</strong> a tu computadora.</li>
                            <li>Visita <a href="https://tiiny.host/" target="_blank" rel="noopener noreferrer">tiiny.host</a> en una nueva pestaña.</li>
                            <li>Arrastra y suelta el archivo en tiiny.host. <strong>¡Cualquiera con el enlace podrá ver este reporte con los datos actuales!</strong></li>
                            <li>Copia el enlace generado y compártelo.</li>
                        </ol>
                        <button onClick={() => setShowShareModal(false)} className="btn btn-primary">Entendido</button>
                    </div>
                </div>
            )}
            <div className="app-container">
                <header className="header">
                    <div className="header-branding">
                        <h1 className="header-title">SVE</h1>
                        <p className="header-subtitle">Cooperativa de Provisión de Servicios Vitícolas y Enológicos</p>
                    </div>
                    <div className="header-nav-and-controls">
                        {data.length > 0 && !isLoading && (
                            <div className="view-selector">
                                <button className={`btn-view ${activeView === 'debtControl' ? 'active' : ''}`} onClick={() => setActiveView('debtControl')}>Control de Deuda</button>
                                <button className={`btn-view ${activeView === 'monthlySummary' ? 'active' : ''}`} onClick={() => setActiveView('monthlySummary')}>Resumen Mensual</button>
                                <button className={`btn-view ${activeView === 'projectedFlow' ? 'active' : ''}`} onClick={() => setActiveView('projectedFlow')}>Flujo Proyectado</button>
                            </div>
                        )}
                        <div className="controls">
                            <button onClick={handleShare} className="btn btn-primary" disabled={data.length === 0}>Compartir Reporte</button>
                            {data.length > 0 && !isLoading && (
                                <button onClick={handleClear} className="btn btn-secondary">Limpiar</button>
                            )}
                        </div>
                    </div>
                </header>

                {isLoading && <p style={{textAlign: 'center', fontSize: '1.2rem'}}>Procesando archivo...</p>}

                {data.length === 0 && !isLoading && (
                    <div className="initial-state">
                        <h2>Bienvenido al Dashboard de Cobranzas</h2>
                        <p>Para comenzar, suba un archivo de cobranzas en formato Excel (.xlsx).</p>
                        <label htmlFor="file-upload" className="btn btn-primary"> Seleccionar Archivo </label>
                        <input id="file-upload" type="file" accept=".xlsx" onChange={handleFileUpload} />
                    </div>
                )}
                
                {data.length > 0 && !isLoading && (
                <>
                    {activeView === 'debtControl' && (
                        <main className="dashboard-grid">
                            <div className="card" style={{ gridColumn: 'span 12', flexDirection: 'row', alignItems: 'center', gap: '1rem', flexWrap: 'wrap', padding: '1rem 1.5rem' }}>
                                <h3 style={{ margin: 0, color: 'var(--text-primary-color)', fontWeight: 600, fontSize: '1.1rem' }}>Filtrar Vista:</h3>
                                <div className="view-selector">
                                    <button className={`btn-view ${clientTypeFilter === 'Todos' ? 'active' : ''}`} onClick={() => setClientTypeFilter('Todos')}>Todos</button>
                                    <button className={`btn-view ${clientTypeFilter === 'Asociados' ? 'active' : ''}`} onClick={() => setClientTypeFilter('Asociados')}>Asociados</button>
                                    <button className={`btn-view ${clientTypeFilter === 'Terceros' ? 'active' : ''}`} onClick={() => setClientTypeFilter('Terceros')}>Terceros</button>
                                </div>
                            </div>
                            <div className="card kpi-card"><h3>Monto total a cobrar</h3><p className="value">{formatCurrency(kpis.totalCobrar)}</p></div>
                            <div className="card kpi-card"><h3>Total de Registros Vencidos</h3><p className="value">{formatNumber(kpis.vencidas)}</p></div>
                            <div className="card kpi-card"><h3>Total de Registros por Vencer</h3><p className="value">{formatNumber(kpis.porVencer)}</p></div>
                            <div className="card kpi-card">
                                <h3>Antigüedad Promedio (Vencidos)</h3>
                                <p className={`value ${debtQualityClass}`}>{kpis.antiguedadPromedio.toFixed(0)}<span className="unit">días</span></p>
                                {kpis.antiguedadPromedio > 0 ? (
                                    <div className="kpi-details-wrapper">
                                        <div className="kpi-index-line">
                                            <span className="kpi-index-text">Índice: {antiguedadIndex.toFixed(2)}</span>
                                            <span className={`index-indicator ${indexInfo.className}`}>{indexInfo.text}</span>
                                        </div>
                                        <p className="kpi-parameter-info">
                                            Parámetro Normal : 1 = 30 días
                                        </p>
                                    </div>
                                ) : (
                                    <p className="kpi-subtitle">No hay registros vencidos</p>
                                )}
                            </div>

                            <div className="card chart-card-pie"><h2 className="card-title">Saldo por Estado</h2><ChartComponent type="doughnut" data={chartData.pie} options={{ responsive: true, maintainAspectRatio: true }}/></div>
                            <div className="card chart-card-bar"><h2 className="card-title">Saldo por Rango de Mora</h2><ChartComponent type="bar" data={chartData.bar} options={{ 
                                responsive: true, 
                                maintainAspectRatio: true, 
                                plugins: { legend: { display: false }},
                                animation: {
                                    onComplete: function(animation) {
                                        const chartInstance = animation.chart;
                                        const ctx = chartInstance.ctx;
                                        ctx.textAlign = 'center';
                                        ctx.textBaseline = 'bottom';
                                        ctx.fillStyle = COLORS.text_secondary;
                                        ctx.font = "600 12px -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif";
                                        const ds = this.data.datasets[0];
                                        const meta = chartInstance.getDatasetMeta(0);
                                        meta.data.forEach((bar, index) => {
                                            const data = ds.data[index];
                                            if (data > 0) {
                                                ctx.fillText(formatCurrency(data), bar.x, bar.y - 5);
                                            }
                                        });
                                    }
                                }
                                }}/></div>
                            
                            <div className="card chart-card-hbar" style={{gridColumn: 'span 12'}}>
                                <h2 className="card-title">Top 5 Deudores</h2>
                                <ChartComponent type="bar" data={chartData.hbar} options={{
                                    indexAxis: 'y',
                                    responsive: true, 
                                    maintainAspectRatio: true,
                                    plugins: { 
                                        legend: { display: false },
                                        tooltip: {
                                            callbacks: {
                                                label: (context) => formatCurrency(context.parsed.x)
                                            }
                                        }
                                    },
                                    scales: {
                                        x: {
                                            ticks: {
                                                callback: (value) => {
                                                    if (value >= 1e6) return `${value / 1e6}M`;
                                                    if (value >= 1e3) return `${value / 1e3}k`;
                                                    return value;
                                                }
                                            },
                                            grid: {
                                                borderDash: [2, 4],
                                                color: '#e0e0e0'
                                            },
                                            title: {
                                                display: true,
                                                text: 'Saldo (ARS)',
                                                font: { size: 12 },
                                                color: COLORS.text_secondary
                                            }
                                        },
                                        y: {
                                            grid: {
                                                display: false,
                                            },
                                            ticks: {
                                                autoSkip: false,
                                                font: {
                                                    size: 10,
                                                }
                                            }
                                        }
                                    },
                                    layout: { padding: { left: 10 } },
                                    animation: {
                                        onComplete: function(animation) {
                                            const chartInstance = animation.chart;
                                            const ctx = chartInstance.ctx;
                                            ctx.textAlign = 'left';
                                            ctx.textBaseline = 'middle';
                                            ctx.fillStyle = COLORS.text_secondary;
                                            ctx.font = "600 12px -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif";
                                            const ds = this.data.datasets[0];
                                            const meta = chartInstance.getDatasetMeta(0);
                                            meta.data.forEach((bar, index) => {
                                                const data = ds.data[index];
                                                if (data > 0) {
                                                    ctx.fillText(formatCurrency(data), bar.x + 5, bar.y);
                                                }
                                            });
                                        }
                                    }
                                }}/>
                            </div>

                            <div className="card table-card">
                                <h2 className="card-title">Detalle de Saldo por Cliente</h2>
                                <div className="table-filters">
                                    <input 
                                        type="text" 
                                        name="clientSearch" 
                                        placeholder="Buscar por cliente..." 
                                        value={clientSearch} 
                                        onChange={(e) => setClientSearch(e.target.value)} 
                                        style={{width: '100%', maxWidth: '400px'}}
                                    />
                                </div>
                                <div className="interactive-table-container">
                                    <table className="interactive-table">
                                        <thead>
                                            <tr>
                                                <th></th>
                                                <th className="sortable-header" onClick={() => requestSort('razonSocial')}>Cliente {getSortIcon('razonSocial')}</th>
                                                <th className="sortable-header" onClick={() => requestSort('saldoTotal')}>Saldo Total ($) {getSortIcon('saldoTotal')}</th>
                                                <th className="sortable-header" onClick={() => requestSort('saldoVencido')}>Saldo Vencido ($) {getSortIcon('saldoVencido')}</th>
                                                {RANGOS_DE_MORA.map(rango => (
                                                    <th key={rango} className="sortable-header" onClick={() => requestSort(rango)}>{rango} ($) {getSortIcon(rango)}</th>
                                                ))}
                                            </tr>
                                        </thead>
                                        <tbody>
                                            {filteredAndSortedAggregatedData.map((client) => {
                                                const isExpanded = expandedClient === client.razonSocial;
                                                const clientInvoices = isExpanded ? filteredData.filter(d => d['Razón Social'] === client.razonSocial) : [];
                                                return (
                                                    <React.Fragment key={client.razonSocial}>
                                                        <tr className="expandable-row" onClick={() => handleRowToggle(client.razonSocial)}>
                                                            <td>
                                                                <span className={`expand-icon ${isExpanded ? 'expanded' : ''}`}>›</span>
                                                            </td>
                                                            <td>{client.razonSocial}</td>
                                                            <td>{formatCurrency(client.saldoTotal)}</td>
                                                            <td>{formatCurrency(client.saldoVencido)}</td>
                                                            {RANGOS_DE_MORA.map(rango => (
                                                                <td key={rango}>{formatCurrency(client[rango])}</td>
                                                            ))}
                                                        </tr>
                                                        {isExpanded && (
                                                            <tr className="expanded-details">
                                                                <td colSpan={4 + RANGOS_DE_MORA.length}>
                                                                    <div className="details-table-container">
                                                                        <table className="interactive-table">
                                                                            <thead>
                                                                                <tr>
                                                                                    <th>N° Factura</th>
                                                                                    <th>Fec. Vto</th>
                                                                                    <th>Saldo ($)</th>
                                                                                    <th>Días Vencidos</th>
                                                                                    <th>Riesgo</th>
                                                                                    <th>Acción Sugerida</th>
                                                                                </tr>
                                                                            </thead>
                                                                            <tbody>
                                                                                {clientInvoices.map((row, index) => (
                                                                                    <tr key={index}>
                                                                                        <td>{row.Numero}</td>
                                                                                        <td>{row['Fec.Vto']}</td>
                                                                                        <td>{formatCurrency(row.Saldo)}</td>
                                                                                        <td>{row['Días Vencidos'] > 0 ? formatNumber(row['Días Vencidos']) : '-'}</td>
                                                                                        <td><span className={`risk-indicator risk-${row['Indicador de riesgo']}`}>{row['Indicador de riesgo']}</span></td>
                                                                                        <td>{row['Acción a realizar']}</td>
                                                                                    </tr>
                                                                                ))}
                                                                            </tbody>
                                                                        </table>
                                                                    </div>
                                                                </td>
                                                            </tr>
                                                        )}
                                                    </React.Fragment>
                                                )
                                            })}
                                        </tbody>
                                    </table>
                                </div>
                            </div>
                        </main>
                    )}
                    {activeView === 'monthlySummary' && (() => {
                        const { totalSales, salesAsociados, salesTerceros, totalCollections, collectionsByPaymentMethod } = monthlySummaryKpis;
                        const percAsociados = totalSales > 0 ? (salesAsociados / totalSales * 100).toFixed(1) : '0.0';
                        const percTerceros = totalSales > 0 ? (salesTerceros / totalSales * 100).toFixed(1) : '0.0';

                        return (
                            <main className="dashboard-grid">
                                <div className="card kpi-card sales-breakdown-card" style={{gridColumn: 'span 6'}}>
                                    <h3>Ventas del Mes</h3>
                                    <div className="breakdown-list">
                                        <div className="breakdown-item">
                                            <span>Créditos de Asociados</span>
                                            <strong>
                                                {formatCurrency(salesAsociados)}
                                                <span style={{ color: 'var(--text-secondary-color)', fontSize: '0.9rem', fontWeight: 400, marginLeft: '8px' }}>
                                                    ({percAsociados}%)
                                                </span>
                                            </strong>
                                        </div>
                                        <div className="breakdown-item">
                                            <span>Créditos de Terceros</span>
                                            <strong>
                                                {formatCurrency(salesTerceros)}
                                                <span style={{ color: 'var(--text-secondary-color)', fontSize: '0.9rem', fontWeight: 400, marginLeft: '8px' }}>
                                                    ({percTerceros}%)
                                                </span>
                                            </strong>
                                        </div>
                                    </div>
                                    <div className="sales-total">
                                        <h3>Total Ventas</h3>
                                        <p className="value" style={{color: COLORS.success}}>{formatCurrency(totalSales)}</p>
                                    </div>
                                </div>
                                <div className="card kpi-card sales-breakdown-card" style={{gridColumn: 'span 6'}}>
                                    <h3>Cobranzas del Mes</h3>
                                    
                                    {Object.keys(collectionsByPaymentMethod).length > 0 ? (
                                        <div>
                                            <h4 style={{ margin: '0 0 0.5rem 0', fontSize: '0.9rem', color: 'var(--text-secondary-color)', fontWeight: '500' }}>Formas de Cobro</h4>
                                            <div className="breakdown-list" style={{gap: '0.25rem'}}>
                                                {Object.entries(collectionsByPaymentMethod).map(([method, amount]) => (
                                                    <div className="breakdown-item" key={method} style={{fontSize: '1rem', padding: '0.1rem 0'}}>
                                                        <span>{method}</span>
                                                        <strong>{formatCurrency(amount)}</strong>
                                                    </div>
                                                ))}
                                            </div>
                                        </div>
                                    ) : (
                                        <div style={{flexGrow: 1, display: 'flex', alignItems: 'center', justifyContent: 'center'}}>
                                            <p style={{color: 'var(--text-secondary-color)'}}>No hay datos de cobranza.</p>
                                        </div>
                                    )}

                                    <div className="sales-total">
                                        <h3>Total Cobranzas</h3>
                                        <p className="value">{formatCurrency(totalCollections)}</p>
                                    </div>
                                </div>
                                <div style={{gridColumn: 'span 12'}}>
                                    <MonthlyDetailTable title="Detalle de Ventas" data={salesData} />
                                </div>
                                <div style={{gridColumn: 'span 12'}}>
                                    <MonthlyDetailTable title="Detalle de Cobranzas" data={collectionsData} />
                                </div>
                            </main>
                        );
                    })()}
                    {activeView === 'projectedFlow' && (
                        <main className="dashboard-grid">
                             <div className="card kpi-card" style={{ gridColumn: 'span 12' }}>
                                <h3>Monto Total Proyectado a Cobrar</h3>
                                <p className="value">{formatCurrency(totalProjectedFlow)}</p>
                            </div>
                            <div className="card" style={{gridColumn: 'span 12', minHeight: '60vh'}}>
                                <h2 className="card-title">Flujo de Fondos Proyectado (Global Por Vencer)</h2>
                                <div style={{flexGrow: 1, position: 'relative'}}>
                                    <ChartComponent type="bar" data={projectedFlowData} options={{ 
                                        responsive: true, 
                                        maintainAspectRatio: false,
                                        plugins: { 
                                            legend: { display: false },
                                            tooltip: {
                                                callbacks: {
                                                    label: (context) => formatCurrency(context.parsed.y),
                                                    afterBody: function(context) {
                                                        const dataIndex = context[0].dataIndex;
                                                        const clients = projectedFlowData.clientLists[dataIndex] || [];
                                                        if (clients.length > 0) {
                                                            const clientList = clients.slice(0, 5).join('\\n');
                                                            const moreClients = clients.length > 5 ? `\\n... y ${clients.length - 5} más.` : '';
                                                            return '\\nClientes:\\n' + clientList + moreClients;
                                                        }
                                                        return '';
                                                    }
                                                }
                                            }
                                        },
                                        animation: {
                                            onComplete: function(animation) {
                                                const chartInstance = animation.chart;
                                                const ctx = chartInstance.ctx;
                                                ctx.textAlign = 'center';
                                                ctx.textBaseline = 'bottom';
                                                ctx.fillStyle = COLORS.text_secondary;
                                                ctx.font = "600 12px -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif";
                                                const ds = this.data.datasets[0];
                                                const meta = chartInstance.getDatasetMeta(0);
                                                meta.data.forEach((bar, index) => {
                                                    const data = ds.data[index];
                                                    if (data > 0) {
                                                        ctx.fillText(formatCurrency(data), bar.x, bar.y - 5);
                                                    }
                                                });
                                            }
                                        }
                                    }}/>
                                </div>
                            </div>
                        </main>
                    )}
                </>
                )}
            </div>
        </>
    );
};

const root = ReactDOM.createRoot(document.getElementById('root'));
root.render(<App />);