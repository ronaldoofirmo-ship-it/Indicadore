<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Dashboard DDNM - Indicadores de Qualidade</title>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/3.9.1/chart.min.js"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <style>
        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }

        body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Oxygen, Ubuntu, Cantarell, sans-serif;
            background: linear-gradient(135deg, #0f172a 0%, #1e293b 50%, #0f172a 100%);
            color: #e2e8f0;
            min-height: 100vh;
            padding: 20px;
        }

        .container {
            max-width: 1400px;
            margin: 0 auto;
        }

        /* Header */
        header {
            background: linear-gradient(to right, #1e293b, #0f172a);
            border-bottom: 1px solid #334155;
            padding: 30px 20px;
            margin-bottom: 30px;
            border-radius: 8px;
            box-shadow: 0 10px 30px rgba(0, 0, 0, 0.3);
        }

        .header-content {
            display: flex;
            justify-content: space-between;
            align-items: flex-start;
            gap: 20px;
        }

        h1 {
            font-size: 28px;
            font-weight: 700;
            margin-bottom: 8px;
            color: #ffffff;
        }

        .header-subtitle {
            font-size: 14px;
            color: #cbd5e1;
            margin-bottom: 4px;
        }

        .header-reference {
            font-size: 12px;
            color: #94a3b8;
            margin-top: 8px;
        }

        .header-stats {
            display: flex;
            gap: 20px;
            align-items: center;
        }

        .stat-box {
            background: rgba(255, 255, 255, 0.1);
            backdrop-filter: blur(10px);
            border: 1px solid rgba(255, 255, 255, 0.2);
            border-radius: 8px;
            padding: 15px 25px;
            text-align: right;
        }

        .stat-value {
            font-size: 32px;
            font-weight: 700;
            color: #06b6d4;
        }

        .stat-label {
            font-size: 12px;
            color: #cbd5e1;
            margin-top: 4px;
        }

        .export-btn {
            background: linear-gradient(135deg, #06b6d4, #0891b2);
            color: white;
            border: none;
            padding: 12px 24px;
            border-radius: 6px;
            cursor: pointer;
            font-weight: 600;
            transition: all 0.3s ease;
            display: flex;
            align-items: center;
            gap: 8px;
        }

        .export-btn:hover {
            transform: translateY(-2px);
            box-shadow: 0 10px 20px rgba(6, 182, 212, 0.3);
        }

        /* Main Content */
        main {
            display: grid;
            gap: 30px;
        }

        /* Upload Panel */
        .upload-panel {
            background: linear-gradient(135deg, #1e293b, #0f172a);
            border: 1px solid #334155;
            border-radius: 8px;
            padding: 20px;
            margin-bottom: 20px;
        }

        .upload-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 15px;
        }

        .upload-title {
            display: flex;
            align-items: center;
            gap: 10px;
            font-size: 16px;
            font-weight: 600;
            color: #ffffff;
        }

        .upload-toggle {
            background: none;
            border: none;
            color: #06b6d4;
            cursor: pointer;
            font-size: 14px;
            text-decoration: underline;
        }

        .upload-content {
            display: none;
            margin-top: 15px;
        }

        .upload-content.active {
            display: block;
        }

        .upload-area {
            border: 2px dashed #475569;
            border-radius: 8px;
            padding: 30px;
            text-align: center;
            cursor: pointer;
            transition: all 0.3s ease;
            background: rgba(71, 85, 105, 0.1);
        }

        .upload-area:hover {
            border-color: #06b6d4;
            background: rgba(6, 182, 212, 0.1);
        }

        .upload-area input {
            display: none;
        }

        .upload-icon {
            font-size: 32px;
            margin-bottom: 10px;
        }

        .upload-text {
            color: #cbd5e1;
            font-size: 14px;
        }

        .upload-hint {
            color: #64748b;
            font-size: 12px;
            margin-top: 5px;
        }

        /* Filter Section */
        .filter-section {
            background: linear-gradient(135deg, #1e293b, #0f172a);
            border: 1px solid #334155;
            border-radius: 8px;
            padding: 20px;
            margin-bottom: 20px;
        }

        .filter-title {
            display: flex;
            align-items: center;
            gap: 10px;
            font-size: 16px;
            font-weight: 600;
            color: #ffffff;
            margin-bottom: 15px;
        }

        .filter-line {
            width: 8px;
            height: 1px;
            background: linear-gradient(to right, #06b6d4, #0891b2);
            border-radius: 2px;
        }

        .filter-grid {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 20px;
            margin-bottom: 15px;
        }

        .filter-group {
            display: flex;
            flex-direction: column;
        }

        .filter-label {
            font-size: 13px;
            color: #cbd5e1;
            margin-bottom: 8px;
            font-weight: 500;
        }

        select {
            background: #0f172a;
            border: 1px solid #475569;
            color: #e2e8f0;
            padding: 10px 12px;
            border-radius: 6px;
            font-size: 14px;
            cursor: pointer;
            transition: all 0.3s ease;
        }

        select:hover {
            border-color: #06b6d4;
        }

        select:focus {
            outline: none;
            border-color: #06b6d4;
            box-shadow: 0 0 0 3px rgba(6, 182, 212, 0.1);
        }

        .period-display {
            background: rgba(6, 182, 212, 0.1);
            border: 1px solid rgba(6, 182, 212, 0.3);
            border-radius: 6px;
            padding: 12px;
            color: #06b6d4;
            font-size: 13px;
            text-align: center;
        }

        /* KPI Cards */
        .kpi-section {
            margin-bottom: 30px;
        }

        .section-title {
            display: flex;
            align-items: center;
            gap: 10px;
            font-size: 18px;
            font-weight: 600;
            color: #ffffff;
            margin-bottom: 20px;
        }

        .kpi-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(300px, 1fr));
            gap: 20px;
        }

        .kpi-card {
            background: linear-gradient(135deg, #1e293b, #0f172a);
            border: 1px solid #334155;
            border-radius: 8px;
            padding: 25px;
            position: relative;
            overflow: hidden;
            transition: all 0.3s ease;
        }

        .kpi-card:hover {
            border-color: #06b6d4;
            box-shadow: 0 0 20px rgba(6, 182, 212, 0.2);
        }

        .kpi-card::before {
            content: '';
            position: absolute;
            top: 0;
            left: 0;
            right: 0;
            height: 2px;
            background: linear-gradient(to right, #06b6d4, #0891b2);
        }

        .kpi-title {
            font-size: 13px;
            color: #cbd5e1;
            margin-bottom: 12px;
            font-weight: 500;
        }

        .kpi-value {
            font-size: 36px;
            font-weight: 700;
            color: #06b6d4;
            margin-bottom: 8px;
        }

        .kpi-unit {
            font-size: 14px;
            color: #94a3b8;
            display: inline-block;
            margin-left: 5px;
        }

        .kpi-subtitle {
            font-size: 12px;
            color: #64748b;
            margin-top: 12px;
            line-height: 1.5;
        }

        .status-icon {
            position: absolute;
            top: 20px;
            right: 20px;
            font-size: 24px;
        }

        /* Charts */
        .charts-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(400px, 1fr));
            gap: 20px;
            margin-bottom: 30px;
        }

        .chart-container {
            background: linear-gradient(135deg, #1e293b, #0f172a);
            border: 1px solid #334155;
            border-radius: 8px;
            padding: 20px;
            position: relative;
        }

        .chart-title {
            font-size: 14px;
            font-weight: 600;
            color: #ffffff;
            margin-bottom: 15px;
        }

        canvas {
            max-height: 300px;
        }

        /* Donut Charts */
        .donut-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(250px, 1fr));
            gap: 20px;
            margin-bottom: 30px;
        }

        .donut-container {
            background: linear-gradient(135deg, #1e293b, #0f172a);
            border: 1px solid #334155;
            border-radius: 8px;
            padding: 20px;
            text-align: center;
        }

        .donut-title {
            font-size: 14px;
            font-weight: 600;
            color: #ffffff;
            margin-bottom: 15px;
        }

        .donut-canvas {
            max-width: 100%;
            margin: 0 auto;
        }

        .donut-stats {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 10px;
            margin-top: 15px;
            font-size: 12px;
        }

        .donut-stat {
            background: rgba(6, 182, 212, 0.1);
            padding: 8px;
            border-radius: 4px;
            color: #06b6d4;
        }

        /* Summary */
        .summary-section {
            background: linear-gradient(135deg, #1e293b, #0f172a);
            border: 1px solid #334155;
            border-radius: 8px;
            padding: 25px;
            margin-top: 30px;
        }

        .summary-grid {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 30px;
            margin-top: 15px;
        }

        .summary-group h3 {
            font-size: 14px;
            font-weight: 600;
            color: #ffffff;
            margin-bottom: 12px;
        }

        .summary-list {
            list-style: none;
        }

        .summary-list li {
            font-size: 13px;
            color: #cbd5e1;
            margin-bottom: 8px;
            line-height: 1.6;
        }

        .summary-list strong {
            color: #06b6d4;
        }

        .summary-list .red {
            color: #ef4444;
        }

        .summary-list .yellow {
            color: #eab308;
        }

        .summary-list .green {
            color: #22c55e;
        }

        /* Responsive */
        @media (max-width: 768px) {
            .header-content {
                flex-direction: column;
            }

            .filter-grid {
                grid-template-columns: 1fr;
            }

            .charts-grid {
                grid-template-columns: 1fr;
            }

            .donut-grid {
                grid-template-columns: 1fr;
            }

            .summary-grid {
                grid-template-columns: 1fr;
            }

            h1 {
                font-size: 20px;
            }

            .kpi-value {
                font-size: 28px;
            }
        }

        /* Loading */
        .loading {
            text-align: center;
            padding: 40px;
            color: #cbd5e1;
        }

        .spinner {
            border: 3px solid rgba(6, 182, 212, 0.2);
            border-top: 3px solid #06b6d4;
            border-radius: 50%;
            width: 40px;
            height: 40px;
            animation: spin 1s linear infinite;
            margin: 0 auto 15px;
        }

        @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
        }
    </style>
</head>
<body>
    <div class="container">
        <!-- Header -->
        <header>
            <div class="header-content">
                <div>
                    <h1>DDNM - Diretoria de Desenvolvimento Nuclear da Marinha</h1>
                    <p class="header-subtitle">Dashboard de Indicadores de Qualidade - GRAFIs</p>
                    <p class="header-reference">Referência: <span id="referenceDate">Aguardando dados...</span></p>
                </div>
                <div class="header-stats">
                    <div class="stat-box">
                        <div class="stat-value" id="totalDocs">0</div>
                        <div class="stat-label">Total de Documentos</div>
                    </div>
                    <button class="export-btn" onclick="exportToPDF()">
                        ⬇️ Exportar PDF
                    </button>
                </div>
            </div>
        </header>

        <!-- Main Content -->
        <main>
            <!-- Upload Panel -->
            <div class="upload-panel">
                <div class="upload-header">
                    <div class="upload-title">📤 Carregar Arquivo de Dados</div>
                    <button class="upload-toggle" onclick="toggleUpload()">Abrir</button>
                </div>
                <div class="upload-content active" id="uploadContent">
                    <p style="color: #cbd5e1; font-size: 13px; margin-bottom: 15px;">
                        Carregue o arquivo de dados (Excel ou CSV) para visualizar os indicadores. O arquivo deve conter as colunas necessárias para cálculo dos indicadores.
                    </p>
                    <div class="upload-area" onclick="document.getElementById('fileInput').click()">
                        <div class="upload-icon">📁</div>
                        <div class="upload-text">Clique para selecionar ou arraste um arquivo</div>
                        <div class="upload-hint">Formatos aceitos: .xlsx, .xls, .csv</div>
                        <div id="fileName" style="margin-top: 10px; color: #06b6d4;"></div>
                    </div>
                    <input type="file" id="fileInput" accept=".xlsx,.xls,.csv" onchange="handleFileUpload(event)">
                </div>
            </div>

            <!-- Filter Section -->
            <div class="filter-section">
                <div class="filter-title">
                    <span class="filter-line"></span>
                    Filtro Temporal
                </div>
                <div class="filter-grid">
                    <div class="filter-group">
                        <label class="filter-label">Período Inicial</label>
                        <select id="startPeriod" onchange="updateFilters()">
                            <!-- Opções serão preenchidas dinamicamente -->
                        </select>
                    </div>
                    <div class="filter-group">
                        <label class="filter-label">Período Final</label>
                        <select id="endPeriod" onchange="updateFilters()">
                            <!-- Opções serão preenchidas dinamicamente -->
                        </select>
                    </div>
                </div>
                <div class="period-display" id="periodDisplay">
                    Carregue um arquivo para visualizar os períodos disponíveis
                </div>
            </div>

            <!-- KPI Section -->
            <div class="kpi-section">
                <div class="section-title">
                    <span class="filter-line"></span>
                    Indicadores por Etapa
                </div>
                <div class="kpi-grid">
                    <div class="kpi-card">
                        <div class="status-icon" id="radStatus">🔴</div>
                        <div class="kpi-title">RAD (Registro e Análise de Documentos)</div>
                        <div>
                            <span class="kpi-value" id="radValue">0</span>
                            <span class="kpi-unit">dias</span>
                        </div>
                        <div class="kpi-subtitle" id="radSubtitle">SLA: 15 dias | Conformidade: 0%</div>
                    </div>
                    <div class="kpi-card">
                        <div class="status-icon" id="ratStatus">🟡</div>
                        <div class="kpi-title">RAT (Revisão e Aprovação Técnica)</div>
                        <div>
                            <span class="kpi-value" id="ratValue">0</span>
                            <span class="kpi-unit">dias</span>
                        </div>
                        <div class="kpi-subtitle" id="ratSubtitle">SLA: 15 dias | Conformidade: 0%</div>
                    </div>
                    <div class="kpi-card">
                        <div class="status-icon" id="apStatus">🟢</div>
                        <div class="kpi-title">AP (Aprovação Final)</div>
                        <div>
                            <span class="kpi-value" id="apValue">0</span>
                            <span class="kpi-unit">dias</span>
                        </div>
                        <div class="kpi-subtitle" id="apSubtitle">SLA: 15 dias | Conformidade: 0%</div>
                    </div>
                </div>
            </div>

            <!-- Charts Section -->
            <div class="charts-grid">
                <div class="chart-container">
                    <div class="chart-title">📊 Eficiência por Etapa (Média Real vs SLA)</div>
                    <canvas id="efficiencyChart"></canvas>
                </div>
                <div class="chart-container">
                    <div class="chart-title">📈 Fluxo Mensal (Emitidos vs Concluídos)</div>
                    <canvas id="flowChart"></canvas>
                </div>
            </div>

            <!-- Donut Charts -->
            <div class="donut-grid">
                <div class="donut-container">
                    <div class="donut-title">🍩 Conformidade RAD</div>
                    <canvas id="donutRAD" class="donut-canvas"></canvas>
                    <div class="donut-stats">
                        <div class="donut-stat">No Prazo: <span id="radOnTime">0</span></div>
                        <div class="donut-stat">Atrasado: <span id="radLate">0</span></div>
                    </div>
                </div>
                <div class="donut-container">
                    <div class="donut-title">🍩 Conformidade RAT</div>
                    <canvas id="donutRAT" class="donut-canvas"></canvas>
                    <div class="donut-stats">
                        <div class="donut-stat">No Prazo: <span id="ratOnTime">0</span></div>
                        <div class="donut-stat">Atrasado: <span id="ratLate">0</span></div>
                    </div>
                </div>
                <div class="donut-container">
                    <div class="donut-title">🍩 Conformidade AP</div>
                    <canvas id="donutAP" class="donut-canvas"></canvas>
                    <div class="donut-stats">
                        <div class="donut-stat">No Prazo: <span id="apOnTime">0</span></div>
                        <div class="donut-stat">Atrasado: <span id="apLate">0</span></div>
                    </div>
                </div>
            </div>

            <!-- Summary Section -->
            <div class="summary-section">
                <div class="section-title">
                    <span class="filter-line"></span>
                    Resumo Executivo
                </div>
                <div class="summary-grid">
                    <div class="summary-group">
                        <h3>Métricas do Período</h3>
                        <ul class="summary-list" id="summaryMetrics">
                            <li><strong>Documentos Processados:</strong> 0</li>
                            <li><strong>Média RAD:</strong> 0 dias</li>
                            <li><strong>Média RAT:</strong> 0 dias</li>
                            <li><strong>Média AP:</strong> 0 dias</li>
                        </ul>
                    </div>
                    <div class="summary-group">
                        <h3>Recomendações</h3>
                        <ul class="summary-list" id="summaryRecommendations">
                            <li>• Carregue um arquivo para visualizar recomendações</li>
                        </ul>
                    </div>
                </div>
            </div>
        </main>
    </div>

    <script>
        // Variáveis globais
        let rawData = [];
        let processedData = [];
        let dateRange = [];
        let efficiencyChart, flowChart, donutRADChart, donutRATChart, donutAPChart;
        
        // Constantes
        const SLA_DAYS = 15;

        // Mapeamento de colunas esperadas no arquivo
        const EXPECTED_COLUMNS = {
            DATA_EMISSAO: 'Data Emissão',
            DATA_RAD: 'Data RAD',
            DATA_RAT: 'Data RAT', 
            DATA_AP: 'Data AP',
            TEMPO_RAD: 'Tempo RAD (dias)',
            TEMPO_RAT: 'Tempo RAT (dias)',
            TEMPO_AP: 'Tempo AP (dias)',
            STATUS_RAD: 'Status RAD',
            STATUS_RAT: 'Status RAT',
            STATUS_AP: 'Status AP'
        };

        // Função para carregar e processar o arquivo
        async function handleFileUpload(event) {
            const file = event.target.files[0];
            if (!file) return;

            // Mostrar nome do arquivo
            document.getElementById('fileName').textContent = `Arquivo selecionado: ${file.name}`;
            
            // Mostrar loading
            showLoading(true);

            try {
                // Ler arquivo Excel/CSV
                const data = await readFile(file);
                
                // Processar dados brutos
                rawData = processRawData(data);
                
                // Atualizar interface
                updateDateFilters();
                updateDashboard();
                
                showLoading(false);
                alert(`Arquivo "${file.name}" processado com sucesso!\n${rawData.length} registros carregados.`);
                
            } catch (error) {
                showLoading(false);
                alert(`Erro ao processar arquivo: ${error.message}`);
                console.error('Erro detalhado:', error);
            }
        }

        // Função para ler o arquivo
        function readFile(file) {
            return new Promise((resolve, reject) => {
                const reader = new FileReader();
                
                reader.onload = function(e) {
                    try {
                        const data = e.target.result;
                        let result;
                        
                        if (file.name.endsWith('.csv')) {
                            // Processar CSV
                            const lines = data.split('\n');
                            const headers = lines[0].split(',').map(h => h.trim());
                            const rows = lines.slice(1).map(line => {
                                const values = line.split(',');
                                const obj = {};
                                headers.forEach((header, index) => {
                                    obj[header] = values[index] ? values[index].trim() : '';
                                });
                                return obj;
                            }).filter(row => Object.keys(row).length > 0);
                            result = rows;
                        } else {
                            // Processar Excel
                            const workbook = XLSX.read(data, { type: 'binary' });
                            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                            result = XLSX.utils.sheet_to_json(firstSheet);
                        }
                        
                        resolve(result);
                    } catch (error) {
                        reject(error);
                    }
                };
                
                reader.onerror = reject;
                
                if (file.name.endsWith('.csv')) {
                    reader.readAsText(file);
                } else {
                    reader.readAsBinaryString(file);
                }
            });
        }

        // Função para processar dados brutos
        function processRawData(data) {
            if (!Array.isArray(data) || data.length === 0) {
                throw new Error('Dados inválidos ou vazios');
            }

            // Validar colunas mínimas necessárias
            const firstRow = data[0];
            const hasRequiredColumns = Object.values(EXPECTED_COLUMNS).some(col => 
                Object.keys(firstRow).some(key => key.includes(col))
            );

            if (!hasRequiredColumns) {
                throw new Error('Arquivo não contém as colunas esperadas para cálculo dos indicadores');
            }

            // Normalizar dados
            return data.map(row => {
                const processedRow = {};
                
                // Mapear colunas
                Object.keys(row).forEach(key => {
                    const value = row[key];
                    
                    // Converter datas
                    if (key.toLowerCase().includes('data')) {
                        processedRow[key] = parseDate(value);
                    }
                    // Converter números
                    else if (key.toLowerCase().includes('tempo') || key.toLowerCase().includes('dias')) {
                        processedRow[key] = parseNumber(value);
                    }
                    // Manter outros valores
                    else {
                        processedRow[key] = value;
                    }
                });

                // Calcular status se não existir
                if (!processedRow[EXPECTED_COLUMNS.STATUS_RAD] && processedRow[EXPECTED_COLUMNS.TEMPO_RAD]) {
                    processedRow[EXPECTED_COLUMNS.STATUS_RAD] = processedRow[EXPECTED_COLUMNS.TEMPO_RAD] <= SLA_DAYS ? 'No Prazo' : 'Atrasado';
                }
                
                if (!processedRow[EXPECTED_COLUMNS.STATUS_RAT] && processedRow[EXPECTED_COLUMNS.TEMPO_RAT]) {
                    processedRow[EXPECTED_COLUMNS.STATUS_RAT] = processedRow[EXPECTED_COLUMNS.TEMPO_RAT] <= SLA_DAYS ? 'No Prazo' : 'Atrasado';
                }
                
                if (!processedRow[EXPECTED_COLUMNS.STATUS_AP] && processedRow[EXPECTED_COLUMNS.TEMPO_AP]) {
                    processedRow[EXPECTED_COLUMNS.STATUS_AP] = processedRow[EXPECTED_COLUMNS.TEMPO_AP] <= SLA_DAYS ? 'No Prazo' : 'Atrasado';
                }

                return processedRow;
            });
        }

        // Função para parsear datas
        function parseDate(value) {
            if (!value) return null;
            
            // Tentar diferentes formatos
            const dateFormats = [
                'DD/MM/YYYY',
                'MM/DD/YYYY', 
                'YYYY-MM-DD',
                'DD-MM-YYYY',
                'MM-DD-YYYY'
            ];
            
            for (let format of dateFormats) {
                const date = moment(value, format, true);
                if (date.isValid()) {
                    return date.toDate();
                }
            }
            
            // Se não conseguir parsear, retorna null
            return null;
        }

        // Função para parsear números
        function parseNumber(value) {
            if (value === null || value === undefined || value === '') return 0;
            
            // Remover caracteres não numéricos, exceto ponto decimal
            const numStr = String(value).replace(/[^\d.,]/g, '');
            
            // Converter vírgula para ponto se necessário
            const normalized = numStr.replace(',', '.');
            
            const num = parseFloat(normalized);
            return isNaN(num) ? 0 : num;
        }

        // Função para filtrar dados por período
        function filterDataByPeriod(startPeriod, endPeriod) {
            if (!rawData.length) return [];
            
            const startDate = parseDate(startPeriod + '-01');
            const endDate = parseDate(endPeriod + '-01');
            
            // Ajustar endDate para o final do mês
            const endOfMonth = new Date(endDate.getFullYear(), endDate.getMonth() + 1, 0);
            
            return rawData.filter(row => {
                const dataEmissao = row[EXPECTED_COLUMNS.DATA_EMISSAO];
                if (!dataEmissao) return false;
                
                return dataEmissao >= startDate && dataEmissao <= endOfMonth;
            });
        }

        // Função para calcular indicadores
        function calculateIndicators(data) {
            const indicators = {
                totalDocs: data.length,
                rad: { total: 0, sum: 0, onTime: 0, late: 0 },
                rat: { total: 0, sum: 0, onTime: 0, late: 0 },
                ap: { total: 0, sum: 0, onTime: 0, late: 0 },
                monthlyFlow: {},
                sla: SLA_DAYS
            };

            // Processar cada registro
            data.forEach(row => {
                // RAD
                if (row[EXPECTED_COLUMNS.TEMPO_RAD]) {
                    indicators.rad.total++;
                    indicators.rad.sum += row[EXPECTED_COLUMNS.TEMPO_RAD];
                    
                    const status = row[EXPECTED_COLUMNS.STATUS_RAD] || 
                                 (row[EXPECTED_COLUMNS.TEMPO_RAD] <= SLA_DAYS ? 'No Prazo' : 'Atrasado');
                    
                    if (status === 'No Prazo' || status === 'Conforme') {
                        indicators.rad.onTime++;
                    } else {
                        indicators.rad.late++;
                    }
                }

                // RAT
                if (row[EXPECTED_COLUMNS.TEMPO_RAT]) {
                    indicators.rat.total++;
                    indicators.rat.sum += row[EXPECTED_COLUMNS.TEMPO_RAT];
                    
                    const status = row[EXPECTED_COLUMNS.STATUS_RAT] || 
                                 (row[EXPECTED_COLUMNS.TEMPO_RAT] <= SLA_DAYS ? 'No Prazo' : 'Atrasado');
                    
                    if (status === 'No Prazo' || status === 'Conforme') {
                        indicators.rat.onTime++;
                    } else {
                        indicators.rat.late++;
                    }
                }

                // AP
                if (row[EXPECTED_COLUMNS.TEMPO_AP]) {
                    indicators.ap.total++;
                    indicators.ap.sum += row[EXPECTED_COLUMNS.TEMPO_AP];
                    
                    const status = row[EXPECTED_COLUMNS.STATUS_AP] || 
                                 (row[EXPECTED_COLUMNS.TEMPO_AP] <= SLA_DAYS ? 'No Prazo' : 'Atrasado');
                    
                    if (status === 'No Prazo' || status === 'Conforme') {
                        indicators.ap.onTime++;
                    } else {
                        indicators.ap.late++;
                    }
                }

                // Fluxo mensal
                if (row[EXPECTED_COLUMNS.DATA_EMISSAO]) {
                    const monthKey = `${row[EXPECTED_COLUMNS.DATA_EMISSAO].getFullYear()}-${String(row[EXPECTED_COLUMNS.DATA_EMISSAO].getMonth() + 1).padStart(2, '0')}`;
                    
                    if (!indicators.monthlyFlow[monthKey]) {
                        indicators.monthlyFlow[monthKey] = { emitidos: 0, concluidos: 0 };
                    }
                    
                    indicators.monthlyFlow[monthKey].emitidos++;
                    
                    // Considerar concluído se tiver data de AP
                    if (row[EXPECTED_COLUMNS.DATA_AP]) {
                        indicators.monthlyFlow[monthKey].concluidos++;
                    }
                }
            });

            // Calcular médias
            indicators.rad.average = indicators.rad.total > 0 ? indicators.rad.sum / indicators.rad.total : 0;
            indicators.rat.average = indicators.rat.total > 0 ? indicators.rat.sum / indicators.rat.total : 0;
            indicators.ap.average = indicators.ap.total > 0 ? indicators.ap.sum / indicators.ap.total : 0;

            // Calcular conformidades
            indicators.rad.conformity = indicators.rad.total > 0 ? 
                (indicators.rad.onTime / indicators.rad.total * 100) : 0;
            indicators.rat.conformity = indicators.rat.total > 0 ? 
                (indicators.rat.onTime / indicators.rat.total * 100) : 0;
            indicators.ap.conformity = indicators.ap.total > 0 ? 
                (indicators.ap.onTime / indicators.ap.total * 100) : 0;

            return indicators;
        }

        // Função para atualizar o dashboard completo
        function updateDashboard() {
            if (!rawData.length) return;

            // Obter períodos selecionados
            const startPeriod = document.getElementById('startPeriod').value;
            const endPeriod = document.getElementById('endPeriod').value;
            
            // Filtrar dados
            const filteredData = filterDataByPeriod(startPeriod, endPeriod);
            
            // Calcular indicadores
            const indicators = calculateIndicators(filteredData);
            
            // Atualizar KPIs
            updateKPIs(indicators);
            
            // Atualizar gráficos
            updateCharts(indicators);
            
            // Atualizar resumo
            updateSummary(indicators);
        }

        // Função para atualizar KPIs
        function updateKPIs(indicators) {
            // Total de documentos
            document.getElementById('totalDocs').textContent = indicators.totalDocs;
            
            // RAD
            const radValue = indicators.rad.average.toFixed(2);
            document.getElementById('radValue').textContent = radValue;
            document.getElementById('radSubtitle').textContent = 
                `SLA: ${SLA_DAYS} dias | Conformidade: ${indicators.rad.conformity.toFixed(1)}%`;
            document.getElementById('radOnTime').textContent = indicators.rad.onTime;
            document.getElementById('radLate').textContent = indicators.rad.late;
            document.getElementById('radStatus').textContent = 
                indicators.rad.conformity >= 70 ? '🟢' : indicators.rad.conformity >= 40 ? '🟡' : '🔴';

            // RAT
            const ratValue = indicators.rat.average.toFixed(2);
            document.getElementById('ratValue').textContent = ratValue;
            document.getElementById('ratSubtitle').textContent = 
                `SLA: ${SLA_DAYS} dias | Conformidade: ${indicators.rat.conformity.toFixed(1)}%`;
            document.getElementById('ratOnTime').textContent = indicators.rat.onTime;
            document.getElementById('ratLate').textContent = indicators.rat.late;
            document.getElementById('ratStatus').textContent = 
                indicators.rat.conformity >= 70 ? '🟢' : indicators.rat.conformity >= 40 ? '🟡' : '🔴';

            // AP
            const apValue = indicators.ap.average.toFixed(2);
            document.getElementById('apValue').textContent = apValue;
            document.getElementById('apSubtitle').textContent = 
                `SLA: ${SLA_DAYS} dias | Conformidade: ${indicators.ap.conformity.toFixed(1)}%`;
            document.getElementById('apOnTime').textContent = indicators.ap.onTime;
            document.getElementById('apLate').textContent = indicators.ap.late;
            document.getElementById('apStatus').textContent = 
                indicators.ap.conformity >= 70 ? '🟢' : indicators.ap.conformity >= 40 ? '🟡' : '🔴';
        }

        // Função para atualizar gráficos
        function updateCharts(indicators) {
            // Gráfico de eficiência
            updateEfficiencyChart(indicators);
            
            // Gráfico de fluxo
            updateFlowChart(indicators);
            
            // Gráficos donut
            updateDonutCharts(indicators);
        }

        // Função para atualizar gráfico de eficiência
        function updateEfficiencyChart(indicators) {
            const ctx = document.getElementById('efficiencyChart');
            
            // Destruir gráfico existente
            if (efficiencyChart) {
                efficiencyChart.destroy();
            }
            
            efficiencyChart = new Chart(ctx, {
                type: 'bar',
                data: {
                    labels: ['RAD', 'RAT', 'AP'],
                    datasets: [
                        {
                            label: 'Média Real (dias)',
                            data: [indicators.rad.average, indicators.rat.average, indicators.ap.average],
                            backgroundColor: '#ef4444',
                            borderRadius: 4
                        },
                        {
                            label: 'SLA (dias)',
                            data: [SLA_DAYS, SLA_DAYS, SLA_DAYS],
                            backgroundColor: '#22c55e',
                            borderRadius: 4
                        }
                    ]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: true,
                    plugins: {
                        legend: {
                            labels: { color: '#cbd5e1', font: { size: 12 } }
                        }
                    },
                    scales: {
                        y: {
                            beginAtZero: true,
                            ticks: { color: '#cbd5e1' },
                            grid: { color: 'rgba(71, 85, 105, 0.2)' }
                        },
                        x: {
                            ticks: { color: '#cbd5e1' },
                            grid: { color: 'rgba(71, 85, 105, 0.2)' }
                        }
                    }
                }
            });
        }

        // Função para atualizar gráfico de fluxo
        function updateFlowChart(indicators) {
            const ctx = document.getElementById('flowChart');
            
            // Preparar dados mensais ordenados
            const months = Object.keys(indicators.monthlyFlow).sort();
            const labels = months.map(m => {
                const [year, month] = m.split('-');
                return `${getMonthName(parseInt(month))}/${year.slice(2)}`;
            });
            
            const emitidosData = months.map(m => indicators.monthlyFlow[m].emitidos);
            const concluidosData = months.map(m => indicators.monthlyFlow[m].concluidos);
            
            // Destruir gráfico existente
            if (flowChart) {
                flowChart.destroy();
            }
            
            flowChart = new Chart(ctx, {
                type: 'line',
                data: {
                    labels: labels,
                    datasets: [
                        {
                            label: 'Emitidos',
                            data: emitidosData,
                            borderColor: '#06b6d4',
                            backgroundColor: 'rgba(6, 182, 212, 0.1)',
                            tension: 0.4,
                            fill: true
                        },
                        {
                            label: 'Concluídos',
                            data: concluidosData,
                            borderColor: '#22c55e',
                            backgroundColor: 'rgba(34, 197, 94, 0.1)',
                            tension: 0.4,
                            fill: true
                        }
                    ]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: true,
                    plugins: {
                        legend: {
                            labels: { color: '#cbd5e1', font: { size: 12 } }
                        }
                    },
                    scales: {
                        y: {
                            beginAtZero: true,
                            ticks: { color: '#cbd5e1' },
                            grid: { color: 'rgba(71, 85, 105, 0.2)' }
                        },
                        x: {
                            ticks: { color: '#cbd5e1' },
                            grid: { color: 'rgba(71, 85, 105, 0.2)' }
                        }
                    }
                }
            });
        }

        // Função para atualizar gráficos donut
        function updateDonutCharts(indicators) {
            // Destruir gráficos existentes
            if (donutRADChart) donutRADChart.destroy();
            if (donutRATChart) donutRATChart.destroy();
            if (donutAPChart) donutAPChart.destroy();
            
            // Criar novos gráficos
            donutRADChart = createDonutChart('donutRAD', 
                indicators.rad.onTime, 
                indicators.rad.late, 
                indicators.rad.conformity >= 70 ? '#22c55e' : indicators.rad.conformity >= 40 ? '#eab308' : '#ef4444'
            );
            
            donutRATChart = createDonutChart('donutRAT', 
                indicators.rat.onTime, 
                indicators.rat.late, 
                indicators.rat.conformity >= 70 ? '#22c55e' : indicators.rat.conformity >= 40 ? '#eab308' : '#ef4444'
            );
            
            donutAPChart = createDonutChart('donutAP', 
                indicators.ap.onTime, 
                indicators.ap.late, 
                indicators.ap.conformity >= 70 ? '#22c55e' : indicators.ap.conformity >= 40 ? '#eab308' : '#ef4444'
            );
        }

        // Função auxiliar para criar gráficos donut
        function createDonutChart(canvasId, onTime, late, color) {
            const ctx = document.getElementById(canvasId).getContext('2d');
            return new Chart(ctx, {
                type: 'doughnut',
                data: {
                    labels: ['No Prazo', 'Atrasado'],
                    datasets: [{
                        data: [onTime, late],
                        backgroundColor: [color, 'rgba(71, 85, 105, 0.3)'],
                        borderColor: '#0f172a',
                        borderWidth: 2
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: true,
                    plugins: {
                        legend: {
                            labels: { color: '#cbd5e1', font: { size: 11 } }
                        }
                    }
                }
            });
        }

        // Função para atualizar resumo
        function updateSummary(indicators) {
            // Métricas
            const metricsList = document.getElementById('summaryMetrics');
            metricsList.innerHTML = `
                <li><strong>Documentos Processados:</strong> ${indicators.totalDocs}</li>
                <li><strong>Média RAD:</strong> ${indicators.rad.average.toFixed(2)} dias</li>
                <li><strong>Média RAT:</strong> ${indicators.rat.average.toFixed(2)} dias</li>
                <li><strong>Média AP:</strong> ${indicators.ap.average.toFixed(2)} dias</li>
            `;
            
            // Recomendações
            const recommendationsList = document.getElementById('summaryRecommendations');
            let recommendations = [];
            
            if (indicators.rad.conformity < 30) {
                recommendations.push(`• Foco em <span class="red"><strong>RAD</strong></span>: conformidade de apenas ${indicators.rad.conformity.toFixed(1)}%`);
            } else if (indicators.rad.conformity < 70) {
                recommendations.push(`• <span class="yellow"><strong>RAD</strong></span> necessita atenção: ${indicators.rad.conformity.toFixed(1)}% de conformidade`);
            }
            
            if (indicators.rat.conformity < 60) {
                recommendations.push(`• <span class="yellow"><strong>RAT</strong></span> apresenta conformidade de ${indicators.rat.conformity.toFixed(1)}%`);
            }
            
            if (indicators.ap.conformity >= 70) {
                recommendations.push(`• <span class="green"><strong>AP</strong></span> com melhor desempenho: ${indicators.ap.conformity.toFixed(1)}%`);
            }
            
            if (indicators.rad.conformity < indicators.rat.conformity && indicators.rad.conformity < indicators.ap.conformity) {
                recommendations.push('• Investigar gargalos na etapa inicial (RAD)');
            }
            
            if (recommendations.length === 0) {
                recommendations.push('• Todas as etapas estão dentro dos padrões esperados');
            }
            
            recommendationsList.innerHTML = recommendations.map(rec => `<li>${rec}</li>`).join('');
            
            // Atualizar data de referência
            const startPeriod = document.getElementById('startPeriod').value;
            const endPeriod = document.getElementById('endPeriod').value;
            const startMonth = new Date(startPeriod + '-01').toLocaleDateString('pt-BR', { month: 'long', year: 'numeric' });
            const endMonth = new Date(endPeriod + '-01').toLocaleDateString('pt-BR', { month: 'long', year: 'numeric' });
            document.getElementById('referenceDate').textContent = `${startMonth} a ${endMonth}`;
        }

        // Função para atualizar filtros de data
        function updateDateFilters() {
            if (!rawData.length) return;
            
            // Extrair datas únicas
            const dates = rawData
                .map(row => row[EXPECTED_COLUMNS.DATA_EMISSAO])
                .filter(date => date)
                .map(date => ({
                    year: date.getFullYear(),
                    month: date.getMonth() + 1,
                    key: `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`
                }));
            
            // Ordenar e remover duplicatas
            const uniqueDates = [...new Set(dates.map(d => d.key))].sort();
            
            // Preencher selects
            const startSelect = document.getElementById('startPeriod');
            const endSelect = document.getElementById('endPeriod');
            
            startSelect.innerHTML = '';
            endSelect.innerHTML = '';
            
            uniqueDates.forEach(dateKey => {
                const [year, month] = dateKey.split('-');
                const optionText = `${getMonthName(parseInt(month))} / ${year}`;
                const optionValue = dateKey;
                
                const startOption = new Option(optionText, optionValue);
                const endOption = new Option(optionText, optionValue);
                
                startSelect.add(startOption);
                endSelect.add(endOption);
            });
            
            // Selecionar primeiro e último período por padrão
            if (uniqueDates.length > 0) {
                startSelect.value = uniqueDates[0];
                endSelect.value = uniqueDates[uniqueDates.length - 1];
            }
            
            // Atualizar display
            updateFilters();
        }

        // Função para atualizar filtros
        function updateFilters() {
            if (!rawData.length) {
                document.getElementById('periodDisplay').textContent = 
                    'Carregue um arquivo para visualizar os períodos disponíveis';
                return;
            }
            
            const start = document.getElementById('startPeriod').value;
            const end = document.getElementById('endPeriod').value;
            
            if (start && end) {
                const startMonth = new Date(start + '-01').toLocaleDateString('pt-BR', { month: 'long', year: 'numeric' });
                const endMonth = new Date(end + '-01').toLocaleDateString('pt-BR', { month: 'long', year: 'numeric' });
                document.getElementById('periodDisplay').textContent = 
                    `Período Selecionado: ${startMonth} até ${endMonth}`;
                
                // Atualizar dashboard com novo filtro
                updateDashboard();
            }
        }

        // Funções auxiliares
        function toggleUpload() {
            const content = document.getElementById('uploadContent');
            const btn = event.target;
            content.classList.toggle('active');
            btn.textContent = content.classList.contains('active') ? 'Fechar' : 'Abrir';
        }

        function showLoading(show) {
            // Implementação básica de loading
            if (show) {
                const loadingDiv = document.createElement('div');
                loadingDiv.className = 'loading';
                loadingDiv.innerHTML = `
                    <div class="spinner"></div>
                    <div>Processando arquivo...</div>
                `;
                loadingDiv.id = 'loadingOverlay';
                loadingDiv.style.position = 'fixed';
                loadingDiv.style.top = '0';
                loadingDiv.style.left = '0';
                loadingDiv.style.width = '100%';
                loadingDiv.style.height = '100%';
                loadingDiv.style.backgroundColor = 'rgba(15, 23, 42, 0.9)';
                loadingDiv.style.display = 'flex';
                loadingDiv.style.flexDirection = 'column';
                loadingDiv.style.justifyContent = 'center';
                loadingDiv.style.alignItems = 'center';
                loadingDiv.style.zIndex = '9999';
                document.body.appendChild(loadingDiv);
            } else {
                const loadingDiv = document.getElementById('loadingOverlay');
                if (loadingDiv) {
                    loadingDiv.remove();
                }
            }
        }

        function getMonthName(month) {
            const months = [
                'Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho',
                'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'
            ];
            return months[month - 1] || '';
        }

        function exportToPDF() {
            if (!rawData.length) {
                alert('Carregue um arquivo primeiro para exportar os dados.');
                return;
            }
            
            alert('Funcionalidade de exportação PDF. Os dados atuais podem ser salvos localmente.');
            
            // Opção para salvar dados processados
            const exportData = {
                timestamp: new Date().toISOString(),
                totalDocuments: rawData.length,
                indicators: calculateIndicators(rawData),
                rawData: rawData.slice(0, 100) // Limitar para não ficar muito grande
            };
            
            const dataStr = JSON.stringify(exportData, null, 2);
            const dataUri = 'data:application/json;charset=utf-8,'+ encodeURIComponent(dataStr);
            
            const exportFileDefaultName = `ddnm_dashboard_${new Date().toISOString().slice(0,10)}.json`;
            
            const linkElement = document.createElement('a');
            linkElement.setAttribute('href', dataUri);
            linkElement.setAttribute('download', exportFileDefaultName);
            linkElement.click();
        }

        // Carregar moment.js para parse de datas
        if (typeof moment === 'undefined') {
            const script = document.createElement('script');
            script.src = 'https://cdnjs.cloudflare.com/ajax/libs/moment.js/2.29.4/moment.min.js';
            script.onload = function() {
                console.log('Moment.js carregado para parse de datas');
            };
            document.head.appendChild(script);
        }

        // Inicializar
        window.addEventListener('load', function() {
            console.log('Dashboard DDNM inicializado. Aguardando arquivo de dados...');
            document.getElementById('uploadContent').classList.add('active');
        });
    </script>
</body>
</html>
