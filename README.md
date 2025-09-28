<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Excel Real-Time Attendance System</title>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <script src="https://appsforoffice.microsoft.com/lib/1.1/hosted/office.js"></script>
    <style>
        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }

        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: linear-gradient(135deg, #0078d4 0%, #106ebe 100%);
            min-height: 100vh;
            padding: 10px;
        }

        .container {
            max-width: 1400px;
            margin: 0 auto;
            background: white;
            border-radius: 20px;
            box-shadow: 0 25px 50px rgba(0,0,0,0.2);
            overflow: hidden;
        }

        .header {
            background: linear-gradient(135deg, #0078d4 0%, #106ebe 100%);
            color: white;
            padding: 25px;
            text-align: center;
            position: relative;
        }

        .excel-logo {
            display: inline-flex;
            align-items: center;
            gap: 15px;
            margin-bottom: 15px;
        }

        .excel-logo::before {
            content: '📊';
            font-size: 2.5em;
            background: #217346;
            padding: 10px;
            border-radius: 10px;
        }

        .header h1 {
            font-size: 2.5em;
            margin-bottom: 10px;
            font-weight: 300;
        }

        .sync-status {
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 10px;
            background: rgba(255,255,255,0.15);
            padding: 12px 20px;
            border-radius: 25px;
            margin-top: 15px;
            backdrop-filter: blur(10px);
        }

        .excel-indicator {
            width: 12px;
            height: 12px;
            border-radius: 50%;
            background: #217346;
            animation: pulse 2s infinite;
        }

        .excel-indicator.offline {
            background: #d13438;
            animation: none;
        }

        @keyframes pulse {
            0% { opacity: 1; transform: scale(1); }
            50% { opacity: 0.5; transform: scale(1.1); }
            100% { opacity: 1; transform: scale(1); }
        }

        .main-content {
            padding: 30px;
        }

        .excel-setup {
            background: linear-gradient(135deg, #217346 0%, #0e5a2b 100%);
            color: white;
            padding: 30px;
            border-radius: 15px;
            margin-bottom: 30px;
        }

        .excel-setup h2 {
            margin-bottom: 20px;
            display: flex;
            align-items: center;
            gap: 10px;
        }

        .setup-methods {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(300px, 1fr));
            gap: 20px;
            margin-top: 20px;
        }

        .method-card {
            background: rgba(255,255,255,0.1);
            padding: 25px;
            border-radius: 15px;
            backdrop-filter: blur(10px);
            border: 1px solid rgba(255,255,255,0.2);
        }

        .method-card h3 {
            margin-bottom: 15px;
            display: flex;
            align-items: center;
            gap: 10px;
        }

        .method-card ul {
            list-style: none;
            padding-left: 0;
        }

        .method-card li {
            margin-bottom: 10px;
            padding-left: 20px;
            position: relative;
        }

        .method-card li::before {
            content: '✅';
            position: absolute;
            left: 0;
        }

        .excel-controls {
            background: #f8f9fa;
            padding: 25px;
            border-radius: 15px;
            margin-bottom: 25px;
        }

        .excel-controls h3 {
            color: #217346;
            margin-bottom: 20px;
            display: flex;
            align-items: center;
            gap: 10px;
        }

        .control-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 15px;
            margin-bottom: 20px;
        }

        .btn {
            padding: 14px 20px;
            border: none;
            border-radius: 10px;
            cursor: pointer;
            font-weight: 600;
            text-transform: uppercase;
            letter-spacing: 1px;
            transition: all 0.3s ease;
            font-size: 14px;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 8px;
        }

        .btn:hover {
            transform: translateY(-2px);
            box-shadow: 0 10px 25px rgba(0,0,0,0.2);
        }

        .btn-excel {
            background: linear-gradient(135deg, #217346 0%, #0e5a2b 100%);
            color: white;
        }

        .btn-primary {
            background: linear-gradient(135deg, #0078d4 0%, #106ebe 100%);
            color: white;
        }

        .btn-success {
            background: linear-gradient(135deg, #107c10 0%, #0e6b0e 100%);
            color: white;
        }

        .btn-warning {
            background: linear-gradient(135deg, #ff8c00 0%, #e67700 100%);
            color: white;
        }

        .btn-danger {
            background: linear-gradient(135deg, #d13438 0%, #b22a2f 100%);
            color: white;
        }

        .form-control {
            width: 100%;
            padding: 12px 15px;
            border: 2px solid #e1e5e9;
            border-radius: 8px;
            font-size: 16px;
            transition: all 0.3s ease;
        }

        .form-control:focus {
            outline: none;
            border-color: #0078d4;
            box-shadow: 0 0 0 3px rgba(0, 120, 212, 0.1);
        }

        .dashboard {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
            gap: 20px;
            margin-bottom: 30px;
        }

        .stat-card {
            background: white;
            padding: 25px;
            border-radius: 15px;
            text-align: center;
            box-shadow: 0 8px 25px rgba(0,0,0,0.1);
            border-top: 5px solid #217346;
            transition: all 0.3s ease;
        }

        .stat-card:hover {
            transform: translateY(-5px);
            box-shadow: 0 15px 35px rgba(0,0,0,0.15);
        }

        .stat-number {
            font-size: 2.5em;
            font-weight: 700;
            color: #217346;
            margin-bottom: 10px;
        }

        .stat-label {
            color: #666;
            font-weight: 500;
            font-size: 13px;
            text-transform: uppercase;
            letter-spacing: 1px;
        }

        .section {
            background: white;
            border-radius: 15px;
            box-shadow: 0 8px 25px rgba(0,0,0,0.1);
            margin-bottom: 25px;
            overflow: hidden;
        }

        .section-header {
            background: linear-gradient(135deg, #f8f9fa 0%, #e9ecef 100%);
            padding: 20px 25px;
            border-bottom: 1px solid #e9ecef;
        }

        .section-header h2 {
            color: #333;
            font-size: 1.4em;
            display: flex;
            align-items: center;
            gap: 10px;
            margin: 0;
        }

        .section-content {
            padding: 25px;
        }

        .quick-actions {
            display: grid;
            grid-template-columns: 2fr 1fr 1fr 1fr 1fr;
            gap: 15px;
            align-items: end;
            margin-bottom: 20px;
        }

        .worker-search {
            position: relative;
        }

        .worker-search input {
            padding-left: 45px;
        }

        .worker-search::before {
            content: '🔍';
            position: absolute;
            left: 15px;
            top: 50%;
            transform: translateY(-50%);
            font-size: 18px;
            z-index: 1;
        }

        .attendance-grid {
            display: grid;
            grid-template-columns: repeat(auto-fill, minmax(300px, 1fr));
            gap: 15px;
            max-height: 500px;
            overflow-y: auto;
            padding: 15px;
            background: #f8f9fa;
            border-radius: 10px;
        }

        .worker-card {
            background: white;
            padding: 18px;
            border-radius: 12px;
            box-shadow: 0 4px 15px rgba(0,0,0,0.1);
            border-left: 4px solid #0078d4;
            transition: all 0.3s ease;
        }

        .worker-card:hover {
            transform: translateY(-3px);
            box-shadow: 0 8px 25px rgba(0,0,0,0.15);
        }

        .worker-card.marked {
            opacity: 0.7;
            border-left-color: #107c10;
            background: #f0f8f0;
        }

        .worker-info {
            margin-bottom: 15px;
        }

        .worker-name {
            font-size: 16px;
            font-weight: 600;
            color: #333;
            margin-bottom: 5px;
        }

        .worker-details {
            color: #666;
            font-size: 13px;
            line-height: 1.4;
        }

        .action-buttons {
            display: grid;
            grid-template-columns: repeat(2, 1fr);
            gap: 8px;
        }

        .btn-small {
            padding: 8px 12px;
            font-size: 12px;
            border-radius: 6px;
        }

        .data-table {
            width: 100%;
            border-collapse: collapse;
            font-size: 14px;
            background: white;
            border-radius: 10px;
            overflow: hidden;
        }

        .data-table th {
            background: linear-gradient(135deg, #217346 0%, #0e5a2b 100%);
            color: white;
            padding: 15px 12px;
            text-align: left;
            font-weight: 600;
            text-transform: uppercase;
            letter-spacing: 0.5px;
            font-size: 12px;
        }

        .data-table td {
            padding: 15px 12px;
            border-bottom: 1px solid #e9ecef;
            vertical-align: middle;
        }

        .data-table tr:nth-child(even) {
            background-color: #f8f9fa;
        }

        .data-table tr:hover {
            background-color: #e3f2fd;
        }

        .status-badge {
            padding: 5px 12px;
            border-radius: 15px;
            font-size: 12px;
            font-weight: 600;
            text-transform: uppercase;
        }

        .status-present { background: #d4edda; color: #155724; }
        .status-absent { background: #f8d7da; color: #721c24; }
        .status-late { background: #fff3cd; color: #856404; }
        .status-overtime { background: #cce5ff; color: #004085; }

        .alert {
            padding: 15px 20px;
            border-radius: 10px;
            margin-bottom: 20px;
            display: none;
            font-weight: 500;
            border-left: 5px solid;
        }

        .alert-success {
            background: #d4edda;
            color: #155724;
            border-left-color: #107c10;
        }

        .alert-error {
            background: #f8d7da;
            color: #721c24;
            border-left-color: #d13438;
        }

        .excel-file-info {
            background: #e3f2fd;
            padding: 20px;
            border-radius: 10px;
            margin-bottom: 20px;
            border-left: 5px solid #0078d4;
        }

        .file-path {
            font-family: 'Courier New', monospace;
            background: rgba(0,0,0,0.05);
            padding: 8px 12px;
            border-radius: 5px;
            font-size: 14px;
            word-break: break-all;
        }

        .hidden {
            display: none !important;
        }

        @media (max-width: 768px) {
            .main-content { padding: 20px; }
            .quick-actions { grid-template-columns: 1fr; }
            .attendance-grid { grid-template-columns: 1fr; }
            .setup-methods { grid-template-columns: 1fr; }
            .control-grid { grid-template-columns: 1fr; }
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <div class="excel-logo">
                <h1>Microsoft Excel Attendance System</h1>
            </div>
            <p>Real-Time Synchronization with Excel Files | 200+ Workers | Multi-Supervisor Support</p>
            <div class="sync-status">
                <div class="excel-indicator" id="excelIndicator"></div>
                <span id="excelStatus">Excel Integration Ready</span>
            </div>
        </div>

        <div class="main-content">
            <!-- Excel Integration Setup -->
            <div class="excel-setup">
                <h2>📊 Microsoft Excel Real-Time Integration</h2>
                <p>Choose your preferred method for real-time Excel synchronization:</p>
                
                <div class="setup-methods">
                    <div class="method-card">
                        <h3>🌐 Method 1: Office 365 Online</h3>
                        <ul>
                            <li>Works with Excel Online (office.com)</li>
                            <li>Real-time collaboration like Google Sheets</li>
                            <li>Multiple users can edit simultaneously</li>
                            <li>Auto-saves every change instantly</li>
                            <li>Access from any device with internet</li>
                        </ul>
                        <button class="btn btn-excel" onclick="setupOffice365()" style="margin-top: 15px;">🔗 Connect Office 365</button>
                    </div>
                    
                    <div class="method-card">
                        <h3>💻 Method 2: Desktop Excel + OneDrive</h3>
                        <ul>
                            <li>Save Excel file in OneDrive folder</li>
                            <li>Desktop Excel auto-syncs changes</li>
                            <li>Multiple people can access same file</li>
                            <li>Works with Excel 2016 or newer</li>
                            <li>Offline capability with sync when online</li>
                        </ul>
                        <button class="btn btn-excel" onclick="setupOneDrive()" style="margin-top: 15px;">☁️ Setup OneDrive Sync</button>
                    </div>
                    
                    <div class="method-card">
                        <h3>📂 Method 3: Network Share + Auto-Export</h3>
                        <ul>
                            <li>Shared network folder access</li>
                            <li>Auto-export Excel files every 5 minutes</li>
                            <li>Works with any version of Excel</li>
                            <li>No internet required for local network</li>
                            <li>Email notifications on file updates</li>
                        </ul>
                        <button class="btn btn-excel" onclick="setupNetworkShare()" style="margin-top: 15px;">🏢 Setup Network Share</button>
                    </div>
                </div>
            </div>

            <!-- Excel File Configuration -->
            <div class="excel-controls">
                <h3>⚙️ Excel File Configuration</h3>
                
                <div class="excel-file-info">
                    <h4>📁 Current Excel File:</h4>
                    <div class="file-path" id="currentFilePath">No Excel file configured</div>
                    <div style="margin-top: 10px; font-size: 14px; color: #666;">
                        <strong>Last Updated:</strong> <span id="lastExcelUpdate">Never</span>
                        <strong style="margin-left: 20px;">Size:</strong> <span id="fileSize">0 KB</span>
                        <strong style="margin-left: 20px;">Records:</strong> <span id="recordCount">0</span>
                    </div>
                </div>
                
                <div class="control-grid">
                    <button class="btn btn-excel" onclick="createMasterExcel()">📋 Create Master Excel</button>
                    <button class="btn btn-primary" onclick="selectExcelFile()">📁 Select Excel File</button>
                    <button class="btn btn-success" onclick="autoExportSetup()">🔄 Auto-Export Setup</button>
                    <button class="btn btn-warning" onclick="validateExcelFile()">✅ Validate File</button>
                </div>
                
                <div style="margin-top: 20px;">
                    <label style="display: block; margin-bottom: 8px; font-weight: 600;">Excel File Path or OneDrive URL:</label>
                    <input type="text" class="form-control" id="excelFilePath" placeholder="C:\Attendance\Master_Attendance.xlsx or OneDrive URL" style="margin-bottom: 10px;">
                    <div style="display: flex; gap: 10px;">
                        <button class="btn btn-primary" onclick="connectExcelFile()">🔗 Connect File</button>
                        <button class="btn btn-success" onclick="testExcelConnection()">🧪 Test Connection</button>
                    </div>
                </div>
            </div>

            <!-- Dashboard Stats -->
            <div class="dashboard">
                <div class="stat-card">
                    <div class="stat-number" id="totalWorkers">200</div>
                    <div class="stat-label">Total Workers</div>
                </div>
                <div class="stat-card">
                    <div class="stat-number" id="excelSyncs">0</div>
                    <div class="stat-label">Excel Syncs Today</div>
                </div>
                <div class="stat-card">
                    <div class="stat-number" id="presentToday">0</div>
                    <div class="stat-label">Present Today</div>
                </div>
                <div class="stat-card">
                    <div class="stat-number" id="pendingSync">0</div>
                    <div class="stat-label">Pending Sync</div>
                </div>
            </div>

            <!-- Mobile Supervisor Interface -->
            <div class="section">
                <div class="section-header">
                    <h2>📱 Supervisor Mobile Interface</h2>
                </div>
                <div class="section-content">
                    <div id="alert" class="alert"></div>
                    
                    <div style="background: #fff3cd; padding: 15px; border-radius: 8px; margin-bottom: 20px; border-left: 5px solid #ffc107;">
                        <strong>📋 Supervisor ID:</strong> 
                        <select id="supervisorId" style="margin-left: 10px; padding: 5px 10px; border-radius: 5px; border: 1px solid #ddd;">
                            <option value="SUP001">SUP001 - John Manager</option>
                            <option value="SUP002">SUP002 - Sarah Leader</option>
                            <option value="SUP003">SUP003 - Mike Chief</option>
                            <option value="SUP004">SUP004 - Lisa Head</option>
                        </select>
                        <button class="btn btn-small btn-primary" onclick="loginSupervisor()" style="margin-left: 10px;">🔐 Login</button>
                    </div>
                    
                    <div class="quick-actions">
                        <div class="worker-search">
                            <input type="text" id="workerSearch" class="form-control" placeholder="Search workers..." onkeyup="filterWorkers()">
                        </div>
                        <button class="btn btn-success btn-small" onclick="bulkAction('Present')">✓ All Present</button>
                        <button class="btn btn-danger btn-small" onclick="bulkAction('Absent')">✗ All Absent</button>
                        <button class="btn btn-warning btn-small" onclick="bulkAction('Late')">⏰ All Late</button>
                        <button class="btn btn-primary btn-small" onclick="syncToExcel()">📊 Sync to Excel</button>
                    </div>
                    
                    <div class="attendance-grid" id="workerGrid">
                        <!-- Worker cards will be populated here -->
                    </div>
                </div>
            </div>

            <!-- Excel Export Options -->
            <div class="section">
                <div class="section-header">
                    <h2>📊 Excel Export & Reports</h2>
                </div>
                <div class="section-content">
                    <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(250px, 1fr)); gap: 15px; margin-bottom: 25px;">
                        <div>
                            <label style="display: block; margin-bottom: 5px; font-weight: 600;">Report Date Range:</label>
                            <input type="date" class="form-control" id="startDate">
                        </div>
                        <div>
                            <label style="display: block; margin-bottom: 5px; font-weight: 600;">End Date:</label>
                            <input type="date" class="form-control" id="endDate">
                        </div>
                        <div>
                            <label style="display: block; margin-bottom: 5px; font-weight: 600;">Department Filter:</label>
                            <select class="form-control" id="departmentFilter">
                                <option value="">All Departments</option>
                                <option value="Production">Production</option>
                                <option value="Quality">Quality Control</option>
                                <option value="Packaging">Packaging</option>
                                <option value="Maintenance">Maintenance</option>
                            </select>
                        </div>
                        <div>
                            <label style="display: block; margin-bottom: 5px; font-weight: 600;">Supervisor Filter:</label>
                            <select class="form-control" id="supervisorFilter">
                                <option value="">All Supervisors</option>
                                <option value="SUP001">SUP001 - John</option>
                                <option value="SUP002">SUP002 - Sarah</option>
                                <option value="SUP003">SUP003 - Mike</option>
                                <option value="SUP004">SUP004 - Lisa</option>
                            </select>
                        </div>
                    </div>
                    
                    <div style="display: flex; gap: 15px; flex-wrap: wrap; margin-bottom: 20px;">
                        <button class="btn btn-excel" onclick="exportDailyReport()">📅 Daily Report</button>
                        <button class="btn btn-excel" onclick="exportWeeklyReport()">📆 Weekly Report</button>
                        <button class="btn btn-excel" onclick="exportMonthlyPayroll()">💰 Monthly Payroll</button>
                        <button class="btn btn-excel" onclick="exportMasterFile()">📋 Complete Master File</button>
                        <button class="btn btn-primary" onclick="scheduleAutoExport()">⏰ Schedule Auto-Export</button>
                    </div>
                    
                    <div style="background: #e8f5e8; padding: 15px; border-radius: 8px;">
                        <h4 style="color: #0e5a2b; margin-bottom: 10px;">📈 Excel Format Features:</h4>
                        <ul style="margin-left: 20px; color: #0e5a2b;">
                            <li>Conditional formatting for status colors</li>
                            <li>Automatic formulas for overtime calculations</li>
                            <li>Pivot tables for department-wise analysis</li>
                            <li>Charts for attendance trends</li>
                            <li>Data validation for consistent entries</li>
                        </ul>
                    </div>
                </div>
            </div>

            <!-- Live Data Table -->
            <div class="section">
                <div class="section-header">
                    <h2>📋 Today's Attendance (Live Excel Sync)</h2>
                </div>
                <div class="section-content">
                    <div style="margin-bottom: 20px; display: flex; gap: 15px; align-items: center; flex-wrap: wrap;">
                        <button class="btn btn-excel" onclick="refreshFromExcel()">🔄 Refresh from Excel</button>
                        <button class="btn btn-success" onclick="pushToExcel()">⬆️ Push to Excel</button>
                        <div style="padding: 8px 15px; background: #e3f2fd; border-radius: 20px; font-size: 14px;">
                            <strong>Last Excel Sync:</strong> <span id="lastSyncTime">Never</span>
                        </div>
                    </div>
                    
                    <div style="overflow-x: auto;">
                        <table class="data-table">
                            <thead>
                                <tr>
                                    <th>Date</th>
                                    <th>Worker ID</th>
                                    <th>Name</th>
                                    <th>Department</th>
                                    <th>Status</th>
                                    <th>In-Time</th>
                                    <th>Out-Time</th>
                                    <th>OT Hours</th>
                                    <th>Supervisor</th>
                                    <th>Excel Status</th>
                                </tr>
                            </thead>
                            <tbody id="attendanceTableBody">
                                <tr>
                                    <td colspan="10" style="text-align: center; padding: 30px; color: #666;">
                                        No attendance records yet. Start marking attendance above to see real-time Excel sync.
                                    </td>
                                </tr>
                            </tbody>
                        </table>
                    </div>
                </div>
            </div>
        </div>
    </div>

    <!-- Hidden file input for Excel file selection -->
    <input type="file" id="fileInput" accept=".xlsx,.xls" style="display: none;" onchange="handleFileSelection(event)">

    <script>
        // Global Variables
        let workers = [];
        let attendanceRecords = [];
        let currentSupervisor = 'SUP001';
        let excelFilePath = '';
        let isExcelConnected = false;
        let syncCounter = 0;

        // Initialize the application
        document.addEventListener('DOMContentLoaded', function() {
            initializeApp();
            generateWorkers();
            updateDisplay();
            setDefaultDates();
            startExcelSyncTimer();
        });

        function initializeApp() {
            // Load saved data
            workers = JSON.parse(localStorage.getItem('excelWorkers')) || [];
            attendanceRecords = JSON.parse(localStorage.getItem('excelAttendance')) || [];
            excelFilePath = localStorage.getItem('excelFilePath') || '';
            
            // Update file path display
            if (excelFilePath) {
                document.getElementById('currentFilePath').textContent = excelFilePath;
                document.getElementById('excelFilePath').value = excelFilePath;
            }
            
            console.log('Excel Attendance System Initialized');
        }

        function generateWorkers() {
            if (workers.length === 0) {
                const departments = ['Production', 'Quality Control', 'Packaging', 'Maintenance', 'Security'];
                const shifts = ['Morning (6AM-2PM)', 'Evening (2PM-10PM)', 'Night (10PM-6AM)'];
                
                for (let i = 1; i <= 200; i++) {
                    workers.push({
                        id: `W${String(i).padStart(3, '0')}`,
                        name: `Worker ${i}`,
                        department: departments[Math.floor(Math.random() * departments.length)],
                        shift: shifts[Math.floor(Math.random() * shifts.length)],
                        phone: `9${Math.floor(1000000000 + Math.random() * 9000000000)}`,
                        joinDate: '2024-01-01',
                        dailyRate: 500
                    });
                }
                
                localStorage.setItem('excelWorkers', JSON.stringify(workers));
            }
            
            populateWorkerGrid();
        }

        function populateWorkerGrid() {
            const grid = document.getElementById('workerGrid');
            const today = new Date().toISOString().split('T')[0];
            
            grid.innerHTML = '';
            
            // Show
