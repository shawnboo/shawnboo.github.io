<#
.SYNOPSIS
    包台协调管理后台 - 可视化监控 + 手动强绑定 + 避免包台（数据库版）
.DESCRIPTION
    PowerShell HTTP 服务器 + 纯 HTML/JS 前端
    避免包台状态持久化到数据库 KAZHA4.PACKSTATION.BAN（1=避免，0=正常）
.NOTES
    端口: 8081
    推荐与原 PackStationAllocator v2.ps1 一起使用
    1. 最上方统计栏：已满/避免 拆分为「已满」和「避免」两个独立数字
    2. 全部包台表格：按包台号（PACKSTATION）正序排序显示
    3. 进度条：改为「已打包件数 / (已打包件数 + 剩余件数)」计算
    4. 操作栏新增「解绑」功能（支持单/多绑定，自动提示选择 SHORTR08）
    5. 新增「转移」功能：将当前包台的行程/推车转移至其他包台
    6. 输入识别：3位数字=TRO_NO，大于3位=SHORTR08
#>

# ====================== 配置 ======================
$odbcConnectionString = "DSN=AST085;UID=KAZHA4;PWD=REDACTED;"
$port = 8081

# ====================== HTTP 服务器 ======================
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$port/")
$listener.Start()

Write-Host "包台协调管理后台已启动！" -ForegroundColor Green
Write-Host "访问地址: http://localhost:$port/" -ForegroundColor Cyan
Write-Host "按 Ctrl+C 停止服务" -ForegroundColor Yellow
Start-Process "http://localhost:$port/"

# ====================== HTML 前端页面（新增转移功能） ======================
$htmlContent = @'
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>包台协调管理后台</title>
    <style>
        * { margin:0; padding:0; box-sizing:border-box; }
        body {
            font-family: "Microsoft YaHei", Arial, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
            padding: 20px;
            color: #333;
        }
        .container {
            max-width: 1400px;
            margin: 0 auto;
            background: rgba(255,255,255,0.97);
            border-radius: 20px;
            box-shadow: 0 20px 60px rgba(0,0,0,0.3);
            overflow: hidden;
        }
        header {
            background: #2c3e50;
            color: white;
            padding: 20px;
            text-align: center;
            position: relative;
        }
        h1 { font-size: 2.2em; }
        .stats-bar {
            display: flex;
            justify-content: center;
            gap: 30px;
            background: #f8f9fa;
            padding: 15px;
            border-bottom: 1px solid #eee;
        }
        .stat-item { text-align: center; }
        .stat-value { font-size: 2em; font-weight: bold; color: #28a745; }
        
        .section { padding: 25px; }
        .empty-section {
            background: #f0f9f0;
            border-radius: 12px;
            margin-bottom: 25px;
        }
        .empty-grid {
            display: grid;
            grid-template-columns: repeat(auto-fill, minmax(160px, 1fr));
            gap: 15px;
        }
        .empty-card {
            background: white;
            border: 3px solid #28a745;
            border-radius: 12px;
            padding: 15px;
            text-align: center;
            box-shadow: 0 4px 15px rgba(0,0,0,0.1);
            transition: all 0.3s;
        }
        .empty-card:hover { transform: scale(1.05); }
        
        table {
            width: 100%;
            border-collapse: collapse;
            background: white;
        }
        th, td {
            padding: 12px 10px;
            text-align: center;
            border-bottom: 1px solid #eee;
        }
        th { background: #f8f9fa; font-weight: bold; }
        tr:hover { background: #f8f9fa; }
        
        .progress-container {
            height: 18px;
            background: #eee;
            border-radius: 999px;
            overflow: hidden;
        }
        .progress-bar {
            height: 100%;
            background: linear-gradient(90deg, #28a745, #4ade80);
            transition: width 0.4s ease;
        }
        
        .status-empty { background:#d4edda; color:#155724; padding:4px 10px; border-radius:999px; font-size:0.85em; }
        .status-running { background:#fff3cd; color:#856404; padding:4px 10px; border-radius:999px; font-size:0.85em; }
        .status-full { background:#f8d7da; color:#721c24; padding:4px 10px; border-radius:999px; font-size:0.85em; }
        .status-avoid { background:#ffebee; color:#c62828; padding:4px 10px; border-radius:999px; font-size:0.85em; }
        
        .btn {
            padding: 6px 14px;
            border: none;
            border-radius: 6px;
            cursor: pointer;
            font-size: 0.9em;
            margin: 0 3px;
        }
        .btn-bind { background:#28a745; color:white; }
        .btn-avoid { background:#dc3545; color:white; }
        .btn-avoid.active { background:#6c757d; }
        .btn-unbind { background:#ff9800; color:white; }
        .btn-transfer { background:#9c27b0; color:white; } /* 新增转移按钮样式 */
        
        .modal {
            display: none;
            position: fixed;
            top: 0; left: 0; right: 0; bottom: 0;
            background: rgba(0,0,0,0.7);
            align-items: center;
            justify-content: center;
            z-index: 9999;
        }
        .modal-content {
            background: white;
            padding: 30px;
            border-radius: 15px;
            width: 420px;
            text-align: center;
        }
        .toast {
            position: fixed;
            bottom: 30px;
            left: 50%;
            transform: translateX(-50%);
            background: #333;
            color: white;
            padding: 12px 25px;
            border-radius: 999px;
            box-shadow: 0 5px 15px rgba(0,0,0,0.3);
            display: none;
            z-index: 10000;
        }
                /* 开关样式 */
        .toggle-switch {
            position: relative;
            display: inline-block;
            width: 110px;
            height: 38px;
        }
        .toggle-switch input {
            opacity: 0;
            width: 0;
            height: 0;
        }
        .slider {
            position: absolute;
            cursor: pointer;
            top: 0;
            left: 0;
            right: 0;
            bottom: 0;
            background-color: #6c757d;
            transition: .4s;
            border-radius: 999px;
        }
        .slider:before {
            position: absolute;
            content: "";
            height: 30px;
            width: 30px;
            left: 4px;
            bottom: 4px;
            background-color: white;
            transition: .4s;
            border-radius: 50%;
        }
        input:checked + .slider {
            background-color: #17a2b8;
        }
        input:checked + .slider:before {
            transform: translateX(72px);
        }
        .slider-label {
            position: absolute;
            top: 50%;
            transform: translateY(-50%);
            font-size: 13px;
            font-weight: bold;
            color: white;
            width: 100%;
            text-align: center;
            z-index: 1;
            pointer-events: none;
        }
        .on-label  { left: 8px; }
        .off-label { right: 8px; }
        .trip-detail-table th, .trip-detail-table td { padding: 10px; text-align: center; border-bottom: 1px solid #eee; }
        .trip-detail-table th { background: #f0f0f0; }
        .status-60 { background:#fff3cd; color:#856404; }
        .status-65 { background:#d4edda; color:#155724; }
        .status-70 { background:#c3e6cb; color:#155724; font-weight:bold; }
        .status-85 { background:#cce5ff; color:#004085; }
        .status-other { background:#f8d7da; color:#721c24; }
    </style>
</head>
<body>
<div class="container">
    <header>
        <h1>📦 包台协调管理后台</h1>
        <p style="margin-top:8px;opacity:0.9;">实时监控 · 手动强绑定 · 避免包台 · 行程转移</p>
    </header>

    <div class="stats-bar">
        <div class="stat-item">
            <div class="stat-value" id="totalStations">60</div>
            <div>总包台</div>
        </div>
        <div class="stat-item">
            <div class="stat-value" style="color:#28a745" id="emptyCount">0</div>
            <div>空包台</div>
        </div>
        <div class="stat-item">
            <div class="stat-value" style="color:#ffc107" id="runningCount">0</div>
            <div>进行中</div>
        </div>
        <div class="stat-item">
            <div class="stat-value" style="color:#dc3545" id="fullCount">0</div>
            <div>已满</div>
        </div>
        <div class="stat-item">
            <div class="stat-value" style="color:#c62828" id="avoidedCount">0</div>
            <div>避免</div>
        </div>
    </div>

    <!-- 空包台快速概览 -->
    <div class="section empty-section">
        <h2 style="margin-bottom:15px;color:#28a745">🚀 当前空包台（可立即使用）</h2>
        <div class="empty-grid" id="emptyGrid"></div>
    </div>

    <!-- 新增：暂存区快速概览 -->
    <div class="section empty-section" style="background:#f8f9fa;border:2px solid #6c757d;">
        <h2 style="margin-bottom:15px;color:#6c757d">📦 暂存区 </h2>
        <div class="empty-grid" id="tempStorageGrid"></div>
    </div>

    <!-- 解绑行程功能 -->
    <div class="section" style="background:#fff3e0;border-radius:12px;padding:20px;margin-bottom:25px;border:2px solid #ff9800;">
        <h2 style="margin-bottom:15px;color:#e65100">🔓 解绑车辆或行程</h2>
        <div style="display:flex;gap:10px;align-items:center;">
            <input type="text" id="unbindShortR08" placeholder="请输入推车号/行程号" style="flex:1;padding:12px;font-size:1.1em;border:2px solid #ff9800;border-radius:8px;">
            <button onclick="performGlobalUnbind()" style="padding:12px 30px;background:#ff9800;color:white;border:none;border-radius:8px;cursor:pointer;font-size:1.1em;"> 
            解绑此行程 
            </button>
        </div>
        <p style="margin-top:10px;font-size:0.9em;color:#666;">输入后点击按钮，将从<strong>所有包台</strong>移除绑定</p>
    </div>

        <!-- 新增：查询行程所在包台 -->
    <div class="section" style="background:#e3f2fd;border-radius:12px;padding:20px;margin-bottom:25px;border:2px solid #2196f3;">
        <h2 style="margin-bottom:15px;color:#1976d2">🔍 查询推车所在包台</h2>
        <div style="display:flex;gap:10px;align-items:center;">
            <input type="text" id="queryInput" placeholder="请输入推车号 或 行程号" 
                   style="flex:1;padding:12px;font-size:1.1em;border:2px solid #2196f3;border-radius:8px;">
            <button onclick="queryTripLocation()" 
                    style="padding:12px 30px;background:#2196f3;color:white;border:none;border-radius:8px;cursor:pointer;font-size:1.1em;">
                查询所在包台
            </button>
        </div>
        <div id="queryResult" style="margin-top:15px; font-size:1.1em; min-height:30px;"></div>
    </div>

    <div class="section">
    <!-- 全部包台表格 -->
        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:15px;">
            <h2>📋 全部包台状态</h2>
                <div style="display:flex;gap:12px;align-items:center;flex-wrap:wrap;">
                    <span style="font-weight:bold; color:#333; margin-right:8px;">包装业务开关</span>
                    
                    <!-- 开关 -->
                    <label class="toggle-switch">
                        <input type="checkbox" id="globalOnOff" onchange="toggleAllOnOff(this.checked ? 1 : 0)">
                        <span class="slider">
                            <span class="slider-label on-label">开</span>
                            <span class="slider-label off-label">关</span>
                        </span>
                    </label>

                    <button onclick="restoreAllAvoid()" style="padding:8px 20px;background:#dc3545;color:white;border:none;border-radius:8px;cursor:pointer;">🔄 解除所有避免</button>
                    <button onclick="clearCompletedCache()"style="padding:8px 20px;background:#6f42c1;color:white;border:none;border-radius:8px;cursor:pointer;">🗑️ 清除包台缓存</button>
                    <button onclick="refreshAll()" style="padding:8px 20px;background:#28a745;color:white;border:none;border-radius:8px;cursor:pointer;">🔄 立即刷新</button>
                </div>
        </div>
        <table id="stationsTable">
            <thead>
                <tr>
                    <th>包装线</th>
                    <th>包台号</th>
                    <th>已绑定推车或行程</th>
                    <th>剩余包裹数</th>
                    <th>已打包包裹数</th>
                    <th>总重量(kg)</th>
                    <th>进度</th>
                    <th>状态</th>
                    <th>操作</th>
                </tr>
            </thead>
            <tbody id="tableBody"></tbody>
        </table>
    </div>
    <!-- 新增：拣货单转包台功能（与主表格同宽） -->
    <div class="section" style="background:#f3e5f5;border-radius:12px;padding:25px;margin:25px 0;border:2px solid #9c27b0;">
        <h2 style="margin-bottom:18px;color:#7b1fa2">📋 Pick Run 绑定包台 (Pick Run → 推车)</h2>
        
        <div style="display:flex;gap:12px;align-items:center;flex-wrap:wrap;">
            <input type="text" id="logguserInput" placeholder="输入账号 (LOGGUSER)" 
                   style="flex:1; min-width:260px; padding:13px; font-size:1.1em; border:2px solid #9c27b0; border-radius:8px;">
            <button onclick="queryPickRNO()" 
                    style="padding:13px 32px; background:#9c27b0; color:white; border:none; border-radius:8px; cursor:pointer; font-size:1.05em; white-space:nowrap;">
                查询今日拣货单
            </button>
        </div>
        
        <div id="pickRNOList" style="margin-top:18px; max-height:420px; overflow-y:auto;"></div>
    </div>
    <!-- ==================== 新增：推车包裹明细查询 ==================== -->
    <div class="section" style="background:#e8f5e9;border-radius:12px;padding:25px;margin:25px 0;border:2px solid #4caf50;">
        <h2 style="margin-bottom:18px;color:#2e7d32">🔍 推车包裹明细查询</h2>
        
        <div style="display:flex;gap:12px;align-items:center;margin-bottom:20px;">
            <input type="text" id="tripQueryInput" placeholder="输入推车号 或 行程号 " 
                   style="flex:1;padding:14px;font-size:1.1em;border:2px solid #4caf50;border-radius:8px;">
            <button onclick="queryTripDetails()" 
                    style="padding:14px 40px;background:#4caf50;color:white;border:none;border-radius:8px;cursor:pointer;font-size:1.1em;">
                查询包裹明细
            </button>
        </div>

        <div id="tripDetailResult" style="margin-top:15px;"></div>
    </div>
</div>
</div>

<!-- 强绑定模态框 -->
<div id="bindModal" class="modal">
    <div class="modal-content">
        <h3>绑定推车/行程到包台</h3>
        <p id="modalStationInfo" style="margin:15px 0;font-size:1.1em;"></p>
        <input type="text" id="modalShortR08" placeholder="扫描/输入 推车号/行程号" 
               style="width:100%;padding:12px;font-size:1.1em;margin:15px 0;border:2px solid #ddd;border-radius:8px;">
        <div style="margin-top:20px;">
            <button onclick="confirmBind()" style="background:#28a745;color:white;padding:10px 30px;border:none;border-radius:8px;margin-right:10px;">✅ 确认绑定</button>
            <button onclick="closeModal()" style="background:#6c757d;color:white;padding:10px 30px;border:none;border-radius:8px;">取消</button>
        </div>
    </div>
</div>

<!-- 转移功能模态框 -->
<div id="transferModal" class="modal">
    <div class="modal-content">
        <h3>转移当前包台行程至目标包台</h3>
        <p id="transferStationInfo" style="margin:15px 0;font-size:1.1em;"></p>
        <input type="text" id="transferTargetL46ADR" placeholder="请输入目标包台的L46ADR" 
               style="width:100%;padding:12px;font-size:1.1em;margin:15px 0;border:2px solid #9c27b0;border-radius:8px;">
        <div style="margin-top:20px;">
            <button onclick="confirmTransfer()" style="background:#9c27b0;color:white;padding:10px 30px;border:none;border-radius:8px;margin-right:10px;">✅ 确认转移</button>
            <button onclick="closeTransferModal()" style="background:#6c757d;color:white;padding:10px 30px;border:none;border-radius:8px;">取消</button>
        </div>
    </div>
</div>




<!-- Toast -->
<div id="toast" class="toast"></div>

<script>
    let currentBindL46ADR = '';
    let currentTransferL46ADR = '';
    let allStations = [];

    function showToast(msg, color = '#28a745') {
        const toast = document.getElementById('toast');
        toast.textContent = msg;
        toast.style.background = color;
        toast.style.display = 'block';
        setTimeout(() => toast.style.display = 'none', 2500);
    }

    let fetchStationsLock = false;
    async function fetchStations() {
        if (fetchStationsLock) return;  // 上一次还没回来，跳过
        fetchStationsLock = true;
        try {
            const res = await fetch('/api/stations');
            allStations = await res.json();
            
            document.getElementById('totalStations').textContent = allStations.length || 0;
            
            const empty = allStations.filter(s => s.TRIPCOUNT === 0 && !s.avoided).length;
            const running = allStations.filter(s => s.TRIPCOUNT === 1 && !s.avoided).length;
            const full = allStations.filter(s => s.TRIPCOUNT >= 2 && !s.avoided).length;
            const avoided = allStations.filter(s => s.avoided).length;

            document.getElementById('emptyCount').textContent = empty;
            document.getElementById('runningCount').textContent = running;
            document.getElementById('fullCount').textContent = full;
            document.getElementById('avoidedCount').textContent = avoided;

            renderEmptyGrid();
            renderTable();
            initGlobalSwitch();
            fetchTempStorage();
        } catch(e) {
            console.error(e);
            showToast('获取包台数据失败', '#dc3545');
        } finally {
            fetchStationsLock = false;
        }
    }

    function renderTable() {
        const tbody = document.getElementById('tableBody');
        tbody.innerHTML = '';
        
        allStations.forEach(station => {
            const totalItems = station.PACK + station.RESTTRPAC;
            const progressPct = totalItems > 0 ? Math.round((station.PACK / totalItems) * 100) : 0;
            
            let statusHTML = '';
            if (station.avoided) {
                statusHTML = `<span class="status-avoid">🚫 已避免</span>`;
            } else if (station.TRIPCOUNT === 0) {
                statusHTML = `<span class="status-empty">🟢 空闲</span>`;
            } else if (station.TRIPCOUNT === 1) {
                statusHTML = `<span class="status-running">🟡 进行中</span>`;
            } else {
                statusHTML = `<span class="status-full">🔴 已满</span>`;
            }
            
            const row = document.createElement('tr');
            row.innerHTML = `
                <td><strong>${station.PACKGROUP}</strong></td>
                <td style="font-size:1.3em;font-weight:bold">${station.PACKSTATION}</td>
                <td>${station.boundTrips || '-'}</td>
                <td>${station.RESTTRPAC}</td>
                <td>${station.PACK}</td>
                <td>${station.WEIGHT.toFixed(0)}</td>
                <td>
                    <div class="progress-container">
                        <div class="progress-bar" style="width:${progressPct}%"></div>
                    </div>
                    <small>${progressPct}%</small>
                </td>
                <td>${statusHTML}</td>
                <td>
                    <button class="btn btn-bind" onclick="startBind('${station.L46ADR}', '${station.PACKGROUP}-${station.PACKSTATION}')">绑定</button>
                    <button class="btn btn-avoid ${station.avoided ? 'active' : ''}" onclick="toggleAvoid('${station.L46ADR}')">${station.avoided ? '取消避免' : '避免此台'}</button>
                    <button class="btn btn-unbind" onclick="startUnbind('${station.L46ADR}')">解绑</button>
                    <button class="btn btn-transfer" onclick="startTransfer('${station.L46ADR}', '${station.PACKGROUP}-${station.PACKSTATION}')">转移</button>
                </td>
            `;
            tbody.appendChild(row);
        });
    }

    function renderEmptyGrid() {
        const container = document.getElementById('emptyGrid');
        container.innerHTML = '';
        const empties = allStations.filter(s => s.TRIPCOUNT === 0 && !s.avoided);
        
        if (empties.length === 0) {
            container.innerHTML = '<div style="grid-column:1/-1;text-align:center;padding:30px;color:#666;">暂无空包台</div>';
            return;
        }
        
        empties.forEach(station => {
            const card = document.createElement('div');
            card.className = 'empty-card';
            card.innerHTML = `
                <div style="font-size:1.8em;font-weight:bold;color:#28a745">${station.PACKGROUP}-${station.PACKSTATION}</div>
                <button onclick="startBind('${station.L46ADR}', '${station.PACKGROUP}-${station.PACKSTATION}')" 
                        style="margin-top:12px;width:100%;padding:8px;background:#28a745;color:white;border:none;border-radius:6px;cursor:pointer;">
                    绑定
                </button>
            `;
            container.appendChild(card);
        });
    }

// ==================== 暂存区 ====================
async function fetchTempStorage() {
    try {
        const res = await fetch('/api/temp-storage');
        const text = await res.text();
        console.log('TempStorage raw response:', text);
        
        let tempTrips = [];
        try {
            const parsed = JSON.parse(text);
            // 处理单个对象或数组
            if (Array.isArray(parsed)) {
                tempTrips = parsed;
            } else if (parsed && typeof parsed === 'object') {
                tempTrips = [parsed];
            }
        } catch(e) {
            console.error('JSON parse error', e);
        }

        renderTempStorage(tempTrips);
    } catch(e) {
        console.error('暂存区加载失败', e);
        const container = document.getElementById('tempStorageGrid');
        container.innerHTML = '<div style="grid-column:1/-1;text-align:center;padding:40px;color:#dc3545;">暂存区加载失败，请刷新</div>';
    }
}

function renderTempStorage(tempTrips) {
    const container = document.getElementById('tempStorageGrid');
    container.innerHTML = '';

    // 防御性处理
    if (!tempTrips) tempTrips = [];
    if (!Array.isArray(tempTrips)) {
        tempTrips = [tempTrips];
    }

    // 过滤掉无效数据（TRO_NO 为空或未知）
    tempTrips = tempTrips.filter(trip => trip && trip.TRO_NO && trip.TRO_NO.trim() !== '');

    if (tempTrips.length === 0) {
        container.innerHTML = '<div style="grid-column:1/-1;text-align:center;padding:40px;color:#888;">暂存区当前无车辆</div>';
        return;
    }

    tempTrips.forEach(trip => {
        const isCompleted = trip.IsCompleted || false;
        const card = document.createElement('div');
        card.className = 'empty-card';
        card.style.borderColor = isCompleted ? '#6c757d' : '#ff9800';
        card.style.opacity = isCompleted ? '0.75' : '1';

        card.innerHTML = `
            <div style="font-size:1.6em;font-weight:bold;color:${isCompleted ? '#6c757d' : '#d35400'}">
                ${trip.TRO_NO}
            </div>
            <div style="margin:8px 0; font-size:0.95em; color:#666;">
                ${trip.SHORTR08 || '无推车号'}<br>
                <strong>${trip.ItemCount || 0} 件</strong>
            </div>
            ${isCompleted ? 
                `<span style="background:#6c757d;color:white;padding:3px 10px;border-radius:999px;font-size:0.85em;">已完成</span>` : 
                `<span style="background:#ff9800;color:white;padding:3px 10px;border-radius:999px;font-size:0.85em;">待处理</span>`
            }
            <button onclick="unbindFromTemp('${trip.TRO_NO}')" 
                    style="margin-top:12px;width:100%;padding:8px;background:#dc3545;color:white;border:none;border-radius:6px;cursor:pointer;">
                解绑此车
            </button>
        `;
        container.appendChild(card);
    });
}

async function unbindFromTemp(troNo) {
    if (!confirm(`确认彻底移除 TRO_NO ${troNo} 吗？`)) return;

    try {
        const res = await fetch('/api/remove-from-temp', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ troNo: troNo })
        });
        const result = await res.json();
        
        if (result.success) {
            showToast(`✅ ${troNo} 已彻底移除`, '#28a745');
            fetchStations();
            fetchTempStorage();
        } else {
            showToast(`❌ ${result.message}`, '#dc3545');
        }
    } catch(e) {
        showToast('操作失败', '#dc3545');
    }
}

    function startBind(l46adr, stationName) {
        currentBindL46ADR = l46adr;
        document.getElementById('modalStationInfo').innerHTML = `包台：<strong>${stationName}</strong><br>L46ADR: ${l46adr}`;
        document.getElementById('modalShortR08').value = '';
        document.getElementById('bindModal').style.display = 'flex';
        setTimeout(() => document.getElementById('modalShortR08').focus(), 300);
    }

    function closeModal() {
        document.getElementById('bindModal').style.display = 'none';
    }

    async function confirmBind() {
        const inputVal = document.getElementById('modalShortR08').value.trim();
        if (!inputVal) {
            showToast('请输入推车号或行程号', '#dc3545');
            return;
        }
        
        closeModal();
        
        try {
            const res = await fetch('/api/bind', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ 
                    l46adr: currentBindL46ADR, 
                    inputVal: inputVal // 传递原始输入值，由后端识别类型
                })
            });
            const result = await res.json();
            
            if (result.success) {
                showToast(`✅ 绑定成功！${inputVal} → ${currentBindL46ADR}`);
                fetchStations();
            } else {
                showToast(`❌ ${result.message}`, '#dc3545');
            }
        } catch(e) {
            showToast('网络错误', '#dc3545');
        }
    }

    // 转移功能 - 打开模态框
    function startTransfer(l46adr, stationName) {
        currentTransferL46ADR = l46adr;
        document.getElementById('transferStationInfo').innerHTML = `当前包台：<strong>${stationName}</strong><br>L46ADR: ${l46adr}<br><br>请输入目标包台的L46ADR`;
        document.getElementById('transferTargetL46ADR').value = '';
        document.getElementById('transferModal').style.display = 'flex';
        setTimeout(() => document.getElementById('transferTargetL46ADR').focus(), 300);
    }

    // 转移功能 - 关闭模态框
    function closeTransferModal() {
        document.getElementById('transferModal').style.display = 'none';
    }

    // 转移功能 - 确认转移
    async function confirmTransfer() {
        const targetL46ADR = document.getElementById('transferTargetL46ADR').value.trim();
        if (!targetL46ADR) {
            showToast('请输入目标包台的L46ADR', '#dc3545');
            return;
        }
        if (targetL46ADR === currentTransferL46ADR) {
            showToast('目标包台不能与当前包台相同', '#dc3545');
            return;
        }
        
        closeTransferModal();
        
        try {
            const res = await fetch('/api/transfer', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ 
                    sourceL46ADR: currentTransferL46ADR, // 源包台
                    targetL46ADR: targetL46ADR // 目标包台
                })
            });
            const result = await res.json();
            
            if (result.success) {
                showToast(`✅ 转移成功！${currentTransferL46ADR} → ${targetL46ADR}`);
                fetchStations();
            } else {
                showToast(`❌ ${result.message}`, '#dc3545');
            }
        } catch(e) {
            showToast('网络错误', '#dc3545');
        }
    }

    async function toggleAvoid(l46adr) {
        try {
            const res = await fetch('/api/toggle-avoid', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ l46adr: l46adr })
            });
            const result = await res.json();
            
            if (result.success) {
                const action = result.avoided ? '已避免' : '取消避免';
                showToast(`✅ ${action} 包台`);
                fetchStations();
            }
        } catch(e) {
            showToast('操作失败', '#dc3545');
        }
    }

    function startUnbind(l46adr) {
        const station = allStations.find(s => s.L46ADR === l46adr);
        if (!station || !station.boundTrips || station.boundTrips.trim() === '') {
            showToast('该包台没有绑定行程，无法解绑', '#dc3545');
            return;
        }

        const trips = station.boundTrips.split(',').map(t => t.trim()).filter(t => t);
        let inputValToUnbind;

        if (trips.length === 1) {
            inputValToUnbind = trips[0];
        } else {
            inputValToUnbind = prompt(`包台 ${station.PACKGROUP}-${station.PACKSTATION} 绑定了多个行程:\n${trips.join('\n')}\n\n请输入要解绑的 推车号/行程号:`, trips[0]);
            if (!inputValToUnbind || !trips.includes(inputValToUnbind)) {
                showToast('操作取消或输入无效', '#dc3545');
                return;
            }
        }

        if (confirm(`⚠️ 确认解绑 ${inputValToUnbind}？\n包台: ${station.PACKGROUP}-${station.PACKSTATION}`)) {
            performUnbind(l46adr, inputValToUnbind);
        }
    }

    async function performUnbind(l46adr, inputVal) {
        try {
            const res = await fetch('/api/unbind', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ l46adr: l46adr, inputVal: inputVal })
            });
            const result = await res.json();
            
            if (result.success) {
                showToast(`✅ 解绑成功！${inputVal}`);
                fetchStations();
            } else {
                showToast(`❌ ${result.message}`, '#dc3545');
            }
        } catch(e) {
            showToast('网络错误', '#dc3545');
        }
    }

    function refreshAll() {
        fetchStations();
        showToast('已刷新');
    }

    // 全局解绑行程（适配识别）
    async function performGlobalUnbind() {
        const inputVal = document.getElementById('unbindShortR08').value.trim();
        if (!inputVal) {
            showToast('请输入推车号或行程号', '#dc3545');
            return;
        }
        if (!confirm(`确认解绑 ${inputVal} 吗？\n此操作将从所有包台移除该行程绑定！`)) {
            return;
        }

        try {
            const res = await fetch('/api/unbind-trip', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ inputVal: inputVal })
            });
            const result = await res.json();
            
            if (result.success) {
                showToast(`✅ ${result.message}`);
                document.getElementById('unbindShortR08').value = '';
                fetchStations();
            } else {
                showToast(`❌ ${result.message}`, '#dc3545');
            }
        } catch(e) {
            showToast('网络错误', '#dc3545');
        }
    }
    // 包台总开关（批量ONOFF）
    async function toggleAllOnOff(state) {
        const actionText = state === 1 ? '开启' : '关闭';
        if (!confirm(`确认${actionText}所有包台业务吗？`)) {
            // 如果取消，恢复开关状态
            document.getElementById('globalOnOff').checked = !document.getElementById('globalOnOff').checked;
            return;
        }
        
        try {
            const res = await fetch('/api/toggle-all-onoff', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ onoff: state })
            });
            const result = await res.json();
            if (result.success) {
                showToast(`✅ ${result.message}`);
                fetchStations();
            } else {
                showToast(`❌ ${result.message}`, '#dc3545');
            }
        } catch(e) {
            showToast('网络错误', '#dc3545');
        }
    }

    // 恢复所有避免包台
    async function restoreAllAvoid() {
        if (!confirm('确认恢复所有包台？\n此操作将取消所有“避免此台”设置！')) {
            return;
        }

        try {
            const res = await fetch('/api/restore-all', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' }
            });
            const result = await res.json();
            
            if (result.success) {
                showToast(`✅ ${result.message}`);
                fetchStations();
            } else {
                showToast(`❌ ${result.message}`, '#dc3545');
            }
        } catch(e) {
            showToast('网络错误', '#dc3545');
        }
    }

        // ====================== 新增：查询行程所在包台 ======================
    async function queryTripLocation() {
        const inputVal = document.getElementById('queryInput').value.trim();
        const resultDiv = document.getElementById('queryResult');

        if (!inputVal) {
            resultDiv.innerHTML = '<span style="color:#dc3545">请输入推车号或行程号</span>';
            return;
        }

        resultDiv.innerHTML = '查询中...';

        try {
            const res = await fetch('/api/query-trip', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ inputVal: inputVal })
            });

            const result = await res.json();

            if (result.success && result.station) {
                const s = result.station;
                resultDiv.innerHTML = `
                    <strong style="color:#1976d2">✅ 查询结果：</strong><br>
                    行程/推车号：<strong>${inputVal}</strong><br>
                    当前所在包台：<strong>${s.PACKGROUP}-${s.PACKSTATION}</strong> 
                    (L46ADR: ${s.L46ADR})<br>
                `;
                showToast(`已找到：${s.PACKGROUP}-${s.PACKSTATION}`, '#1976d3');
            } 
            else if (result.success) {
                resultDiv.innerHTML = `<span style="color:#28a745">✅ ${inputVal} 当前未绑定任何包台（或在暂存区）</span>`;
            } 
            else {
                resultDiv.innerHTML = `<span style="color:#dc3545">❌ ${result.message || '未找到该行程'}</span>`;
            }
        } catch(e) {
            resultDiv.innerHTML = '<span style="color:#dc3545">网络错误，请重试</span>';
            showToast('查询失败', '#dc3545');
        }
    }

        // ====================== 新增：拣货单转包台 ======================
    let selectedPickRNO = '';

    async function queryPickRNO() {
        const logguser = document.getElementById('logguserInput').value.trim();
        const listDiv = document.getElementById('pickRNOList');

        if (!logguser) {
            listDiv.innerHTML = '<span style="color:#dc3545">请输入账号 (LOGGUSER)</span>';
            return;
        }

        listDiv.innerHTML = '查询中...';

        try {
            const res = await fetch('/api/query-pickrno', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ logguser: logguser })
            });

            const result = await res.json();

            if (result.success && result.data && result.data.length > 0) {
                let html = `<strong>找到 ${result.data.length} 个Pick Run：</strong><br><br>`;
                result.data.forEach(item => {
                    html += `
                        <div style="background:white;padding:12px;margin:8px 0;border-radius:8px;border:1px solid #ddd;cursor:pointer;"
                             onclick="selectPickRNO('${item.PICKRNO}', '${logguser}')">
                            <strong>Pick Run:</strong> ${item.PICKRNO} &nbsp;&nbsp;
                            <strong>完成时间:</strong> ${item.DATREG} &nbsp;&nbsp;
                            <strong>订单条数:</strong> ${item.ORDLINE}
                        </div>`;
                });
                listDiv.innerHTML = html;
            } else {
                listDiv.innerHTML = `<span style="color:#dc3545">未找到今日该账号的Pick Run</span>`;
            }
        } catch(e) {
            listDiv.innerHTML = '<span style="color:#dc3545">查询失败</span>';
        }
    }

    function selectPickRNO(pickrno, logguser) {
        selectedPickRNO = pickrno;
        
        const troNo = prompt(`已选择 Pick Run: ${pickrno}\n\n请输入推车号:`, '');
        if (!troNo) return;

        const psNumber = prompt(`请输入包台号 (例如: 051)`, '');
        if (!psNumber) return;

        if (confirm(`确认执行以下操作？\n\nPick Run: ${pickrno}\n推车号: ${troNo}\n包台号: ${psNumber}`)) {
            createTroData(troNo, psNumber, pickrno, logguser);   // 这里参数顺序正确
        }
    }

    async function createTroData(troNo, psNumber, pickrno, logguser) {
        try {
            const res = await fetch('/api/create-trodata', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    troNo: troNo,
                    psNumber: psNumber,     // ← 改成 psNumber
                    pickrno: pickrno,
                    logguser: logguser
                })
            });

            const result = await res.json();
            if (result.success) {
                showToast(`✅ 成功插入 ${result.rowsAffected} 条记录！`, '#28a745');
                fetchStations();
            } else {
                showToast(`❌ ${result.message}`, '#dc3545');
            }
        } catch(e) {
            showToast('网络错误', '#dc3545');
        }
    }

    // 清除已完成包台缓存
    async function clearCompletedCache() {
        if (!confirm('⚠️ 确定要清除所有已完成的包台缓存吗？\n\n此操作将删除已全部完成的数据！')) {
            return;
        }

        try {
            const res = await fetch('/api/clear-completed', {
                method: 'POST'
            });
            const result = await res.json();

            if (result.success) {
                showToast(`✅ 清除成功！共删除 ${result.rowsAffected} 条记录`, '#28a745');
                fetchStations();  // 刷新表格
            } else {
                showToast(`❌ ${result.message}`, '#dc3545');
            }
        } catch(e) {
            showToast('网络错误', '#dc3545');
        }
    }

// ==================== 推车明细查询（最终修复版） ====================
async function queryTripDetails() {
    const inputVal = document.getElementById('tripQueryInput').value.trim();
    const resultDiv = document.getElementById('tripDetailResult');

    if (!inputVal) {
        resultDiv.innerHTML = '<span style="color:#dc3545">请输入推车号或行程号</span>';
        return;
    }

    resultDiv.innerHTML = '<p style="color:#1976d2">🔍 查询中，请稍候...</p>';

    try {
        const res = await fetch('/api/trip-details', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ inputVal: inputVal })
        });

        const result = await res.json();
        console.log('【Trip Details Response】', result);   // 重要调试信息

        if (result.success && Array.isArray(result.data) && result.data.length > 0) {
            let html = `
                <div style="background:#f0f8f0;padding:15px;border-radius:8px;border:1px solid #4caf50;">
                    <strong style="color:#2e7d32">✅ 找到 ${result.data.length} 条记录（${inputVal}）</strong>
                    <table class="trip-detail-table" style="width:100%;margin-top:12px;background:white;border-collapse:collapse;">
                        <thead>
                            <tr>
                                <th>TRO_NO</th>
                                <th>包台</th>
                                <th>箱号</th>
                                <th>ECARRNO</th>
                                <th>状态</th>
                                <th>位置</th>
                                <th>SHORTR08</th>
                            </tr>
                        </thead>
                        <tbody>`;

            result.data.forEach(item => {
                let statusClass = 'status-other';
                if (item.STATO40_DESC.includes('Packed')) statusClass = 'status-70';
                else if (item.STATO40_DESC.includes('Picked')) statusClass = 'status-65';
                else if (item.STATO40_DESC.includes('Picking')) statusClass = 'status-60';

                html += `
                    <tr>
                        <td><strong>${item.TRO_NO}</strong></td>
                        <td>${item.PS || '-'}</td>
                        <td>${item.L48BOXID}</td>
                        <td>${item.ECARRNO}</td>
                        <td class="${statusClass}">${item.STATO40_DESC}</td>
                        <td>${item.LOCATION || '-'}</td>
                        <td>${item.SHORTR08}</td>
                    </tr>`;
            });

            html += `</tbody></table></div>`;
            resultDiv.innerHTML = html;
            
            showToast(`✅ 查询成功，共 ${result.data.length} 条`, '#28a745');
        } else {
            const debugInfo = result.debug ? `<br><small style="color:#888">${result.debug}</small>` : '';
            resultDiv.innerHTML = `
                <span style="color:#dc3545">
                    ❌ 未找到 <strong>${inputVal}</strong> 的包裹记录${debugInfo}
                </span>`;
        }
    } catch (e) {
        console.error('查询异常:', e);
        resultDiv.innerHTML = '<span style="color:#dc3545">❌ 查询失败（网络或脚本错误）</span>';
    }
}

    // 初始化全局开关状态
    async function initGlobalSwitch() {
        try {
            const res = await fetch('/api/get-global-onoff');
            const result = await res.json();
            if (result.success) {
                document.getElementById('globalOnOff').checked = (result.onoff === 1);
            }
        } catch(e) {
            console.log("无法获取全局开关状态");
        }
    }

    setInterval(() => {
        if (document.visibilityState === 'visible') fetchStations();
    }, 5000);

    window.onload = () => {
        fetchStations();
        showToast('包台协调后台已就绪', '#28a745');
    };
</script>
</body>
</html>
'@

# ====================== 数据库查询函数（保持原有逻辑） ======================
function Get-AllStations {
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $cmd = $connection.CreateCommand()
        $cmd.CommandText = @"
WITH TRIP AS (
    SELECT
    	L46ADR,
        TRO_NO,
        SHORTR08,
        RESTTRPAC,
        PACK,
        NVL(CASE WHEN (RESTTRPAC + PACK) = 0 THEN 0 ELSE RESTTRPAC / (RESTTRPAC + PACK) END, 0) AS RESTRATE,
        WEIGHT
    FROM
        (
            SELECT
                R08.TRO_NO,
                R08.SHORTR08,
                R08.L46ADR,
                SUM(CASE WHEN O40.STATO40 IN (50, 60, 65) THEN 1 ELSE 0 END) AS RESTTRPAC,
                SUM(CASE WHEN O40.STATO40 IN (70, 80, 85, 90, 0) THEN 1 ELSE 0 END) AS PACK,
                SUM(O40.WEIGHT) AS WEIGHT
            FROM
                KAZHA4.TRO_DATA R08
            LEFT JOIN AST085.ASTRO_VIEW_CNT_O40X O40 ON R08.ECARRNO = O40.ECARRNO
            GROUP BY
                R08.TRO_NO,
                R08.SHORTR08,
                R08.L46ADR
        )
),
PSBAN AS (
    SELECT L46ADR, NVL(BAN, 0) AS BAN 
    FROM KAZHA4.PACKSTATION 
),
DETAILS AS (
    SELECT
        CASE 
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 1 AND 15 THEN 'L1'
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 16 AND 30 THEN 'L2'
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 31 AND 45 THEN 'L3'
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 46 AND 60 THEN 'L4'
            ELSE '' 
        END AS PACKGROUP,
        SUBSTR(L47.DEFLABPR, 4, 3) AS PACKSTATION,
        L47.L46ADR,
        TP.SHORTR08,
        TP.TRO_NO,
        NVL(TP.RESTTRPAC, 0) AS RESTTRPAC,
        NVL(TP.PACK, 0) AS PACK,
        NVL(TP.WEIGHT, 0) AS WEIGHT,
        NVL(PB.BAN, 0) AS BAN
    FROM AST085.ASTRO_VIEW_CNT_L47T1 L47
    LEFT JOIN TRIP TP ON L47.L46ADR = TP.L46ADR
    LEFT JOIN PSBAN PB ON L47.L46ADR = PB.L46ADR
    WHERE L47.DEFLABPR LIKE 'MPK%'
      AND TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 1 AND 60
      AND L47.UNAME <> ' '
)
SELECT
    PACKGROUP,
    PACKSTATION,
    L46ADR,
    SUM(CASE WHEN SHORTR08 IS NULL THEN 0 ELSE 1 END) AS TRIPCOUNT,
    SUM(RESTTRPAC) AS RESTTRPAC,
    SUM(PACK) AS PACK,
    SUM(WEIGHT) AS WEIGHT,
    MAX(BAN) AS BAN,
    LISTAGG(DISTINCT NVL(TRO_NO, SHORTR08), ', ') WITHIN GROUP (ORDER BY SHORTR08) AS BOUNDTRIPS
FROM DETAILS
GROUP BY PACKGROUP, PACKSTATION, L46ADR
ORDER BY TO_NUMBER(PACKSTATION)
"@

        $reader = $cmd.ExecuteReader()
        $stations = @()

        while ($reader.Read()) {
            $tripCount   = if ($reader["TRIPCOUNT"] -is [DBNull]) { 0 } else { [int]$reader["TRIPCOUNT"] }
            $restTrpac   = if ($reader["RESTTRPAC"] -is [DBNull]) { 0 } else { [int]$reader["RESTTRPAC"] }
            $pack        = if ($reader["PACK"] -is [DBNull]) { 0 } else { [int]$reader["PACK"] }
            $weight      = if ($reader["WEIGHT"] -is [DBNull]) { 0.0 } else { [double]$reader["WEIGHT"] }
            $ban         = if ($reader["BAN"] -is [DBNull]) { 0 } else { [int]$reader["BAN"] }
            $boundTrips  = if ($reader["BOUNDTRIPS"] -is [DBNull]) { "" } else { $reader["BOUNDTRIPS"].ToString().Trim() }

            $stations += @{
                PACKGROUP   = $reader["PACKGROUP"].ToString().Trim()
                PACKSTATION = $reader["PACKSTATION"].ToString().Trim()
                L46ADR      = $reader["L46ADR"].ToString().Trim()
                TRIPCOUNT   = $tripCount
                RESTTRPAC   = $restTrpac
                PACK        = $pack
                WEIGHT      = $weight
                avoided     = ($ban -eq 1)
                boundTrips  = $boundTrips
            }
        }

        $reader.Close()
        return $stations
    }
    catch {
        Write-Host "Get-AllStations 错误: $($_.Exception.Message)" -ForegroundColor Red
        return @()
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

function Get-TempStorage {
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $cmd = $connection.CreateCommand()
        $cmd.CommandText = @"
            SELECT 
                TD.TRO_NO,
                MAX(NVL(TD.SHORTR08, '')) AS SHORTR08,
                COUNT(*) AS ITEM_COUNT,
                SUM(CASE WHEN NVL(O40.STATO40, 0) >= 70 THEN 1 ELSE 0 END) AS COMPLETED_COUNT,
                COUNT(*) AS TOTAL_COUNT
            FROM KAZHA4.TRO_DATA TD
            LEFT JOIN AST085.ASTRO_VIEW_CNT_O40 O40 ON TD.ECARRNO = O40.ECARRNO
            WHERE TD.L46ADR = '999'
            GROUP BY TD.TRO_NO
            ORDER BY TD.TRO_NO
"@
        
        $reader = $cmd.ExecuteReader()
        $trips = @()

        while ($reader.Read()) {
            $total = if ($reader["ITEM_COUNT"] -is [DBNull]) { 0 } else { [int]$reader["ITEM_COUNT"] }
            $completed = if ($reader["COMPLETED_COUNT"] -is [DBNull]) { 0 } else { [int]$reader["COMPLETED_COUNT"] }
            $isCompleted = ($total -gt 0 -and $completed -eq $total)

            $trips += @{
                TRO_NO      = $reader["TRO_NO"].ToString().Trim()
                SHORTR08    = $reader["SHORTR08"].ToString().Trim()
                ItemCount   = $total
                IsCompleted = $isCompleted
            }
        }
        $reader.Close()
        return $trips
    }
    catch {
        Write-Host "Get-TempStorage 错误: $($_.Exception.Message)" -ForegroundColor Red
        return @()
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 从暂存区彻底移除 ======================
function Remove-FromTempStorage {
    param([string]$troNo)
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $cmd = $connection.CreateCommand()
        $cmd.CommandText = "DELETE FROM KAZHA4.TRO_DATA WHERE TRO_NO = '$troNo' AND L46ADR = '999'"
        
        $rowsAffected = $cmd.ExecuteNonQuery()

        if ($rowsAffected -gt 0) {
            return @{ success = $true; message = "已从暂存区移除 $rowsAffected 条记录" }
        } else {
            return @{ success = $false; message = "未找到该 TRO_NO 在暂存区的记录" }
        }
    }
    catch {
        return @{ success = $false; message = "数据库错误: $($_.Exception.Message)" }
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 输入识别辅助函数 ======================
function Get-InputType {
    param(
        [string]$inputVal
    )
    # 识别规则：3位纯数字 = TRO_NO，其他 = SHORTR08
    if ($inputVal -match '^\d{3}$') {
        return @{ Type = 'TRO_NO'; Value = $inputVal }
    } else {
        return @{ Type = 'SHORTR08'; Value = $inputVal }
    }
}

# ====================== 强绑定函数（适配TRO_NO/SHORTR08） ======================
function Bind-Trip {
    param(
        [string]$l46adr,
        [string]$inputVal
    )
    $connection = $null
    try {
        $inputInfo = Get-InputType -inputVal $inputVal
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $updateCmd = $connection.CreateCommand()
        # 根据输入类型拼接SQL
        if ($inputInfo.Type -eq 'TRO_NO') {
            $updateCmd.CommandText = "UPDATE KAZHA4.TRO_DATA SET L46ADR = '$l46adr' WHERE TRO_NO = '$($inputInfo.Value)'"
        } else {
            $updateCmd.CommandText = "UPDATE KAZHA4.TRO_DATA SET L46ADR = '$l46adr' WHERE SHORTR08 = '$($inputInfo.Value)'"
        }
        
        $rowsAffected = $updateCmd.ExecuteNonQuery()

        if ($rowsAffected -gt 0) {
            return @{ success = $true; message = "绑定成功（影响行数：$rowsAffected）" }
        } else {
            return @{ success = $false; message = "未找到匹配的 $($inputInfo.Type)：$($inputInfo.Value)" }
        }
    }
    catch {
        return @{ success = $false; message = "数据库错误: $($_.Exception.Message)" }
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 解绑函数（适配TRO_NO/SHORTR08） ======================
function Unbind-Trip {
    param(
        [string]$l46adr,
        [string]$inputVal
    )
    $connection = $null
    try {
        $inputInfo = Get-InputType -inputVal $inputVal
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $updateCmd = $connection.CreateCommand()

        # 强制设置为 999，并增加安全条件
        if ($inputInfo.Type -eq 'TRO_NO') {
            $updateCmd.CommandText = "
                UPDATE KAZHA4.TRO_DATA 
                SET L46ADR = '999' 
                WHERE TRO_NO = '$($inputInfo.Value)' 
                  AND L46ADR = '$l46adr'
            "
        } else {
            $updateCmd.CommandText = "
                UPDATE KAZHA4.TRO_DATA 
                SET L46ADR = '999' 
                WHERE SHORTR08 = '$($inputInfo.Value)' 
                  AND L46ADR = '$l46adr'
            "
        }
        
        $rowsAffected = $updateCmd.ExecuteNonQuery()

        if ($rowsAffected -gt 0) {
            return @{ success = $true; message = "解绑成功（影响行数：$rowsAffected），已移至暂存区 999" }
        } else {
            # 尝试不带 L46ADR 条件的二次解绑（防止前端 l46adr 不匹配）
            $updateCmd.CommandText = if ($inputInfo.Type -eq 'TRO_NO') {
                "UPDATE KAZHA4.TRO_DATA SET L46ADR = '999' WHERE TRO_NO = '$($inputInfo.Value)'"
            } else {
                "UPDATE KAZHA4.TRO_DATA SET L46ADR = '999' WHERE SHORTR08 = '$($inputInfo.Value)'"
            }
            $rowsAffected = $updateCmd.ExecuteNonQuery()

            if ($rowsAffected -gt 0) {
                return @{ success = $true; message = "解绑成功（全局匹配，$rowsAffected 条）" }
            } else {
                return @{ success = $false; message = "未找到匹配记录：$inputVal" }
            }
        }
    }
    catch {
        return @{ success = $false; message = "数据库错误: $($_.Exception.Message)" }
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 全局解绑函数（适配TRO_NO/SHORTR08） ======================
function Unbind-TripByInput {
    param([string]$inputVal)
    $connection = $null
    try {
        $inputInfo = Get-InputType -inputVal $inputVal
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $updateCmd = $connection.CreateCommand()
        $target = '999'

        if ($inputInfo.Type -eq 'TRO_NO') {
            $updateCmd.CommandText = "UPDATE KAZHA4.TRO_DATA SET L46ADR = '$target' WHERE TRO_NO = '$($inputInfo.Value)'"
        } else {
            $updateCmd.CommandText = "UPDATE KAZHA4.TRO_DATA SET L46ADR = '$target' WHERE SHORTR08 = '$($inputInfo.Value)'"
        }
        
        $rowsAffected = $updateCmd.ExecuteNonQuery()

        if ($rowsAffected -gt 0) {
            return @{ 
                success = $true 
                message = "全局解绑成功，已将 $rowsAffected 条记录移至暂存区 999" 
            }
        } else {
            return @{ success = $false; message = "未找到该行程/推车的绑定记录" }
        }
    }
    catch {
        return @{ success = $false; message = "数据库错误: $($_.Exception.Message)" }
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 转移功能函数 ======================
function Transfer-Trip {
    param(
        [string]$sourceL46ADR, # 源包台L46ADR
        [string]$targetL46ADR  # 目标包台L46ADR
    )
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $updateCmd = $connection.CreateCommand()
        # 转移逻辑：将源包台的所有行程转移到目标包台
        $updateCmd.CommandText = "UPDATE KAZHA4.TRO_DATA SET L46ADR = '$targetL46ADR' WHERE L46ADR = '$sourceL46ADR'"
        $rowsAffected = $updateCmd.ExecuteNonQuery()

        if ($rowsAffected -gt 0) {
            return @{ 
                success = $true 
                message = "转移成功，共转移 $rowsAffected 条行程记录（$sourceL46ADR → $targetL46ADR）" 
            }
        } else {
            return @{ success = $false; message = "源包台 $sourceL46ADR 暂无绑定的行程记录" }
        }
    }
    catch {
        return @{ success = $false; message = "数据库错误: $($_.Exception.Message)" }
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 避免切换函数（保持原有逻辑） ======================
function Toggle-Avoid {
    param($l46adr)
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        # 先查询当前 BAN 值
        $check = $connection.CreateCommand()
        $check.CommandText = "SELECT NVL(BAN, 0) AS BAN FROM KAZHA4.PACKSTATION WHERE L46ADR = '$l46adr'"
        $currentBan = [int]$check.ExecuteScalar()

        $newBan = if ($currentBan -eq 1) { 0 } else { 1 }

        # UPDATE（如果记录不存在则 INSERT）
        $cmd = $connection.CreateCommand()
        if ($currentBan -ne $null -and $currentBan -ne [DBNull]::Value) {
            $cmd.CommandText = "UPDATE KAZHA4.PACKSTATION SET BAN = $newBan WHERE L46ADR = '$l46adr'"
        } else {
            $cmd.CommandText = "INSERT INTO KAZHA4.PACKSTATION (L46ADR, BAN) VALUES ('$l46adr', $newBan)"
        }
        $cmd.ExecuteNonQuery() | Out-Null

        return @{ 
            success = $true
            avoided = ($newBan -eq 1)
        }
    }
    catch {
        return @{ success = $false; message = $_.Exception.Message }
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}
# ====================== 包台总开关函数 ======================
function Toggle-AllOnOff {
    param(
        [int]$onoff
    )
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()
        $update = $connection.CreateCommand()
        $update.CommandText = "UPDATE KAZHA4.PACKSTATION SET ONOFF = $onoff"
        $rowsAffected = $update.ExecuteNonQuery()
        $actionText = if ($onoff -eq 1) { "开启" } else { "关闭" }
        return @{
            success = $true
            message = "已${actionText}所有包台业务（共影响 $rowsAffected 台）"
        }
    } catch {
        return @{
            success = $false
            message = "数据库错误: $($_.Exception.Message)"
        }
    } finally {
        if ($connection -and $connection.State -eq 'Open') {
            $connection.Close()
        }
    }
}


# ====================== 恢复所有避免包台（保持原有逻辑） ======================
function Restore-AllAvoid {
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $update = $connection.CreateCommand()
        $update.CommandText = "UPDATE KAZHA4.PACKSTATION SET BAN = 0 WHERE BAN = 1"
        $rowsAffected = $update.ExecuteNonQuery()

        return @{ 
            success = $true 
            message = "已恢复所有避免包台（共 $rowsAffected 台）"
        }
    }
    catch {
        return @{ success = $false; message = "数据库错误: $($_.Exception.Message)" }
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 获取全局 ONOFF 状态 ======================
function Get-GlobalOnOff {
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()
        
        $cmd = $connection.CreateCommand()
        $cmd.CommandText = "SELECT NVL(MAX(ONOFF), 1) AS ONOFF FROM KAZHA4.PACKSTATION"
        $onoff = [int]$cmd.ExecuteScalar()
        
        return @{ success = $true; onoff = $onoff }
    }
    catch {
        return @{ success = $true; onoff = 1 }  # 默认开启
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 新增：根据推车号/行程号查询所在包台 ======================
function Query-TripLocation {
    param(
        [string]$inputVal
    )
    $connection = $null
    try {
        $inputInfo = Get-InputType -inputVal $inputVal
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $cmd = $connection.CreateCommand()

        if ($inputInfo.Type -eq 'TRO_NO') {
            $cmd.CommandText = @"
SELECT L46ADR, PACKGROUP, PACKSTATION 
FROM (
    SELECT 
        L47.L46ADR,
        CASE 
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 1 AND 15 THEN 'L1'
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 16 AND 30 THEN 'L2'
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 31 AND 45 THEN 'L3'
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 46 AND 60 THEN 'L4'
        END AS PACKGROUP,
        SUBSTR(L47.DEFLABPR, 4, 3) AS PACKSTATION
    FROM KAZHA4.TRO_DATA R08
    JOIN AST085.ASTRO_VIEW_CNT_L47T1 L47 ON R08.L46ADR = L47.L46ADR
    WHERE R08.TRO_NO = '$($inputInfo.Value)'
      AND L47.DEFLABPR LIKE 'MPK%'
) WHERE ROWNUM = 1
"@
        } else {
            $cmd.CommandText = @"
SELECT L46ADR, PACKGROUP, PACKSTATION 
FROM (
    SELECT 
        L47.L46ADR,
        CASE 
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 1 AND 15 THEN 'L1'
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 16 AND 30 THEN 'L2'
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 31 AND 45 THEN 'L3'
            WHEN TO_NUMBER(SUBSTR(L47.DEFLABPR, 4, 3)) BETWEEN 46 AND 60 THEN 'L4'
        END AS PACKGROUP,
        SUBSTR(L47.DEFLABPR, 4, 3) AS PACKSTATION
    FROM KAZHA4.TRO_DATA R08
    JOIN AST085.ASTRO_VIEW_CNT_L47T1 L47 ON R08.L46ADR = L47.L46ADR
    WHERE R08.SHORTR08 = '$($inputInfo.Value)'
      AND L47.DEFLABPR LIKE 'MPK%'
) WHERE ROWNUM = 1
"@
        }

        $reader = $cmd.ExecuteReader()
        $station = $null

        if ($reader.Read()) {
            $station = @{
                L46ADR      = $reader["L46ADR"].ToString().Trim()
                PACKGROUP   = $reader["PACKGROUP"].ToString().Trim()
                PACKSTATION = $reader["PACKSTATION"].ToString().Trim()
            }
        }
        $reader.Close()

        if ($station) {
            return @{ success = $true; station = $station }
        } else {
            return @{ success = $true; station = $null }  # 未绑定任何包台也返回 success
        }
    }
    catch {
        return @{ success = $false; message = "数据库错误: $($_.Exception.Message)" }
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 新增：查询今日拣货单（优化版） ======================
function Query-PickRNO {
    param([string]$logguser)
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $cmd = $connection.CreateCommand()
        $cmd.CommandText = @"
            SELECT DISTINCT
                TO_CHAR(MAX(DATREG), 'HH24:MI:SS') AS DATREG,
                PICKRNO,
                COUNT(*) AS ORDLINE
            FROM AST085.ASTRO_VIEW_CNT_L16T3
            WHERE UPPER(TRIM(LOGGUSER)) = UPPER(TRIM('$logguser'))
              AND L16LCODE = 16
              AND TRUNC(DATREG) = TRUNC(SYSDATE)
            GROUP BY PICKRNO
            ORDER BY 1 DESC
"@

        $reader = $cmd.ExecuteReader()
        $data = @()

        while ($reader.Read()) {
            $data += @{
                DATREG  = if ($reader["DATREG"] -is [DBNull]) { "" } else { $reader["DATREG"].ToString() }
                PICKRNO = $reader["PICKRNO"].ToString().Trim()
                ORDLINE = if ($reader["ORDLINE"] -is [DBNull]) { 0 } else { [int]$reader["ORDLINE"] }
            }
        }
        $reader.Close()

        # 返回调试信息
        if ($data.Count -eq 0) {
            return @{ 
                success = $true; 
                data = @(); 
                message = "未找到账号 '$logguser' 今日的拣货单（已使用 TRIM + UPPER）" 
            }
        }

        return @{ success = $true; data = $data }
    }
    catch {
        return @{ success = $false; message = "查询异常: $($_.Exception.Message)" }
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 新增：根据 PICKRNO 生成 TRO_DATA（支持通过 PS 查询 L46ADR） ======================
function Create-TroData {
    param(
        [string]$troNo,
        [string]$psNumber,
        [string]$pickrno,
        [string]$logguser
    )
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $realL46ADR = $psNumber.Trim()

        # 特殊处理暂存区
        if ($realL46ADR -eq '999' -or $realL46ADR -eq 999) {
            $realL46ADR = '999'
            Write-Host "使用暂存区 L46ADR=999" -ForegroundColor Cyan
        } 
        else {
            # 原有查找逻辑（保持不变）
            $lookupCmd = $connection.CreateCommand()
            $lookupCmd.CommandText = @"
                SELECT L46ADR FROM KAZHA4.PACKSTATION 
                WHERE PS = '$psNumber' 
                   OR PS = LPAD('$psNumber', 3, '0')
                   OR L46ADR = TO_NUMBER(NVL('$psNumber','0'))
                FETCH FIRST 1 ROWS ONLY
"@
            $realL46ADR = $lookupCmd.ExecuteScalar()
            if (-not $realL46ADR) {
                return @{ success = $false; message = "未找到包台号 '$psNumber'" }
            }
        }

        # 插入逻辑保持不变...
        $insertCmd = $connection.CreateCommand()
        $insertCmd.CommandText = @"
            INSERT INTO KAZHA4.TRO_DATA
            SELECT
                '$troNo' AS TRO_NO,
                '$realL46ADR' AS L46ADR,
                '$logguser' AS UNAME,
                L48BOXID,
                ECARRNO,
                SHORTR08
            FROM AST085.ASTRO_VIEW_CNT_L16T3
            WHERE PICKRNO = '$pickrno' AND L16LCODE = 16 AND TRUNC(DATREG) = TRUNC(SYSDATE)
"@
        
        $rowsAffected = $insertCmd.ExecuteNonQuery()

        return @{ 
            success = $true
            rowsAffected = $rowsAffected
            message = "成功插入 $rowsAffected 条记录 (L46ADR: $realL46ADR)"
        }
    }
    catch {
        return @{ success = $false; message = "操作失败: $($_.Exception.Message)" }
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 清除已完成包台缓存 ======================
function Clear-CompletedCache {
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $cmd = $connection.CreateCommand()
        $cmd.CommandText = @"
            DELETE FROM KAZHA4.TRO_DATA
            WHERE TRO_NO IN (
                SELECT TD.TRO_NO
                FROM KAZHA4.TRO_DATA TD
                LEFT JOIN AST085.ASTRO_VIEW_CNT_O40 O40
                    ON TD.ECARRNO = O40.ECARRNO
                GROUP BY TD.TRO_NO
                HAVING COUNT(*) = COUNT(CASE WHEN O40.STATO40 > 70 OR O40.STATO40 IS NULL OR O40.STATO40 = 0 THEN 1 END)
                   AND COUNT(*) > 0
            )
"@

        $rowsAffected = $cmd.ExecuteNonQuery()

        return @{ 
            success = $true
            rowsAffected = $rowsAffected
            message = "已清除 $rowsAffected 条已完成的包台记录"
        }
    }
    catch {
        return @{ success = $false; message = "清除失败: $($_.Exception.Message)" }
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 推车明细查询函数（加强调试版） ======================
function Get-TripDetails {
    param([string]$inputVal)
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection($odbcConnectionString)
        $connection.Open()

        $inputVal = $inputVal.Trim()
        Write-Host "查询推车明细 - 输入值: '$inputVal' (长度: $($inputVal.Length))" -ForegroundColor Cyan

        $cmd = $connection.CreateCommand()
        $cmd.CommandText = @"
            SELECT 
                TD.TRO_NO,
                PS.PS,
                TD.L48BOXID,
                TD.ECARRNO,
                O40.STATO40,
                CASE
                    WHEN O40.STATO40 = 60 THEN 'Picking in process'
                    WHEN O40.STATO40 = 65 THEN 'Picked'
                    WHEN O40.STATO40 = 70 THEN 'Packed'
                    WHEN O40.STATO40 = 85 THEN 'Loaded'
                    WHEN O40.STATO40 = 90 THEN 'Delivered'
                    WHEN O40.STATO40 = 50 THEN 'Registered'
                    WHEN O40.STATO40 = 0 THEN 'Cancelled'
                    WHEN O40.STATO40 IS NULL THEN 'Empty'
                    ELSE 'Unknown'
                END AS STATO40_DESC,
                O40.LOCATION,
                TD.SHORTR08,
                LENGTH(TRIM(TD.TRO_NO)) as TRO_LEN,
                LENGTH(TRIM(TD.SHORTR08)) as SHORT_LEN
            FROM KAZHA4.TRO_DATA TD
            LEFT JOIN AST085.ASTRO_VIEW_CNT_O40 O40 ON TD.ECARRNO = O40.ECARRNO
            LEFT JOIN KAZHA4.PACKSTATION PS ON TD.L46ADR = PS.L46ADR
            WHERE TRIM(TD.TRO_NO) = TRIM(:inputVal) 
               OR TRIM(TD.SHORTR08) = TRIM(:inputVal)
            ORDER BY TD.L48BOXID
"@

        $param = $cmd.CreateParameter()
        $param.ParameterName = ":inputVal"
        $param.Value = $inputVal
        $param.DbType = [System.Data.DbType]::String
        $cmd.Parameters.Add($param)

        $reader = $cmd.ExecuteReader()
        $items = @()

        while ($reader.Read()) {
            $items += @{
                TRO_NO       = $reader["TRO_NO"].ToString().Trim()
                PS           = if ($reader["PS"] -is [DBNull]) { "" } else { $reader["PS"].ToString().Trim() }
                L48BOXID     = $reader["L48BOXID"].ToString().Trim()
                ECARRNO      = $reader["ECARRNO"].ToString().Trim()
                STATO40_DESC = $reader["STATO40_DESC"].ToString()
                LOCATION     = if ($reader["LOCATION"] -is [DBNull]) { "" } else { $reader["LOCATION"].ToString().Trim() }
                SHORTR08     = $reader["SHORTR08"].ToString().Trim()
            }
        }
        $reader.Close()

        Write-Host "查询结果: $($items.Count) 条记录" -ForegroundColor Green

        if ($items.Count -gt 0) {
            return @{ success = $true; data = $items }
        } else {
            return @{ 
                success = $true; 
                data = @(); 
                debug = "未找到记录。输入='$inputVal' | 尝试匹配 TRO_NO 或 SHORTR08"
            }
        }
    }
    catch {
        Write-Host "Get-TripDetails 异常: $($_.Exception.Message)" -ForegroundColor Red
        return @{ success = $false; message = $_.Exception.Message }
    }
    finally {
        if ($connection -and $connection.State -eq 'Open') { $connection.Close() }
    }
}

# ====================== 安全响应写入（客户端断开不报错） ======================
function Send-JsonResponse {
    param(
        [System.Net.HttpListenerContext]$Context,
        [object]$Data,
        [int]$Depth = 3
    )
    try {
        $json = $Data | ConvertTo-Json -Compress -Depth $Depth
        if ($null -eq$json) { $json = "[]" }
        $buffer = [System.Text.Encoding]::UTF8.GetBytes($json)
        $Context.Response.ContentType = "application/json; charset=utf-8"
        $Context.Response.ContentLength64 = $buffer.Length
        $Context.Response.OutputStream.Write($buffer, 0, $buffer.Length)
    } catch {
        # 客户端已断开连接（刷新/关闭/取消请求），属于正常事件，静默忽略
        if ($_.Exception.Message -notmatch 'network name|cannot access|closed') {
            Write-Host "响应写入异常: $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }
}

function Send-HtmlResponse {
    param(
        [System.Net.HttpListenerContext]$Context,
        [string]$Html
    )
    try {
        $buffer = [System.Text.Encoding]::UTF8.GetBytes($Html)
        $Context.Response.ContentType = "text/html; charset=utf-8"
        $Context.Response.ContentLength64 = $buffer.Length
        $Context.Response.OutputStream.Write($buffer, 0, $buffer.Length)
    } catch {
        if ($_.Exception.Message -notmatch 'network name|cannot access|closed') {
            Write-Host "响应写入异常: $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }
}

# ====================== HTTP 请求处理（使用安全写入） ======================
function Process-Request($context) {
    $req = $context.Request
    $res = $context.Response
    $path = $req.Url.LocalPath
    $method = $req.HttpMethod

    try {
        # ---------- 页面 ----------
        if ($path -eq '/' -or $path -eq '/index.html') {
            Send-HtmlResponse -Context $context -Html $htmlContent
            return
        }

        # ---------- GET 接口 ----------
        if ($path -eq '/api/stations' -and $method -eq 'GET') {
            Send-JsonResponse -Context $context -Data (Get-AllStations)
            return
        }
        if ($path -eq '/api/temp-storage' -and $method -eq 'GET') {
            $trips = Get-TempStorage
            if (-not $trips) { $trips = @() }
            Send-JsonResponse -Context $context -Data $trips
            return
        }
        if ($path -eq '/api/get-global-onoff' -and $method -eq 'GET') {
            Send-JsonResponse -Context $context -Data (Get-GlobalOnOff)
            return
        }

        # ---------- POST 接口（读取 Body） ----------
        if ($method -eq 'POST') {
            $reader = New-Object System.IO.StreamReader($req.InputStream, $req.ContentEncoding)
            $body = $reader.ReadToEnd()
            $reader.Close()
            $data = $body | ConvertFrom-Json

            switch ($path) {
                '/api/trip-details' {
                    $result = Get-TripDetails -inputVal $data.inputVal
                }
                '/api/bind' {
                    $result = Bind-Trip -l46adr $data.l46adr -inputVal $data.inputVal
                }
                '/api/unbind' {
                    $result = Unbind-Trip -l46adr $data.l46adr -inputVal $data.inputVal
                }
                '/api/toggle-avoid' {
                    $result = Toggle-Avoid -l46adr $data.l46adr
                }
                '/api/unbind-trip' {
                    $result = Unbind-TripByInput -inputVal $data.inputVal
                }
                '/api/toggle-all-onoff' {
                    $result = Toggle-AllOnOff -onoff $data.onoff
                }
                '/api/restore-all' {
                    $result = Restore-AllAvoid
                }
                '/api/transfer' {
                    $result = Transfer-Trip -sourceL46ADR $data.sourceL46ADR -targetL46ADR $data.targetL46ADR
                }
                '/api/query-trip' {
                    $result = Query-TripLocation -inputVal $data.inputVal
                }
                '/api/query-pickrno' {
                    $result = Query-PickRNO -logguser $data.logguser
                }
                '/api/create-trodata' {
                    $result = Create-TroData -troNo $data.troNo -psNumber $data.psNumber -pickrno $data.pickrno -logguser $data.logguser
                }
                '/api/clear-completed' {
                    $result = Clear-CompletedCache
                }
                '/api/remove-from-temp' {
                    $result = Remove-FromTempStorage -troNo $data.troNo
                }
                default {
                    $res.StatusCode = 404
                    $result = @{ success = $false; message = "接口不存在" }
                }
            }
            
            # 确保 trip-details 返回的是干净的对象
            if ($path -eq '/api/trip-details' -and $result -is [array]) {
                $result = $result[-1]   # 取最后一个（真实结果）
            }
            
            Send-JsonResponse -Context $context -Data $result
            return
        }

        # ---------- 未匹配 ----------
        $res.StatusCode = 404

    } catch {
        # 这里只捕获真正的业务异常（SQL错误等），IO错误已被安全函数吞掉
        $errMsg = $_.Exception.Message
        Write-Host "请求处理异常: $errMsg" -ForegroundColor Red
        $res.StatusCode = 500
        Send-JsonResponse -Context $context -Data @{ success = $false; message = $errMsg }
    } finally {
        try { $res.Close() } catch { }
    }
}

# ====================== 主循环 ======================
try {
    while ($listener.IsListening) {
        $context = $listener.GetContext()
        Process-Request $context
    }
}
finally {
    $listener.Stop()
    $listener.Close()
    Write-Host "包台协调后台已停止" -ForegroundColor Yellow
}