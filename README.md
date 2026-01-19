<!DOCTYPE html>
<html lang="zh-TW">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
    <title>打地鼠大作戰：最終幻想版</title>
    <!-- 引入 Excel 處理庫 -->
    <script src="https://cdn.sheetjs.com/xlsx-0.19.3/package/dist/xlsx.full.min.js"></script>
    <!-- 引入 QR Code 掃描庫 -->
    <script src="https://unpkg.com/html5-qrcode" type="text/javascript"></script>
    <style>
        :root {
            --bg-color: #f0fdf4;
            --panel-bg: #1e293b;
            --canvas-width: 800px;
            --canvas-height: 500px;
        }

        body {
            margin: 0;
            background-color: #0f172a;
            color: #334155;
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            min-height: 100vh;
            user-select: none;
            overflow: hidden;
            touch-action: none; /* 防止手機上下拉動 */
        }

        /* 主容器 RWD 設定 */
        #main-container {
            width: 100%;
            max-width: 800px;
            background-color: white;
            border-radius: 12px;
            overflow: hidden;
            box-shadow: 0 20px 50px rgba(0,0,0,0.5);
            position: relative;
            display: flex;
            flex-direction: column;
            height: 100vh;
            max-height: 95vh;
        }

        @media (max-width: 768px) {
            #main-container {
                max-height: 100vh;
                border-radius: 0;
            }
        }

        /* 遊戲畫布區域 - 草地風格 */
        #game-area {
            width: 100%;
            flex: 1; /* 自動填滿剩餘空間 */
            background: linear-gradient(to bottom, #86efac, #15803d);
            position: relative;
            overflow: hidden;
            border-bottom: 6px solid #14532d;
            cursor: none; /* 隱藏滑鼠，用木槌代替 */
        }

        /* 煙火畫布 (覆蓋在遊戲上) */
        #fireworks-canvas {
            position: absolute;
            top: 0;
            left: 0;
            width: 100%;
            height: 100%;
            pointer-events: none;
            z-index: 50;
        }

        /* 地鼠洞網格 */
        #holes-grid {
            display: grid;
            grid-template-columns: repeat(3, 1fr);
            grid-template-rows: repeat(2, 1fr);
            width: 100%;
            height: 100%;
            padding: 20px;
            box-sizing: border-box;
            gap: 10px;
            align-items: end;
            justify-items: center;
        }

        /* 單個地鼠洞容器 */
        .hole-container {
            position: relative;
            width: 100%;
            height: 100%;
            display: flex;
            justify-content: center;
            align-items: flex-end;
            overflow: hidden;
        }

        /* 泥土洞口 RWD */
        .dirt-mound {
            position: absolute;
            bottom: 0;
            width: 80%;
            max-width: 140px;
            height: 40px;
            background: #3f2c22;
            border-radius: 50% 50% 0 0;
            box-shadow: 0 5px 0 #281b16 inset, 0 5px 10px rgba(0,0,0,0.3);
            z-index: 10; /* 確保遮住地鼠下半身，但不遮住上半身 */
        }
        .dirt-back {
            position: absolute;
            bottom: 10px;
            width: 70%;
            max-width: 120px;
            height: 30px;
            background: #1a120e;
            border-radius: 50%;
            z-index: 0;
        }

        /* 地鼠本體 - 修正高度與位置 */
        .mole {
            position: absolute;
            bottom: 10px; /* 提高起始位置 */
            width: 100%;
            height: 100%; /* 增加容器高度 */
            max-height: 220px;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: flex-end;
            z-index: 5; /* 位於 dirt-back 之上，dirt-mound 之下 */
            transform: translateY(100%); /* 初始隱藏在洞下 */
            transition: transform 0.2s cubic-bezier(0.175, 0.885, 0.32, 1.275);
            pointer-events: none;
        }

        /* 探頭時的位置 */
        .mole.up { 
            transform: translateY(0); 
        }
        
        .mole-body {
            font-size: 70px; /* 加大角色 */
            line-height: 0.8;
            filter: drop-shadow(0 5px 5px rgba(0,0,0,0.3));
            z-index: 5;
            position: relative;
            top: 10px; /* 微調與泥土的接合 */
        }

        /* 地鼠頭上的答案牌 (舉牌效果) */
        .mole-sign {
            position: relative;
            background: #fcd34d;
            border: 3px solid #78350f;
            color: #451a03;
            padding: 5px 12px;
            border-radius: 8px;
            font-weight: 900;
            font-size: 22px;
            margin-bottom: 15px; /* 增加與頭部的距離，露出木棍 */
            z-index: 6;
            box-shadow: 0 4px 0 rgba(0,0,0,0.2);
            white-space: nowrap;
            max-width: 140px;
            overflow: hidden;
            text-overflow: ellipsis;
            text-align: center;
            transform-origin: bottom center;
            animation: sign-sway 2s infinite ease-in-out;
        }

        /* 牌子的木棍 */
        .mole-sign::after {
            content: '';
            position: absolute;
            top: 95%; 
            left: 50%;
            transform: translateX(-50%);
            width: 8px;
            height: 35px; /* 加長棍子 */
            background: #78350f;
            z-index: -1;
            border-radius: 0 0 4px 4px;
        }

        @keyframes sign-sway {
            0%, 100% { transform: rotate(-5deg); }
            50% { transform: rotate(5deg); }
        }
        
        /* 雜物 (無牌子，無棍子) */
        .mole-sign.trash {
            background: transparent;
            border: none;
            box-shadow: none;
            font-size: 50px;
            margin-bottom: 0;
            animation: none;
            padding: 0;
        }
        
        .mole-sign.trash::after {
            display: none;
        }

        /* 木槌游標 */
        #hammer-cursor {
            position: absolute;
            width: 80px;
            height: 80px;
            pointer-events: none;
            z-index: 100;
            transform-origin: bottom right;
            transition: transform 0.05s;
            filter: drop-shadow(4px 4px 6px rgba(0,0,0,0.4));
            transform: rotate(-20deg) translate(-10%, -10%);
            display: none; /* 預設隱藏，有滑鼠移動才顯示 */
        }
        
        #hammer-cursor.active {
            transform: rotate(-70deg) translate(-10%, -10%);
        }

        /* 底部控制區 */
        #bottom-panel {
            background-color: var(--panel-bg);
            color: white;
            padding: 10px;
            display: flex;
            flex-direction: column;
            gap: 8px;
            box-sizing: border-box;
            border-top: 4px solid #334155;
            min-height: 180px;
            max-height: 40vh;
        }

        /* 題目文字 */
        #question-display {
            background: rgba(255,255,255,0.1);
            padding: 8px;
            border-radius: 8px;
            min-height: 50px;
            max-height: 80px;
            overflow-y: auto;
            display: flex;
            align-items: center;
            justify-content: center;
            text-align: center;
            font-size: 18px;
            font-weight: bold;
            color: #fbbf24;
            line-height: 1.3;
            white-space: normal;
            word-break: break-word;
        }

        /* 選項容器 */
        #options-grid {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 8px;
            overflow-y: auto;
        }

        /* 單個選項 */
        .option-box {
            display: flex;
            align-items: center;
            background: #334155;
            border: 2px solid #64748b; 
            border-radius: 8px;
            padding: 5px;
            font-size: 14px;
            min-height: 35px;
        }
        
        .option-key {
            background: #f43f5e;
            color: white;
            width: 20px; height: 20px;
            border-radius: 50%;
            text-align: center;
            line-height: 20px;
            font-weight: bold;
            margin-right: 8px;
            flex-shrink: 0;
            font-size: 12px;
        }

        /* 介面層 */
        .overlay {
            position: absolute;
            top: 0; left: 0; right: 0; bottom: 0;
            background: rgba(15, 23, 42, 0.95);
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            z-index: 100;
            color: white;
            text-align: center;
            backdrop-filter: blur(5px);
            padding: 20px;
        }
        
        .hidden { display: none !important; }

        .btn {
            background: #eab308;
            color: #422006;
            border: 2px solid #a16207;
            padding: 12px 30px;
            font-size: 18px;
            border-radius: 50px;
            cursor: pointer;
            font-weight: 900;
            box-shadow: 0 4px 0 #854d0e;
            margin-top: 15px;
            width: 80%;
            max-width: 300px;
        }
        .btn:active { transform: translateY(4px); box-shadow: none; }
        .btn-green { background: #22c55e; border-color: #15803d; color: white; box-shadow: 0 4px 0 #14532d; }
        .btn-blue { background: #3b82f6; border-color: #1e40af; color: white; box-shadow: 0 4px 0 #1e3a8a; }

        /* 資訊面板 (計時 & 音樂) */
        #info-bar {
            position: absolute;
            top: 10px;
            left: 0;
            width: 100%;
            display: flex;
            justify-content: space-between;
            padding: 0 15px;
            box-sizing: border-box;
            z-index: 20;
            pointer-events: none; /* 讓點擊穿透 */
        }

        .info-badge {
            background: rgba(0,0,0,0.6);
            color: #fbbf24;
            padding: 5px 15px;
            border-radius: 20px;
            font-weight: bold;
            font-family: monospace;
            font-size: 16px;
            pointer-events: auto;
            border: 1px solid rgba(255,255,255,0.2);
        }

        #music-toggle { cursor: pointer; }

        /* 訊息彈窗 */
        #msg-popup {
            position: absolute;
            top: 50%; left: 50%;
            transform: translate(-50%, -50%) scale(0);
            font-size: 48px;
            font-weight: 900;
            text-shadow: 3px 3px 0 rgba(0,0,0,0.5);
            pointer-events: none;
            z-index: 60;
            transition: transform 0.2s cubic-bezier(0.175, 0.885, 0.32, 1.275);
            white-space: nowrap;
        }

        /* 震動特效 */
        .shake { animation: shake 0.4s cubic-bezier(.36,.07,.19,.97) both; }
        @keyframes shake {
            10%, 90% { transform: translate3d(-2px, 0, 0); }
            20%, 80% { transform: translate3d(4px, 0, 0); }
            30%, 50%, 70% { transform: translate3d(-6px, 0, 0); }
            40%, 60% { transform: translate3d(6px, 0, 0); }
        }

        /* 地鼠被打到的特效 */
        .mole.hit .mole-body {
            filter: brightness(2) sepia(1) hue-rotate(-50deg) saturate(5); /* 閃白紅 */
            transform: scale(0.9) translateY(20px);
        }

        /* QR Scanner Modal */
        #qr-modal {
            position: fixed; top: 0; left: 0; width: 100%; height: 100%;
            background: rgba(0,0,0,0.9); z-index: 200;
            display: flex; flex-direction: column; align-items: center; justify-content: center;
        }
        #reader { width: 300px; max-width: 90%; background: white; border-radius: 8px; padding: 10px; }
        .close-btn { margin-top: 20px; background: #ef4444; color: white; border: none; padding: 10px 20px; border-radius: 8px; cursor: pointer; font-weight: bold; }

    </style>
</head>
<body>

<div id="main-container">
    
    <!-- 🎵 音效資源 (檔名與您上傳的一致) -->
    <audio id="bgm-audio" loop>
        <source src="陸行鳥之歌.mp3" type="audio/mpeg">
    </audio>
    <audio id="victory-audio">
        <source src="太空戰士勝利之歌.mp3" type="audio/mpeg">
    </audio>
    <audio id="coin-audio">
        <source src="吃金幣.mp3" type="audio/mpeg">
    </audio>
    <audio id="gameover-audio">
        <source src="Game Over.mp3" type="audio/mpeg">
    </audio>

    <!-- 遊戲畫布 -->
    <div id="game-area">
        <canvas id="fireworks-canvas"></canvas>
        
        <div id="info-bar">
            <div id="music-toggle" class="info-badge" onclick="toggleAudio()">🎵 BGM: ON</div>
            <div class="info-badge">⏱️ <span id="timer-text">0.0</span>s</div>
            <div class="info-badge">Lv: <span id="score-text">0/0</span></div>
        </div>
        
        <!-- 木槌游標 -->
        <div id="hammer-cursor">
            <svg width="100" height="100" viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
                <rect x="42" y="30" width="16" height="70" fill="#DEB887" stroke="#8B4513" stroke-width="2" rx="2" />
                <rect x="10" y="10" width="80" height="35" rx="5" fill="#A0522D" stroke="#5C3317" stroke-width="2" />
                <ellipse cx="15" cy="27.5" rx="3" ry="8" fill="#5C3317" opacity="0.3" />
                <ellipse cx="85" cy="27.5" rx="3" ry="8" fill="#5C3317" opacity="0.3" />
            </svg>
        </div>

        <!-- 地鼠洞 (6個) -->
        <div id="holes-grid">
            <div class="hole-container"><div class="dirt-back"></div><div class="mole"><div class="mole-sign">A</div><div class="mole-body">🐹</div></div><div class="dirt-mound"></div></div>
            <div class="hole-container"><div class="dirt-back"></div><div class="mole"><div class="mole-sign">B</div><div class="mole-body">🐹</div></div><div class="dirt-mound"></div></div>
            <div class="hole-container"><div class="dirt-back"></div><div class="mole"><div class="mole-sign">C</div><div class="mole-body">🐹</div></div><div class="dirt-mound"></div></div>
            <div class="hole-container"><div class="dirt-back"></div><div class="mole"><div class="mole-sign">D</div><div class="mole-body">🐹</div></div><div class="dirt-mound"></div></div>
            <div class="hole-container"><div class="dirt-back"></div><div class="mole"><div class="mole-sign">?</div><div class="mole-body">🐹</div></div><div class="dirt-mound"></div></div>
            <div class="hole-container"><div class="dirt-back"></div><div class="mole"><div class="mole-sign">!</div><div class="mole-body">🐹</div></div><div class="dirt-mound"></div></div>
        </div>

        <!-- MENU -->
        <div id="screen-menu" class="overlay">
            <h1 style="color:#fbbf24; font-size: 32px; margin-bottom: 5px; text-shadow: 2px 2px #78350f;">FINAL MOLE FANTASY</h1>
            <p style="color:#cbd5e1; font-size: 14px; margin-bottom: 20px;">擊打正確答案，避開炸彈！</p>
            
            <!-- 檔案上傳 -->
            <input type="file" id="file-input" accept=".xlsx" style="display:none" onchange="handleFileUpload(this)">
            <button class="btn btn-green" onclick="document.getElementById('file-input').click()">📂 上傳 Excel 題庫</button>
            
            <!-- QR Code 掃描 -->
            <button class="btn btn-blue" onclick="openQrScanner()">📷 掃描 QR Code 匯入</button>
            
            <p style="color:#94a3b8; font-size: 12px; margin-top: 15px;">Excel 格式：A欄題目 | B欄正解 | C-E欄誤導</p>
        </div>

        <!-- QR Scanner Modal -->
        <div id="qr-modal" class="hidden">
            <h3 style="color:white; margin-bottom:10px;">請掃描題目 JSON QR Code</h3>
            <div id="reader"></div>
            <button class="close-btn" onclick="closeQrScanner()">關閉 / 取消</button>
        </div>

        <!-- FINISH SCREEN -->
        <div id="screen-finish" class="overlay hidden">
            <div style="font-size:60px; animation: bounce 1s infinite;">🏆</div>
            <h2 style="color:#fbbf24; font-size: 36px; text-shadow: 0 0 10px orange;">QUEST CLEAR!</h2>
            <p style="font-size: 20px; color: white;">通關時間：<span id="final-time" style="color:#4ade80; font-weight:bold;">0.00</span> 秒</p>
            <button class="btn" onclick="location.reload()">🔄 再玩一次</button>
        </div>
        
        <!-- POPUP -->
        <div id="msg-popup"></div>
    </div>

    <!-- 底部控制板 -->
    <div id="bottom-panel">
        <div id="question-display">請匯入題庫以開始冒險...</div>
        <div id="options-grid">
            <div class="option-box"><div class="option-key">A</div><div class="option-val" id="opt-A">-</div></div>
            <div class="option-box"><div class="option-key">B</div><div class="option-val" id="opt-B">-</div></div>
            <div class="option-box"><div class="option-key">C</div><div class="option-val" id="opt-C">-</div></div>
            <div class="option-box"><div class="option-key">D</div><div class="option-val" id="opt-D">-</div></div>
        </div>
    </div>
</div>

<script>
    // --- 遊戲常數 ---
    const MIN_PEEP = 800;
    const MAX_PEEP = 1600;
    const POPUP_INTERVAL = 1000;
    const HIT_RADIUS = 100; // 手機觸控範圍加大

    // --- 變數 ---
    let gameState = 'MENU';
    let allQuestions = [];
    let gameQuestions = [];
    let currentQIndex = 0;
    let currentCorrectLetter = '';
    let loopId;
    let isPaused = false;
    let isMusicOn = true;
    let startTime = 0;
    let timerInterval;
    
    // DOM 元素
    const moles = document.querySelectorAll('.mole');
    const hammer = document.getElementById('hammer-cursor');
    
    // 音效
    const bgm = document.getElementById('bgm-audio');
    const vicBgm = document.getElementById('victory-audio');
    const coinSfx = document.getElementById('coin-audio');
    const overSfx = document.getElementById('gameover-audio');
    
    bgm.volume = 0.4;
    vicBgm.volume = 0.6;

    const trashItems = ['💣', '🌵', '💩']; // 炸彈、仙人掌、大便

    // ------------------------------------
    // 初始化與輸入控制
    // ------------------------------------
    window.onload = function() {
        const gameArea = document.getElementById('game-area');

        // 滑鼠移動 (電腦版)
        gameArea.addEventListener('mousemove', (e) => {
            if (gameState !== 'PLAYING') return;
            hammer.style.display = 'block';
            moveHammer(e.clientX, e.clientY);
        });

        // 點擊/觸控事件
        const handleInput = (clientX, clientY) => {
            if (gameState !== 'PLAYING' || isPaused) return;
            
            // 移動槌子到點擊位置並揮動
            moveHammer(clientX, clientY);
            hammer.style.display = 'block';
            hammer.classList.add('active');
            setTimeout(() => hammer.classList.remove('active'), 100);

            // 擊中判定
            checkHit(clientX, clientY);
        };

        // 滑鼠點擊
        gameArea.addEventListener('mousedown', (e) => handleInput(e.clientX, e.clientY));

        // 手機觸控
        gameArea.addEventListener('touchstart', (e) => {
            e.preventDefault(); // 防止捲動
            const touch = e.touches[0];
            handleInput(touch.clientX, touch.clientY);
        }, { passive: false });
    };

    function moveHammer(x, y) {
        const rect = document.getElementById('game-area').getBoundingClientRect();
        const relX = x - rect.left;
        const relY = y - rect.top;
        hammer.style.left = relX + 'px';
        hammer.style.top = relY + 'px';
    }

    // ------------------------------------
    // QR Code 掃描器
    // ------------------------------------
    let html5QrcodeScanner = null;

    function openQrScanner() {
        document.getElementById('qr-modal').classList.remove('hidden');
        
        // 確保相機權限與初始化
        if(!html5QrcodeScanner) {
            html5QrcodeScanner = new Html5QrcodeScanner(
                "reader", { fps: 10, qrbox: 250 }
            );
            
            html5QrcodeScanner.render((decodedText) => {
                try {
                    const data = JSON.parse(decodedText);
                    if (Array.isArray(data) && data.length > 0 && data[0].q) {
                        // 轉換 JSON 格式為遊戲格式
                        allQuestions = data.map(item => ({
                            q: item.q,
                            correct: item.correct,
                            wrongs: item.wrongs || ["錯誤1", "錯誤2"]
                        }));
                        
                        html5QrcodeScanner.clear();
                        closeQrScanner();
                        initGame();
                    } else {
                        alert("QR Code 格式錯誤！需為 JSON 題庫格式。");
                    }
                } catch (e) {
                    alert("無法解析 QR Code，請確認是有效的 JSON 文字。");
                }
            }, (errorMessage) => {
                // 掃描中...
            });
        }
    }

    function closeQrScanner() {
        document.getElementById('qr-modal').classList.add('hidden');
        if(html5QrcodeScanner) {
            // 重新整理頁面可能更乾淨，或者這裡可以嘗試暫停
            // html5QrcodeScanner.clear(); // 這裡不清除以免下次開啟出錯，簡單隱藏即可
        }
    }

    // ------------------------------------
    // 檔案處理 (Excel)
    // ------------------------------------
    function handleFileUpload(input) {
        const file = input.files[0];
        if (!file) return;

        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const sheet = workbook.Sheets[workbook.SheetNames[0]];
                const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });

                allQuestions = [];
                for (let i = 1; i < rows.length; i++) {
                    const r = rows[i];
                    if (r[1]) { // B欄有答案
                        allQuestions.push({
                            q: r[0] || "（題目）",
                            correct: String(r[1]),
                            wrongs: [r[2], r[3], r[4]].filter(w => w).map(String)
                        });
                    }
                }

                if (allQuestions.length > 0) initGame();
                else alert("Excel 格式錯誤：需有 B 欄正確答案");
            } catch (err) {
                alert("讀取失敗");
            }
        };
        reader.readAsArrayBuffer(file);
    }

    // ------------------------------------
    // 遊戲核心邏輯
    // ------------------------------------
    function initGame() {
        if (allQuestions.length === 0) return;
        
        // 隨機抽 10 題
        gameQuestions = [...allQuestions].sort(() => Math.random() - 0.5).slice(0, 10);
        currentQIndex = 0;
        gameState = 'PLAYING';
        startTime = Date.now();
        
        // UI 設定
        document.getElementById('screen-menu').classList.add('hidden');
        document.getElementById('screen-finish').classList.add('hidden');
        
        // 開始計時與音樂
        if (isMusicOn) bgm.play().catch(()=>{});
        timerInterval = setInterval(updateTimer, 100);
        
        loadLevel(0);
    }

    function updateTimer() {
        const now = Date.now();
        const diff = (now - startTime) / 1000;
        document.getElementById('timer-text').innerText = diff.toFixed(1);
    }

    function loadLevel(idx) {
        // 重置地鼠
        moles.forEach(m => {
            m.classList.remove('up', 'hit');
            clearTimeout(m.timer);
        });
        clearTimeout(loopId);
        
        const qData = gameQuestions[idx];
        document.getElementById('question-display').innerText = `Q${idx+1}: ${qData.q}`;
        document.getElementById('score-text').innerText = `${idx+1}/${gameQuestions.length}`;

        // 選項洗牌
        let pool = [
            { txt: qData.correct, type: 'correct' },
            { txt: qData.wrongs[0] || '-', type: 'wrong' },
            { txt: qData.wrongs[1] || '-', type: 'wrong' },
            { txt: qData.wrongs[2] || '-', type: 'wrong' }
        ];
        pool.sort(() => Math.random() - 0.5);

        // 更新下方顯示板
        const keys = ['A', 'B', 'C', 'D'];
        for(let i=0; i<4; i++) {
            document.getElementById(`opt-${keys[i]}`).innerText = pool[i].txt;
            if (pool[i].type === 'correct') currentCorrectLetter = keys[i];
        }

        isPaused = false;
        peepLoop();
    }

    function peepLoop() {
        if (gameState !== 'PLAYING' || isPaused) return;

        const idx = Math.floor(Math.random() * moles.length);
        const mole = moles[idx];

        if (mole.classList.contains('up')) {
            loopId = setTimeout(peepLoop, 100);
            return;
        }

        // 設定地鼠內容
        const sign = mole.querySelector('.mole-sign');
        const body = mole.querySelector('.mole-body');
        sign.className = 'mole-sign';
        body.innerText = '🐹'; // 改為倉鼠

        const rnd = Math.random();
        if (rnd < 0.4) {
            mole.dataset.type = 'correct';
            sign.innerText = currentCorrectLetter;
        } else if (rnd < 0.8) {
            mole.dataset.type = 'wrong';
            const wrongKeys = ['A','B','C','D'].filter(k => k !== currentCorrectLetter);
            sign.innerText = wrongKeys[Math.floor(Math.random() * wrongKeys.length)];
        } else {
            mole.dataset.type = 'trash';
            sign.innerText = trashItems[Math.floor(Math.random() * trashItems.length)];
            sign.classList.add('trash');
        }

        mole.classList.add('up');
        
        const time = Math.random() * (MAX_PEEP - MIN_PEEP) + MIN_PEEP;
        mole.timer = setTimeout(() => {
            if (!mole.classList.contains('hit')) mole.classList.remove('up');
        }, time);

        loopId = setTimeout(peepLoop, POPUP_INTERVAL);
    }

    function checkHit(x, y) {
        // 尋找最近且冒出的地鼠
        let target = null;
        let minDesc = Infinity;

        moles.forEach(mole => {
            if (!mole.classList.contains('up') || mole.classList.contains('hit')) return;
            
            const rect = mole.getBoundingClientRect();
            const centerX = rect.left + rect.width / 2;
            const centerY = rect.top + rect.height / 2;
            const dist = Math.hypot(x - centerX, y - centerY);

            if (dist < HIT_RADIUS && dist < minDesc) {
                minDesc = dist;
                target = mole;
            }
        });

        if (target) {
            const type = target.dataset.type;
            target.classList.add('hit');
            target.classList.remove('up');

            if (type === 'correct') {
                playSound('coin');
                showPopup('⭕ GOOD!', '#22c55e');
                isPaused = true;
                setTimeout(() => {
                    currentQIndex++;
                    if (currentQIndex < gameQuestions.length) loadLevel(currentQIndex);
                    else gameWin();
                }, 1000);
            } else {
                playSound('over');
                showPopup('❌ MISS!', '#ef4444');
                document.getElementById('main-container').classList.add('shake');
                setTimeout(() => document.getElementById('main-container').classList.remove('shake'), 500);
                // 懲罰：時間增加 5 秒? 或者單純重試。這裡選擇暫停一下重試。
                isPaused = true;
                setTimeout(() => loadLevel(currentQIndex), 1500);
            }
        }
    }

    function gameWin() {
        gameState = 'FINISHED';
        clearInterval(timerInterval);
        bgm.pause();
        if (isMusicOn) vicBgm.play().catch(()=>{});

        // 顯示結算
        const finalTime = document.getElementById('timer-text').innerText;
        document.getElementById('final-time').innerText = finalTime;
        document.getElementById('screen-finish').classList.remove('hidden');
        
        // 施放煙火
        startFireworks();
    }

    // ------------------------------------
    // 輔助功能
    // ------------------------------------
    function showPopup(text, color) {
        const el = document.getElementById('msg-popup');
        el.innerText = text;
        el.style.color = color;
        el.style.transform = 'translate(-50%, -50%) scale(1.2)';
        setTimeout(() => el.style.transform = 'translate(-50%, -50%) scale(0)', 800);
    }

    function toggleAudio() {
        isMusicOn = !isMusicOn;
        document.getElementById('music-toggle').innerText = isMusicOn ? "🎵 BGM: ON" : "🎵 BGM: OFF";
        if (isMusicOn) {
            if (gameState === 'PLAYING') bgm.play();
        } else {
            bgm.pause();
            vicBgm.pause();
        }
    }

    function playSound(name) {
        if (!isMusicOn) return;
        const audio = name === 'coin' ? coinSfx : overSfx;
        audio.currentTime = 0;
        audio.play().catch(()=>{});
    }

    // ------------------------------------
    // 簡易煙火系統 (Canvas)
    // ------------------------------------
    function startFireworks() {
        const canvas = document.getElementById('fireworks-canvas');
        const ctx = canvas.getContext('2d');
        canvas.width = canvas.offsetWidth;
        canvas.height = canvas.offsetHeight;
        
        let particles = [];
        const colors = ['#f43f5e', '#3b82f6', '#10b981', '#fbbf24', '#a855f7'];

        function createParticle(x, y) {
            const count = 30;
            for (let i = 0; i < count; i++) {
                particles.push({
                    x: x, y: y,
                    vx: (Math.random() - 0.5) * 10,
                    vy: (Math.random() - 0.5) * 10,
                    alpha: 1,
                    color: colors[Math.floor(Math.random() * colors.length)]
                });
            }
        }

        // 自動施放循環
        const fwInterval = setInterval(() => {
            createParticle(Math.random() * canvas.width, Math.random() * canvas.height * 0.5);
        }, 800);

        function loop() {
            if (gameState !== 'FINISHED') {
                clearInterval(fwInterval);
                ctx.clearRect(0, 0, canvas.width, canvas.height);
                return;
            }
            
            ctx.globalCompositeOperation = 'destination-out';
            ctx.fillStyle = 'rgba(0, 0, 0, 0.1)';
            ctx.fillRect(0, 0, canvas.width, canvas.height);
            ctx.globalCompositeOperation = 'lighter';

            for (let i = particles.length - 1; i >= 0; i--) {
                let p = particles[i];
                p.x += p.vx;
                p.y += p.vy;
                p.vy += 0.2; // gravity
                p.alpha -= 0.02;
                
                ctx.fillStyle = p.color;
                ctx.globalAlpha = p.alpha;
                ctx.beginPath();
                ctx.arc(p.x, p.y, 4, 0, Math.PI * 2);
                ctx.fill();

                if (p.alpha <= 0) particles.splice(i, 1);
            }
            requestAnimationFrame(loop);
        }
        loop();
    }

</script>
</body>
</html>
