import os
import io
import re
import sqlite3
import threading
from datetime import datetime
import requests
import pytchat
from openpyxl import Workbook
from fastapi import FastAPI, Request
from fastapi.responses import HTMLResponse, StreamingResponse

# Railway Volume 연결 시 /data/live_commerce.db 사용, 로컬 실행 시 현재 폴더 사용
DATA_DIR = os.getenv("RAILWAY_VOLUME_MOUNT_PATH", ".")
DB_PATH = os.path.join(DATA_DIR, "live_commerce.db")


app = FastAPI()

# ==============================================================================
# [1. 필수 설정 영역] 본인 정보에 맞게 수정하세요
# ==============================================================================
BANK_ACCOUNT_INFO = "국민은행 123456-01-123456 (예금주: 홍길동)"

# 입금 완료 알림톡/문자 발송 설정 (솔라피 등 연동 시 실제 키 입력)
ALIMTALK_ENABLED = False
ALIMTALK_API_URL = "https://solapi.com"
ALIMTALK_API_KEY = "YOUR_SOLAPI_API_KEY"
SENDER_PHONE = "01012345678"
# ==============================================================================

is_broadcasting = False
current_video_id = ""
DB_PATH = "live_commerce.db"


# ------------------------------------------------------------------------------
# [2. 데이터베이스 초기화] SQLite 파일 DB 자동 생성
# ------------------------------------------------------------------------------
def init_db():
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS products (
            item_no TEXT PRIMARY KEY,
            price INTEGER
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS orders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            youtube_nick TEXT,
            kakao_user_id TEXT,
            phone TEXT,
            depositor_name TEXT,
            address TEXT,
            item_no TEXT,
            qty INTEGER,
            total_price INTEGER,
            status TEXT DEFAULT '미입금',
            created_at TEXT
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS customers (
            youtube_nick TEXT PRIMARY KEY,
            kakao_user_id TEXT,
            phone TEXT,
            depositor_name TEXT,
            address TEXT
        )
    """)
    conn.commit()
    conn.close()


init_db()


# ------------------------------------------------------------------------------
# [3. 셀러용 핸드폰 리모컨 대시보드] 주소: https://내도메인/mobile
# ------------------------------------------------------------------------------
@app.get("/mobile", response_class=HTMLResponse)
async def mobile_dashboard():
    return """
    <!DOCTYPE html>
    <html lang="ko">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>라이브 자동주문 셀러 리모컨</title>
        <style>
            body { font-family: -apple-system, BlinkMacSystemFont, sans-serif; padding: 14px; background: #f2f4f7; margin: 0; }
            .card { background: #fff; padding: 16px; border-radius: 14px; margin-bottom: 14px; box-shadow: 0 2px 8px rgba(0,0,0,0.06); }
            h3 { margin: 0 0 10px 0; font-size: 17px; color: #111; }
            input, button { width: 100%; padding: 12px; margin-top: 8px; border-radius: 10px; border: 1px solid #ddd; font-size: 15px; box-sizing: border-box; }
            button { background: #ff0033; color: #fff; font-weight: bold; border: none; cursor: pointer; }
            button.stop { background: #666; }
            button.mic { background: #1a1a1a; }
            button.sub { background: #0066ff; }
            button.excel { background: #107c41; }
            .row { display: flex; gap: 8px; }
            .log { font-size: 13px; color: #333; margin-top: 10px; white-space: pre-line; background: #f8f9fa; padding: 10px; border-radius: 8px; line-height: 1.5; }
        </style>
    </head>
    <body>
        <div class="card">
            <h3>📺 1. 유튜브 라이브 채팅 연결</h3>
            <input type="text" id="videoId" placeholder="유튜브 영상 ID 또는 라이브 URL 입력">
            <div class="row">
                <button onclick="startBroadcast()">수집 시작</button>
                <button class="stop" onclick="stopBroadcast()">수집 중지</button>
            </div>
            <div id="statusLog" class="log">대기 중...</div>
        </div>

        <div class="card">
            <h3>🎙️ 2. 상품 가격 자동/수동 등록</h3>
            <button class="mic" onclick="startVoice()">🎙️ 음성인식 켜기 ("1번 10만원")</button>
            <div class="row" style="margin-top:8px;">
                <input type="text" id="manualNo" placeholder="번호 (예: 1번)">
                <input type="number" id="manualPrice" placeholder="가격 (예: 100000)">
            </div>
            <button class="sub" onclick="addManualProduct()">수동 가격 등록</button>
            <div id="voiceLog" class="log">음성 또는 수동으로 상품 가격을 등록하세요.</div>
        </div>

        <div class="card">
            <h3>📦 3. 실시간 주문 현황 & 송장 엑셀 출력</h3>
            <div class="row">
                <button class="sub" onclick="loadOrders()">🔄 새로고침</button>
                <button class="excel" onclick="downloadExcel()">📥 입금완료 송장 엑셀</button>
            </div>
            <div id="orderLog" class="log">불러오는 중...</div>
        </div>

        <script>
            function extractVideoId(input) {
                const match = input.match(/(?:v=|\\/live\\/|youtu\\.be\\/)([a-zA-Z0-9_-]{11})/);
                return match ? match[1] : input.trim();
            }

            async function startBroadcast() {
                const raw = document.getElementById('videoId').value;
                const vid = extractVideoId(raw);
                if (!vid) return alert("유튜브 라이브 ID 또는 주소를 입력하세요!");
                const res = await fetch('/api/start-chat?video_id=' + vid, { method: 'POST' });
                const data = await res.json();
                document.getElementById('statusLog').innerText = data.message;
            }

            async function stopBroadcast() {
                const res = await fetch('/api/stop-chat', { method: 'POST' });
                const data = await res.json();
                document.getElementById('statusLog').innerText = data.message;
            }

            async function addManualProduct() {
                const no = document.getElementById('manualNo').value.trim();
                const price = document.getElementById('manualPrice').value.trim();
                if (!no || !price) return alert("상품번호와 가격을 모두 입력하세요.");
                const res = await fetch('/api/product-manual', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ item_no: no, price: parseInt(price) })
                });
                const data = await res.json();
                document.getElementById('voiceLog').innerText = "✅ " + data.message;
                loadOrders();
            }

            function startVoice() {
                const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
                if (!SpeechRecognition) return alert("크롬 또는 사파리 브라우저를 사용해 주세요.");
                
                const recognition = new SpeechRecognition();
                recognition.lang = 'ko-KR';
                recognition.continuous = true;
                recognition.interimResults = false;

                recognition.onresult = async (event) => {
                    const text = event.results[event.results.length - 1][0].transcript;
                    document.getElementById('voiceLog').innerText = "🗣️ 인식된 말: " + text;
                    
                    const res = await fetch('/api/voice-text', {
                        method: 'POST',
                        headers: { 'Content-Type': 'application/json' },
                        body: JSON.stringify({ text: text })
                    });
                    const data = await res.json();
                    if (data.registered) {
                        document.getElementById('voiceLog').innerText += "\\n✅ " + data.registered;
                        loadOrders();
                    }
                };
                recognition.onend = () => recognition.start();
                recognition.start();
                document.getElementById('voiceLog').innerText = "🎙️ 듣는 중... 방송 중 '1번 5만원'처럼 말씀하세요.";
            }

            async function loadOrders() {
                const res = await fetch('/api/summary');
                const data = await res.json();
                document.getElementById('orderLog').innerText = data.summary;
            }

            function downloadExcel() {
                window.location.href = '/api/export-excel';
            }

            loadOrders();
            setInterval(loadOrders, 10000);
        </script>
    </body>
    </html>
    """


# ------------------------------------------------------------------------------
# [4. 상품 가격 등록 API] 음성 인식 + 수동 등록
# ------------------------------------------------------------------------------
@app.post("/api/voice-text")
async def process_voice_text(request: Request):
    data = await request.json()
    text = data.get("text", "")
    pattern = re.compile(r"(\d+)\s*번.*?(\d+(?:만|천)?\s*\d*천?)\s*원")
    match = pattern.search(text)

    if match:
        item_no = f"{match.group(1)}번"
        price_str = match.group(2).replace(" ", "")
        if "만" in price_str:
            parts = price_str.split("만")
            price = int(parts[0]) * 10000 + int((parts[1].replace("천", "000") if parts[1] else "0") or 0)
        else:
            price = int(price_str.replace("천", "000"))

        save_product(item_no, price)
        return {"registered": f"{item_no} -> {price:,}원 자동 등록 완료!"}
    return {"registered": None}


@app.post("/api/product-manual")
async def add_product_manual(request: Request):
    data = await request.json()
    item_no = data["item_no"] if data["item_no"].endswith("번") else f"{data['item_no']}번"
    price = int(data["price"])
    save_product(item_no, price)
    return {"message": f"{item_no} -> {price:,}원 수동 등록 완료!"}


def save_product(item_no: str, price: int):
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
