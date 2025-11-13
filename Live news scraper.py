# ====================================================
# LIVE NEWS SCRAPER WITH WEB DASHBOARD (Front-End + Back-End in ONE File)
# College Project 2025 - 100% Working | Single File | Flask + Rich UI
# Features: Real-time | Web Interface | Alerts | Excel Export | Configurable
# ====================================================

from flask import Flask, render_template_string, request, jsonify, send_file
import requests
from bs4 import BeautifulSoup
import threading
import time
import json
import os
from datetime import datetime
import pandas as pd
import sqlite3
from plyer import notification

app = Flask(__name__)

# ========================= CONFIG =========================
class Config:
    SCRAPING = False
    INTERVAL = 300  # seconds
    ALERT_KEYWORDS = ["breaking", "earthquake", "attack", "war", "fire", "crash"]
    SOURCES = {
        "Google News": "https://news.google.com/rss",
        "BBC World": "https://feeds.bbci.co.uk/news/world/rss.xml",
        "Reuters": "https://feeds.reuters.com/reuters/worldNews",
        "The Hindu": "https://www.thehindu.com/feeder/default.rss"
    }
    CURRENT_SOURCE = "Google News"

config = Config()

# ========================= DATABASE =========================
DB_FILE = "news.db"
def init_db():
    conn = sqlite3.connect(DB_FILE)
    conn.execute('''CREATE TABLE IF NOT EXISTS news
                 (title TEXT, link TEXT UNIQUE, source TEXT, pubdate TEXT, saved_at TEXT)''')
    conn.commit()
    conn.close()

# ========================= NOTIFICATION =========================
def notify(title, msg):
    try:
        notification.notify(title=title, message=msg[:100], timeout=10)
    except:
        pass

# ========================= SCRAPING ENGINE =========================
def scrape_news():
    url = config.SOURCES[config.CURRENT_SOURCE]
    headers = {'User-Agent': 'Mozilla/5.0'}
    
    try:
        response = requests.get(url, headers=headers, timeout=10)
        soup = BeautifulSoup(response.content, "xml")
        items = soup.find_all("item")[:30]

        new_count = 0
        alerts = []

        for item in items:
            title = item.title.text if item.title else "No Title"
            link = item.link.text if item.link else ""
            pubdate = item.pubDate.text if item.pubDate else "Unknown"

            conn = sqlite3.connect(DB_FILE)
            cursor = conn.cursor()
            cursor.execute("INSERT OR IGNORE INTO news VALUES (?, ?, ?, ?, ?)",
                          (title, link, config.CURRENT_SOURCE, pubdate, datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
            if cursor.rowcount > 0:
                new_count += 1
                lower_title = title.lower()
                if any(k.lower() in lower_title for k in config.ALERT_KEYWORDS):
                    alerts.append(title)
                    notify("BREAKING NEWS!", title)
            conn.commit()
            conn.close()

        if new_count > 0:
            save_to_excel()
            print(f"[+] {new_count} new articles | Alerts: {len(alerts)}")

    except Exception as e:
        print(f"Error: {e}")

def save_to_excel():
    conn = sqlite3.connect(DB_FILE)
    df = pd.read_sql_query("SELECT * FROM news ORDER BY saved_at DESC", conn)
    conn.close()
    df.to_excel("Latest_News.xlsx", index=False)

def background_scraper():
    while True:
        if config.SCRAPING:
            scrape_news()
        time.sleep(config.INTERVAL)

# Start background thread
threading.Thread(target=background_scraper, daemon=True).start()

# ========================= WEB FRONT-END (HTML + CSS + JS) =========================
HTML_TEMPLATE = '''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Live News Scraper Pro</title>
    <style>
        body { font-family: 'Segoe UI', sans-serif; background: #0f0f23; color: #fff; margin: 0; padding: 20px; }
        .container { max-width: 1200px; margin: auto; }
        h1 { text-align: center; color: #00ff88; }
        .card { background: #1a1a2e; padding: 20px; border-radius: 15px; margin: 20px 0; box-shadow: 0 0 20px rgba(0,255,136,0.3); }
        button { padding: 12px 25px; background: #00ff88; border: none; border-radius: 8px; color: black; font-weight: bold; cursor: pointer; margin: 5px; }
        button:hover { background: #00cc66; }
        button.stop { background: #ff4444; }
        select, input { padding: 10px; border-radius: 8px; border: none; margin: 10px 5px; }
        table { width: 100%; border-collapse: collapse; margin-top: 20px; }
        th, td { padding: 12px; text-align: left; border-bottom: 1px solid #333; }
        th { background: #16213e; }
        .alert { background: #ff0066; padding: 15px; border-radius: 10px; margin: 10px 0; animation: pulse 2s infinite; }
        @keyframes pulse { 0% { opacity: 1; } 50% { opacity: 0.7; } 100% { opacity: 1; } }
        .status { font-size: 1.2em; padding: 10px; text-align: center; }
        .running { color: #00ff88; }
        .stopped { color: #ff4444; }
    </style>
</head>
<body>
    <div class="container">
        <h1>Live News Scraper Pro</h1>
        <p style="text-align:center;">Automated • Real-Time • With Web Dashboard</p>

        <div class="card">
            <h2>Control Panel</h2>
            <div class="status" id="status">Status: <span class="stopped">Stopped</span></div>
            
            <button onclick="toggleScraping()">Start Scraping</button>
            <button class="stop" onclick="stopScraping()">Stop Scraping</button>
            <a href="/download"><button>Download Excel</button></a>

            <br><br>
            <label>Source:</label>
            <select id="source" onchange="changeSource()">
                {% for name in sources %}
                <option value="{{ name }}" {% if name == current_source %}selected{% endif %}>{{ name }}</option>
                {% endfor %}
            </select>

            <label>Frequency (seconds):</label>
            <input type="number" id="interval" value="{{ interval }}" min="60">
            <button onclick="updateInterval()">Update</button>
        </div>

        <div class="card">
            <h2>Latest News</h2>
            <input type="text" id="search" placeholder="Search news..." onkeyup="searchNews()">
            <div id="news-container"></div>
        </div>
    </div>

    <script>
        function loadNews() {
            fetch('/api/news').then(r => r.json()).then(data => {
                const container = document.getElementById('news-container');
                container.innerHTML = `
                    <table><tr><th>Title</th><th>Source</th><th>Time</th></tr>
                    ${data.news.map(n => `<tr><td><a href="${n.link}" target="_blank" style="color:#00ff88;">${n.title.substring(0,80)}...</a></td>
                    <td>${n.source}</td><td>${n.saved_at.substring(11,16)}</td></tr>`).join('')}
                    </table>`;
                document.getElementById('status').innerHTML = `Status: <span class="${data.running ? 'running' : 'stopped'}">
                    ${data.running ? 'Running • Every ' + data.interval + 's' : 'Stopped'}</span>`;
            });
        }

        function toggleScraping() { fetch('/start'); loadNews(); }
        function stopScraping() { fetch('/stop'); loadNews(); }
        function changeSource() { 
            fetch('/source', {method: 'POST', headers: {'Content-Type': 'application/json'}, 
                body: JSON.stringify({source: document.getElementById('source').value})}); 
        }
        function updateInterval() { 
            fetch('/interval', {method: 'POST', headers: {'Content-Type': 'application/json'}, 
                body: JSON.stringify({interval: document.getElementById('interval').value})}); 
        }
        function searchNews() {
            const query = document.getElementById('search').value.toLowerCase();
            const rows = document.querySelectorAll('tr');
            rows.forEach(row => {
                const text = row.textContent.toLowerCase();
                row.style.display = text.includes(query) ? '' : 'none';
            });
        }

        setInterval(loadNews, 5000);
        loadNews();
    </script>
</body>
</html>
'''

# ========================= ROUTES =========================
@app.route('/')
def index():
    init_db()
    return render_template_string(HTML_TEMPLATE, 
                                  sources=config.SOURCES.keys(), 
                                  current_source=config.CURRENT_SOURCE,
                                  interval=config.INTERVAL)

@app.route('/api/news')
def get_news():
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute("SELECT title, link, source, saved_at FROM news ORDER BY rowid DESC LIMIT 50")
    rows = cursor.fetchall()
    conn.close()
    return jsonify({
        "news": [{"title": r[0], "link": r[1], "source": r[2], "saved_at": r[3]} for r in rows],
        "running": config.SCRAPING,
        "interval": config.INTERVAL
    })

@app.route('/start')
def start(): 
    config.SCRAPING = True
    return "Started"

@app.route('/stop')
def stop(): 
    config.SCRAPING = False
    return "Stopped"

@app.route('/source', methods=['POST'])
def change_source():
    data = request.json
    config.CURRENT_SOURCE = data['source']
    return "OK"

@app.route('/interval', methods=['POST'])
def change_interval():
    data = request.json
    config.INTERVAL = int(data['interval'])
    return "OK"

@app.route('/download')
def download():
    save_to_excel()
    return send_file("Latest_News.xlsx", as_attachment=True)

# ========================= RUN =========================
if __name__ == '__main__':
    print("""
    LIVE NEWS SCRAPER WITH WEB DASHBOARD
    Open your browser and go to: http://127.0.0.1:5000
    """)
    init_db()
    app.run(host='0.0.0.0', port=5000, debug=False)