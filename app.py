import csv
import io
import json
import re
import time
from urllib.parse import quote

import requests
from bs4 import BeautifulSoup
from flask import Flask, jsonify, request, Response

app = Flask(__name__)
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0 Safari/537.36"

PAGE = """<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>豆瓣片单导出</title><style>
*{box-sizing:border-box}body{margin:0;background:#f5f5f2;color:#242424;font:16px -apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif}
main{max-width:680px;margin:42px auto;padding:24px}h1{font-size:26px;margin:0 0 8px}p{color:#666;line-height:1.6}
.panel{background:white;border:1px solid #e8e8e2;border-radius:16px;padding:20px;margin-top:22px}
label{display:block;font-weight:600;margin:0 0 8px}input,select,button{width:100%;font:inherit;border-radius:10px;padding:13px;border:1px solid #d5d5cf;background:#fff}
input{font-size:18px;min-height:50px;outline-offset:2px}select{margin-top:8px}button{background:#1f6b50;color:white;border:0;font-weight:650;margin-top:16px;min-height:50px}
button:disabled{opacity:.55}#status{white-space:pre-wrap;margin-top:14px;color:#444;font-size:14px}.hint{font-size:13px;color:#777;margin-top:12px}
</style></head><body><main><h1>豆瓣片单导出</h1><p>输入公开的豆瓣用户 ID，提取「想看」或「看过」电影，并导出 CSV、Excel 可打开的表格。</p>
<div class="panel"><label for="uid">豆瓣用户 ID</label><input id="uid" type="text" inputmode="text" autocomplete="off" autocapitalize="off" spellcheck="false" placeholder="例如：你的个人主页数字或字母 ID">
<label for="kind" style="margin-top:18px">片单类型</label><select id="kind"><option value="wish">想看</option><option value="collect">看过</option><option value="both">想看 + 看过</option></select>
<button id="go" type="button">提取并导出 CSV</button><div id="status" role="status"></div>
<div class="hint">仅读取公开片单，不需要提供豆瓣密码。若豆瓣限制访问，页面会显示原因。</div></div></main>
<script>
const input=document.getElementById('uid'), go=document.getElementById('go'), status=document.getElementById('status');
go.addEventListener('click',async function(){const uid=input.value.trim();if(!uid){status.textContent='请先输入豆瓣用户 ID';input.focus();return}
go.disabled=true;go.textContent='正在提取…';status.textContent='已连接，正在读取豆瓣片单。列表较长时可能需要一两分钟，请不要关闭页面。';
try{const r=await fetch('/api/export',{method:'POST',headers:{'Content-Type':'application/json','Accept':'application/json'},cache:'no-store',body:JSON.stringify({uid,kind:document.getElementById('kind').value})});const raw=await r.text();let data;try{data=JSON.parse(raw)}catch(_){throw new Error('服务器返回了非 JSON 内容（HTTP '+r.status+'）。请稍后重试。')}if(!r.ok)throw new Error(data.error||('服务器错误 HTTP '+r.status));
if(!data.items.length)throw new Error('没有读取到影片。请确认 ID 正确且片单公开，或稍后重试。');
const cols=['片单','电影名','原名','年份','导演','豆瓣评分','个人评分','标记日期','短评','豆瓣链接'];
const esc=v=>'"'+String(v??'').replace(/"/g,'""')+'"';
const rows=[cols.map(esc).join(','),...data.items.map(x=>[x.list,x.title,x.original_title,x.year,x.director,x.rating,x.user_rating,x.date,x.comment,x.url].map(esc).join(','))];
const blob=new Blob(['\ufeff'+rows.join('\r\n')],{type:'text/csv;charset=utf-8;'});const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download='douban-'+uid+'-movies.csv';document.body.appendChild(a);a.click();a.remove();URL.revokeObjectURL(url);
status.textContent='完成：导出 '+data.items.length+' 部影片。';
}catch(e){status.textContent='提取失败：'+e.message}finally{go.disabled=false;go.textContent='提取并导出 CSV'}});
</script></body></html>"""

def clean(s):
    return re.sub(r"\s+", " ", s or "").strip()

def fetch_list(uid, kind, label):
    session = requests.Session()
    session.headers.update({"User-Agent": UA, "Referer": "https://movie.douban.com/"})
    items, seen = [], set()
    for start in range(0, 5000, 15):
        url = f"https://movie.douban.com/people/{quote(uid)}/{kind}?start={start}&sort=time&rating=all&filter=all&mode=list"
        try:
            resp = session.get(url, timeout=20)
        except requests.RequestException as exc:
            raise RuntimeError(f"访问豆瓣失败：{exc}")
        if resp.status_code in (403, 429):
            raise RuntimeError("豆瓣暂时限制了访问（HTTP %s），请稍后再试。" % resp.status_code)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        if soup.select_one(".captcha, #captcha, .account-form"):
            raise RuntimeError("豆瓣要求验证或登录，当前无法自动读取该片单。")
        cards = soup.select("li.subject-item, .grid-view li, li.item")
        if not cards:
            if start == 0 and ("登录" in soup.title.get_text() if soup.title else False):
                raise RuntimeError("该片单需要登录或不是公开片单。")
            break
        for card in cards:
            link = card.select_one("a[href*='/subject/']")
            if not link: continue
            href = link.get("href", "").split("?")[0]
            if href in seen: continue
            seen.add(href)
            title_node = card.select_one("h2 a")
            title = clean(title_node.get_text(" ", strip=True) if title_node else link.get_text(" ", strip=True))
            title = re.sub(r"\s*/\s*", " / ", title)
            info_node = card.select_one(".pub, .intro")
            info = clean(info_node.get_text(" ", strip=True) if info_node else "")
            year_match = re.search(r"(?<!\d)(\d{4})(?!\d)", info)
            directors = ""
            dm = re.search(r"导演[:：]\s*([^/]+)", info)
            if dm: directors = clean(dm.group(1))
            rating_node = card.select_one(".rating_nums")
            user_rating_node = card.select_one(".date")
            comment_node = card.select_one(".comment")
            items.append({"list":label,"title":title,"original_title":"","year":year_match.group(1) if year_match else "",
                "director":directors,"rating":clean(rating_node.get_text()) if rating_node else "",
                "user_rating":"","date":clean(user_rating_node.get_text()) if user_rating_node else "",
                "comment":clean(comment_node.get_text()) if comment_node else "","url":href})
        if len(cards) < 15: break
        time.sleep(0.35)
    return items

@app.get("/")
def index():
    return Response(PAGE, mimetype="text/html; charset=utf-8")

@app.get("/healthz")
def health():
    return jsonify(ok=True)

@app.post("/api/export")
def export():
    data = request.get_json(silent=True) or {}
    uid = clean(data.get("uid"))
    kind = data.get("kind", "wish")
    if not uid or not re.fullmatch(r"[A-Za-z0-9_-]{1,64}", uid):
        return jsonify(error="用户 ID 格式不正确。"), 400
    if kind not in ("wish", "collect", "both"):
        return jsonify(error="片单类型无效。"), 400
    try:
        results = []
        if kind in ("wish", "both"): results += fetch_list(uid, "wish", "想看")
        if kind in ("collect", "both"): results += fetch_list(uid, "collect", "看过")
        return jsonify(items=results)
    except Exception as exc:
        return jsonify(error=str(exc)), 502

if __name__ == "__main__":
    import os
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "10000")))
