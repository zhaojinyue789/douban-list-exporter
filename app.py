import csv
import io
import json
import re
import secrets
import time
from urllib.parse import quote

import requests
from bs4 import BeautifulSoup
from flask import Flask, jsonify, request, Response

app = Flask(__name__)
DOWNLOADS = {}
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0 Safari/537.36"

PAGE = """<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>豆瓣片单导出</title><style>
*{box-sizing:border-box}body{margin:0;background:#f5f5f2;color:#242424;font:16px -apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif}
main{max-width:680px;margin:42px auto;padding:24px}h1{font-size:26px;margin:0 0 8px}p{color:#666;line-height:1.6}
.panel{background:white;border:1px solid #e8e8e2;border-radius:16px;padding:20px;margin-top:22px}
label{display:block;font-weight:600;margin:0 0 8px}input,select,button{width:100%;font:inherit;border-radius:10px;padding:13px;border:1px solid #d5d5cf;background:#fff}
input{font-size:18px;min-height:50px;outline-offset:2px}select{margin-top:8px}button{background:#1f6b50;color:white;border:0;font-weight:650;margin-top:16px;min-height:50px}
button:disabled{opacity:.72;cursor:wait}button .spinner{display:inline-block;width:16px;height:16px;margin-right:9px;vertical-align:-3px;border:2px solid rgba(255,255,255,.4);border-top-color:#fff;border-radius:50%;animation:spin .75s linear infinite}@keyframes spin{to{transform:rotate(360deg)}}#status{white-space:pre-wrap;margin-top:14px;padding:12px;border-radius:10px;background:#f3f5f2;color:#444;font-size:14px;line-height:1.65;min-height:1.6em}#status.done{background:#eaf5ee;color:#175b37}#status.loading{background:#eaf1ff;color:#174b8a;border-left:4px solid #3478d4}#status.error{background:#fff0ed;color:#9b2c1f}.hint{font-size:13px;color:#777;margin-top:12px}#viewFile{display:none;width:100%;margin-top:10px;background:#fff;color:#1f6b50;border:1px solid #1f6b50}#preview{display:none;margin-top:16px;max-height:65vh;overflow:auto;border:1px solid #e5e5df;border-radius:10px}#preview table{border-collapse:collapse;width:100%;font-size:13px;background:#fff}#preview th,#preview td{padding:9px 10px;border-bottom:1px solid #eee;text-align:left;white-space:nowrap}#preview th{position:sticky;top:0;background:#f3f5f2}
</style></head><body><main><h1>豆瓣片单导出</h1><p>输入公开的豆瓣用户 ID，提取「想看」或「看过」电影，并导出 CSV、Excel 可打开的表格。</p>
<div class="panel"><form id="exportForm" method="post" action="/export"><label for="uid">豆瓣用户 ID</label><input id="uid" name="uid" type="text" inputmode="text" autocomplete="off" autocapitalize="off" spellcheck="false" required placeholder="例如：你的个人主页数字或字母 ID">
<label for="kind" style="margin-top:18px">片单类型</label><select id="kind" name="kind"><option value="wish">想看</option><option value="collect">看过</option><option value="both">想看 + 看过</option></select>
<button id="go" type="submit">提取并导出 CSV</button></form>
<div id="status" role="status" aria-live="polite"></div><button id="downloadFile" type="button" style="display:none">下载 CSV 文件</button><button id="viewFile" type="button">一键查看刚刚导出的片单</button><div id="preview"></div>
<div class="hint">仅读取公开片单，不需要提供豆瓣密码。提取完成后才会开始下载；请保持页面打开。</div></div></main>
<script>
(function(){
  var form=document.getElementById('exportForm');
  var button=document.getElementById('go');
  var status=document.getElementById('status');
  var viewFile=document.getElementById('viewFile');
  var preview=document.getElementById('preview');
  var downloadFile=document.getElementById('downloadFile');
  var previewReady=false, downloadToken='', filename='';
  var headers=['片单','电影名','原名','年份','导演','豆瓣评分','个人评分','标记日期','短评','豆瓣链接'];
  var keys=['list','title','original_title','year','director','rating','user_rating','date','comment','url'];
  form.addEventListener('submit', async function(event){
    event.preventDefault();
    if(!form.reportValidity()) return;
    button.disabled=true;
    button.innerHTML='<span class="spinner" aria-hidden="true"></span>正在提取，请稍候…';
    status.className='loading';
    status.textContent='正在连接服务，准备读取豆瓣片单…';
    downloadFile.style.display='none';
    viewFile.style.display='none';
    preview.style.display='none';
    previewReady=false;
    var seconds=0;
    var ticker=setInterval(function(){
      seconds+=1;
      status.textContent='正在读取豆瓣片单，已等待 '+seconds+' 秒。影片较多时可能需要一两分钟，请保持页面打开。';
    },1000);
    try{
      var response=await fetch('/api/export',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({uid:form.elements.uid.value.trim(),kind:form.elements.kind.value}),credentials:'same-origin'});
      var data=await response.json().catch(function(){return {};});
      if(!response.ok) throw new Error(data.error || '服务器返回错误：'+response.status);
      if(!Array.isArray(data.items)||!data.items.length) throw new Error('没有读取到影片，请确认 ID 正确且片单公开。');
      var rows=[headers].concat(data.items.map(function(item){return keys.map(function(key){return item[key] == null ? '' : String(item[key]);});}));
      downloadToken=data.download_token || '';\n      if(!downloadToken) throw new Error('服务器没有生成下载文件，请重试。');
      var uid=form.elements.uid.value.trim().replace(/[^A-Za-z0-9_-]/g,'');
      filename='豆瓣-'+uid+'-movies.csv';
      renderPreview(rows);
      previewReady=true;
      downloadFile.style.display='block';
      viewFile.style.display='block';
      status.className='done';
      status.textContent='✓ 提取完成，共 '+data.items.length+' 部电影。点击「下载 CSV 文件」保存，或直接查看片单。';
    }catch(error){
      status.className='error';
      status.textContent='提取失败：'+(error && error.message ? error.message : '网络连接中断')+'。请检查网络后重试。';
    }finally{
      clearInterval(ticker);
      button.disabled=false;
      button.textContent='提取并导出 CSV';
    }
  });
  function csvEscape(value){
    var s=String(value == null ? '' : value);
    return /[",\r\n]/.test(s) ? '"'+s.replace(/"/g,'""')+'"' : s;
  }
  downloadFile.addEventListener('click',function(){
    if(!downloadToken) return;
    status.className='loading';
    status.textContent='正在交给必应浏览器下载文件…';
    window.location.href='/download/'+encodeURIComponent(downloadToken);
    setTimeout(function(){status.className='done';status.textContent='已向浏览器发起下载：'+filename+'。请查看浏览器下载提示或下载列表。';},1200);
  });
  viewFile.addEventListener('click',function(){
    if(!previewReady) return;
    preview.style.display=preview.style.display==='block'?'none':'block';
    viewFile.textContent=preview.style.display==='block'?'收起片单':'一键查看刚刚导出的片单';
    if(preview.style.display==='block') preview.scrollIntoView({behavior:'smooth',block:'start'});
  });
  function renderPreview(rows){
    var table=document.createElement('table');
    rows.forEach(function(record,index){
      var tr=document.createElement('tr');
      record.forEach(function(value){
        var cell=document.createElement(index===0?'th':'td');
        cell.textContent=value;
        tr.appendChild(cell);
      });
      table.appendChild(tr);
    });
    preview.replaceChildren(table);
  }
})();
</script>
</body></html>"""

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


@app.post("/export")
def export_csv():
    uid = clean(request.form.get("uid"))
    kind = request.form.get("kind", "wish")
    if not uid or not re.fullmatch(r"[A-Za-z0-9_-]{1,64}", uid):
        return Response("用户 ID 格式不正确，请返回上一页重试。", status=400, mimetype="text/plain; charset=utf-8")
    if kind not in ("wish", "collect", "both"):
        return Response("片单类型无效，请返回上一页重试。", status=400, mimetype="text/plain; charset=utf-8")
    try:
        results = []
        if kind in ("wish", "both"): results += fetch_list(uid, "wish", "想看")
        if kind in ("collect", "both"): results += fetch_list(uid, "collect", "看过")
        if not results:
            return Response("没有读取到影片。请确认 ID 正确且片单公开。", status=404, mimetype="text/plain; charset=utf-8")
        output = io.StringIO(newline="")
        writer = csv.writer(output)
        writer.writerow(["片单","电影名","原名","年份","导演","豆瓣评分","个人评分","标记日期","短评","豆瓣链接"])
        for x in results:
            writer.writerow([x.get(k, "") for k in ("list","title","original_title","year","director","rating","user_rating","date","comment","url")])
        filename = f"douban-{uid}-movies.csv"
        return Response("\ufeff" + output.getvalue(), mimetype="text/csv; charset=utf-8",
                        headers={"Content-Disposition": f'attachment; filename="{filename}"'})
    except Exception as exc:
        return Response("提取失败：" + str(exc), status=502, mimetype="text/plain; charset=utf-8")

@app.get("/download/<token>")
def download_file(token):
    saved = DOWNLOADS.get(token)
    if not saved or time.time() - saved["created"] > 3600:
        DOWNLOADS.pop(token, None)
        return Response("下载文件已过期，请重新提取。", status=404, mimetype="text/plain; charset=utf-8")
    return Response(saved["content"], mimetype="text/csv; charset=utf-8",
                    headers={"Content-Disposition": f'attachment; filename="{saved["filename"]}"'})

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
        output = io.StringIO(newline="")
        writer = csv.writer(output)
        writer.writerow(["片单","电影名","原名","年份","导演","豆瓣评分","个人评分","标记日期","短评","豆瓣链接"])
        for x in results:
            writer.writerow([x.get(k, "") for k in ("list","title","original_title","year","director","rating","user_rating","date","comment","url")])
        token = secrets.token_urlsafe(24)
        now = time.time()
        for old_token, saved in list(DOWNLOADS.items()):
            if now - saved["created"] > 3600:
                DOWNLOADS.pop(old_token, None)
        safe_uid = re.sub(r"[^A-Za-z0-9_-]", "", uid)
        DOWNLOADS[token] = {"content": "\ufeff" + output.getvalue(), "filename": f"douban-{safe_uid}-movies.csv", "created": now}
        return jsonify(items=results, download_token=token)
    except Exception as exc:
        return jsonify(error=str(exc)), 502

if __name__ == "__main__":
    import os
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "10000")))
