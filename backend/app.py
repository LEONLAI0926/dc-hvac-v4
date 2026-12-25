import csv
import hashlib
import hmac
import io
import os
import sys
import uuid
from urllib.parse import quote
from fastapi import FastAPI, File, HTTPException, Query, Request, UploadFile
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, RedirectResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
import openpyxl

BACKEND_DIR = os.path.dirname(os.path.abspath(__file__))
BASE_DIR = os.path.dirname(BACKEND_DIR)
STATIC_DIR = os.path.join(BASE_DIR, "static")
if BACKEND_DIR not in sys.path:
    sys.path.insert(0, BACKEND_DIR)

from engine import get_default_config, load_weather_presets, run_full_simulation
from exporter import export_full_v3_excel, export_quick_report_excel

def get_loudi_config(n_liq_per_floor: int = 48):
    import math
    cfg = get_default_config()
    cfg["project_name"] = f"华中20MW算力中心示例项目(6层×3408kW·单层{n_liq_per_floor}台液冷)"
    cfg["weather_id"] = "zhuzhou"
    n_air_per_floor = round((3408.0 - 40.0 * n_liq_per_floor) / 12.0)
    rooms, elec_rooms = [], []
    for flr in range(1, 7):
        q_liq_flr = 40.0 * n_liq_per_floor * 0.70
        q_air_it_flr = 3408.0 - q_liq_flr
        area = 1160.0
        q_air_req = q_air_it_flr + area * 30.0 / 1000.0 + area * 10.0 / 1000.0 + 0.4
        ac_m = math.ceil(q_air_req / 200.0) if q_air_req > 0 else 0
        ac_b = max(2, math.ceil(ac_m / 4.0)) if ac_m > 0 else 0
        cdu_m = math.ceil(q_liq_flr / 450.0) if q_liq_flr > 0 else 0
        cdu_b = max(1, math.ceil(cdu_m / 4.0)) if cdu_m > 0 else 0
        rooms.append({
            "floor": f"{flr}F", "name": f"{flr}F算力机房(液冷+风冷混布)", "area": area, "height": 6.5,
            "env": 30, "light": 10, "people": 4,
            "a_kw": 40, "a_n": n_liq_per_floor, "a_liq": 0.70,
            "b_kw": 12, "b_n": n_air_per_floor, "b_liq": 0.0,
            "c_kw": 0, "c_n": 0, "c_liq": 0.0,
            "ac_type": "风墙/精密空调", "ac_cap": 200, "ac_pwr": 12.5, "ac_m": ac_m, "ac_b": ac_b,
            "cdu_cap": 450, "cdu_pwr": 12.5, "cdu_m": cdu_m, "cdu_b": cdu_b,
        })
        e_q = 460.0 * 28.0 / 1000.0 + 45.0 + 152.0 + 25.0
        elec_rooms.append({
            "floor": f"{flr}F", "name": f"{flr}F高低压配电及UPS电池区", "area": 460, "env": 28,
            "tx_kw": 45, "ups_kw": 152, "fix_kw": 25.0,
            "ac_type": "机房同源末端", "ac_cap": 120, "ac_pwr": 7.5, "ac_m": math.ceil(e_q / 120.0), "ac_b": 1,
        })
    cfg["rooms"] = rooms
    cfg["elec_rooms"] = elec_rooms
    return cfg

app = FastAPI(title="数据中心暖通全耦合计算平台 V3 Web")
app.add_middleware(GZipMiddleware, minimum_size=1000)

# Optional team access password gate (set via ACCESS_PASSWORD env var)
ACCESS_PASSWORD = os.environ.get("ACCESS_PASSWORD", "").strip()
SESSION_COOKIE = "dc_hvac_v3_auth"

def _expected_token() -> str:
    return hmac.new(b"dc-hvac-v3-auth-salt-2026", ACCESS_PASSWORD.encode("utf-8"), hashlib.sha256).hexdigest()

def _is_authed(request: Request) -> bool:
    if not ACCESS_PASSWORD:
        return True
    tok = request.cookies.get(SESSION_COOKIE, "")
    return bool(tok) and hmac.compare_digest(tok, _expected_token())

LOGIN_HTML = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>授权访问验证 — 数据中心暖通全耦合计算平台 V3</title>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    min-height: 100vh; display: flex; align-items: center; justify-content: center;
    background: linear-gradient(135deg, #0f1f3d 0%, #1b365d 55%, #0d9488 100%);
    font-family: "Microsoft YaHei", "PingFang SC", sans-serif; color: #0f172a; padding: 20px;
  }
  .box {
    width: 100%; max-width: 400px; background: #fff; border-radius: 16px;
    padding: 34px 30px; box-shadow: 0 20px 50px rgba(0,0,0,0.3);
  }
  .tag {
    display: inline-block; font-size: 11px; font-weight: 700; letter-spacing: 0.08em;
    background: #ccfbf1; color: #0f766e; padding: 3px 10px; border-radius: 999px; margin-bottom: 12px;
  }
  h1 { font-size: 19px; color: #0f1f3d; line-height: 1.4; margin-bottom: 6px; }
  p.sub { font-size: 12.5px; color: #64748b; margin-bottom: 22px; }
  label { display: block; font-size: 12.5px; font-weight: 700; color: #334155; margin-bottom: 6px; }
  input[type="password"] {
    width: 100%; padding: 11px 13px; border: 1.5px solid #cbd5e1; border-radius: 9px;
    font-size: 14px; outline: none; transition: border-color 0.15s;
  }
  input[type="password"]:focus { border-color: #0d9488; box-shadow: 0 0 0 3px rgba(13,148,136,0.15); }
  button {
    width: 100%; margin-top: 16px; padding: 11px; border: none; border-radius: 9px;
    background: linear-gradient(90deg, #1b365d 0%, #0d9488 100%); color: #fff;
    font-size: 14px; font-weight: 700; cursor: pointer;
  }
  button:hover { opacity: 0.94; }
  .err { margin-top: 12px; color: #dc2626; font-size: 12.5px; font-weight: 600; min-height: 18px; }
  .foot { margin-top: 18px; text-align: center; font-size: 11.5px; color: #94a3b8; }
</style>
</head>
<body>
  <div class="box">
    <span class="tag">HVAC V3 · 授权人员专属通道</span>
    <h1>数据中心暖通负荷与<br/>六大冷源全耦合计算平台 V4</h1>
    <p class="sub">请输入团队访问密码进入 8760h 实时计算与 Excel 导出系统</p>
    <form id="loginForm">
      <label for="pwd">访问密码</label>
      <input id="pwd" type="password" placeholder="请输入授权密码" autocomplete="current-password" required autofocus />
      <button type="submit">验证并进入平台</button>
      <div id="errMsg" class="err"></div>
    </form>
    <div class="foot">支持 7 天免重复登录 · 数据全程 HTTPS 加密传输</div>
  </div>
  <script>
    document.getElementById("loginForm").addEventListener("submit", async (e) => {
      e.preventDefault();
      const err = document.getElementById("errMsg");
      err.textContent = "";
      const pwd = document.getElementById("pwd").value;
      const resp = await fetch("/api/login", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ password: pwd }),
      });
      if (resp.ok) {
        window.location.href = "/";
      } else {
        const d = await resp.json().catch(() => ({}));
        err.textContent = d.detail || "密码错误，请重试";
      }
    });
  </script>
</body>
</html>"""

@app.middleware("http")
async def auth_middleware(request: Request, call_next):
    if not ACCESS_PASSWORD:
        return await call_next(request)
    path = request.url.path
    if path in ("/login", "/api/login", "/api/logout", "/favicon.ico"):
        return await call_next(request)
    if _is_authed(request):
        return await call_next(request)
    if path.startswith("/api/"):
        return JSONResponse({"detail": "未授权访问，请先登录"}, status_code=401)
    return RedirectResponse(url="/login", status_code=302)

@app.get("/login")
def login_page(request: Request):
    if _is_authed(request):
        return RedirectResponse(url="/", status_code=302)
    return HTMLResponse(LOGIN_HTML)

@app.post("/api/login")
async def api_login(payload: dict):
    pwd = str(payload.get("password", ""))
    if ACCESS_PASSWORD and hmac.compare_digest(pwd, ACCESS_PASSWORD):
        resp = JSONResponse({"ok": True})
        resp.set_cookie(
            key=SESSION_COOKIE,
            value=_expected_token(),
            max_age=7 * 24 * 3600,
            httponly=True,
            samesite="lax",
        )
        return resp
    raise HTTPException(status_code=401, detail="访问密码错误，请重新输入")

@app.post("/api/logout")
def api_logout():
    resp = JSONResponse({"ok": True})
    resp.delete_cookie(SESSION_COOKIE)
    return resp

app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")

# In-memory registry for user-uploaded custom 8760h weather datasets
CUSTOM_WEATHERS = {}

def resolve_weather(weather_id: str) -> dict:
    if weather_id in CUSTOM_WEATHERS:
        return CUSTOM_WEATHERS[weather_id]
    presets = load_weather_presets()
    return presets.get(weather_id, presets["dongguan"])

def list_weather_meta():
    presets = load_weather_presets()
    out = []
    for k, v in presets.items():
        out.append({
            "id": k,
            "name": v["name"],
            "altitude": v["altitude"],
            "max_tdb": round(max(v["tdb"]), 1),
            "min_tdb": round(min(v["tdb"]), 1),
            "max_twb": round(max(v["twb"]), 1),
            "is_custom": False,
        })
    for k, v in CUSTOM_WEATHERS.items():
        out.append({
            "id": k,
            "name": v["name"],
            "altitude": v["altitude"],
            "max_tdb": round(max(v["tdb"]), 1),
            "min_tdb": round(min(v["tdb"]), 1),
            "max_twb": round(max(v["twb"]), 1),
            "is_custom": True,
        })
    return out

@app.get("/")
def index():
    return FileResponse(os.path.join(STATIC_DIR, "index.html"))

@app.get("/api/defaults")
def api_defaults(preset: str = Query(default="loudi_48")):
    if preset == "dongguan":
        cfg = get_default_config()
    elif preset == "loudi_78":
        cfg = get_loudi_config(78)
    else:
        cfg = get_loudi_config(48)
    w = resolve_weather(cfg["weather_id"])
    res = run_full_simulation(cfg, w)
    return JSONResponse({
        "config": cfg,
        "weather_list": list_weather_meta(),
        "result": res,
    })

@app.post("/api/calculate")
def api_calculate(cfg: dict):
    try:
        w = resolve_weather(cfg.get("weather_id", "dongguan"))
        res = run_full_simulation(cfg, w)
        return JSONResponse({"result": res})
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"计算出错: {exc}")

@app.post("/api/upload-weather")
async def api_upload_weather(
    file: UploadFile = File(...),
    city_name: str = Query(default="自定义城市"),
    altitude: float = Query(default=15.0),
):
    raw = await file.read()
    fname = (file.filename or "").lower()
    rows = []
    try:
        if fname.endswith(".xlsx") or fname.endswith(".xlsm"):
            wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True, read_only=True)
            if "逐时气象参数" in wb.sheetnames:
                # China Meteorological Administration standard TMY workbook (e.g. 株洲.xlsx)
                if "封面" in wb.sheetnames:
                    ws_cov = wb["封面"]
                    for rc in ws_cov.iter_rows(min_row=1, max_row=20, max_col=6, values_only=True):
                        if rc[2] and "台站名称" in str(rc[2]) and rc[3]:
                            city_name = str(rc[3])
                        if rc[2] and "拔海高度" in str(rc[2]) and rc[3] is not None:
                            altitude = round(float(rc[3]), 1)
                ws = wb["逐时气象参数"]
                for r in ws.iter_rows(min_row=4, max_row=8763, min_col=2, max_col=13, values_only=True):
                    if r[3] is not None and r[8] is not None:
                        # Map to unified 9-col tuple: (date, hr, idx, tdb, rh, w, twb, tdp, h)
                        rows.append((r[0], r[1], r[2], r[3], r[4], r[5], r[8], r[9], r[11]))
            else:
                ws = wb["01_气象参数"] if "01_气象参数" in wb.sheetnames else wb.active
                if "01_气象参数" in wb.sheetnames:
                    c_cell = ws["B3"].value
                    a_cell = ws["D3"].value
                    if c_cell:
                        city_name = str(c_cell)
                    if a_cell is not None:
                        altitude = float(a_cell)
                    start_r = 5
                else:
                    start_r = 2
                for r in ws.iter_rows(min_row=start_r, max_col=9, values_only=True):
                    if r[3] is not None and r[6] is not None:
                        rows.append(r)
            wb.close()
        elif fname.endswith(".csv"):
            text = raw.decode("utf-8-sig", errors="replace")
            reader = csv.reader(io.StringIO(text))
            for idx_r, r in enumerate(reader):
                if idx_r == 0 or len(r) < 9:
                    continue
                try:
                    float(r[3])
                    rows.append(r[:9])
                except ValueError:
                    continue
        else:
            raise ValueError("仅支持 .xlsx 或 .csv 格式的 8760h 气象文件")

        if len(rows) < 8760:
            raise ValueError(f"有效气象数据仅 {len(rows)} 行，需满足 8760 小时")

        rows = rows[:8760]
        dates, hours, months, tdbs, rhs, ws_a, twbs, tdps, hs = [], [], [], [], [], [], [], [], []
        for idx_r, r in enumerate(rows):
            dt = r[0]
            if hasattr(dt, "strftime"):
                ds = dt.strftime("%Y-%m-%d")
                mo = dt.month
            else:
                ds = str(dt)[:10] if dt else "2025-01-01"
                try:
                    mo = int(ds.split("-")[1])
                except Exception:
                    mo = min(12, idx_r // 730 + 1)
            dates.append(ds)
            hours.append(int(float(r[1])) if r[1] is not None else (idx_r % 24))
            months.append(max(1, min(12, mo)))
            tdbs.append(round(float(r[3]), 2))
            rhs.append(round(float(r[4]), 2))
            ws_a.append(round(float(r[5]), 2))
            twbs.append(round(float(r[6]), 2))
            tdps.append(round(float(r[7]), 2))
            hs.append(round(float(r[8]), 2))

        wid = f"custom_{uuid.uuid4().hex[:8]}"
        CUSTOM_WEATHERS[wid] = {
            "name": f"{city_name} (自定义上传)",
            "altitude": float(altitude),
            "is_measured": True,
            "dates": dates, "hours": hours, "months": months,
            "tdb": tdbs, "rh": rhs, "w": ws_a, "twb": twbs, "tdp": tdps, "h": hs,
        }
        return JSONResponse({"weather_id": wid, "weather_list": list_weather_meta()})
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"气象文件解析失败: {exc}")

@app.post("/api/export/excel")
def api_export_excel(cfg: dict, mode: str = Query(default="full")):
    try:
        w = resolve_weather(cfg.get("weather_id", "dongguan"))
        proj = (cfg.get("project_name") or "数据中心暖通评估").replace("/", "_").replace("\\", "_")
        res = run_full_simulation(cfg, w)
        if mode == "quick":
            data = export_quick_report_excel(cfg, res)
            fname = f"{proj}_六方案比选与设备清单报表V4.xlsx"
        else:
            data = export_full_v3_excel(cfg, w, res)
            fname = f"{proj}_V4全耦合公式版计算平台.xlsx"

        encoded = quote(fname)
        headers = {
            "Content-Disposition": f"attachment; filename=\"export_v3.xlsx\"; filename*=UTF-8''{encoded}",
            "Cache-Control": "no-store",
        }
        return StreamingResponse(
            io.BytesIO(data),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers=headers,
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Excel导出失败: {exc}")

if __name__ == "__main__":
    import uvicorn
    host = os.environ.get("HOST", "127.0.0.1")
    port = int(os.environ.get("PORT", "8760"))
    uvicorn.run(app, host=host, port=port)
