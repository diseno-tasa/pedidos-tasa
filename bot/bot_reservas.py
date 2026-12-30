# -*- coding: utf-8 -*-
"""
Bot de reservas — Pedidos de Material · Astillero TASA
=======================================================
Hace de puente entre la app web (Firebase) y la carpeta compartida de reservas:

  1. EXPORTAR   Toma las solicitudes en estado "Validada" de los sistemas habilitados
                (por defecto TUBERIAS), genera el Excel "Pedido" (mismo formato que la app)
                y lo deja en  <raíz>\\<PROYECTO>\\<n. SISTEMA>\\Solicitados.
                La solicitud pasa a "Exportada" (Cargada) en la app.
  2. EJECUTAR   Corre el Código_reserva_2.exe de esa carpeta (carga en SAP, mueve a
                Reservados y envía el PDF), uno a la vez.
  3. LEER       Revisa las carpetas Reservados; cada Excel nuevo se asocia a su solicitud
                (por proyecto + fecha de solicitud) y actualiza Reserva, Posición y Estado
                (Reservado / Bloqueado), igual que "Importar Excel devuelto" en la app.
  4. INFORMAR   Publica su estado en la app (Gestión → Bot) y atiende "Ejecutar ahora".

Uso:  python bot_reservas.py              (ciclo continuo)
      python bot_reservas.py --una-vez    (un solo ciclo y termina)
      python bot_reservas.py --prueba     (no escribe nada: solo muestra qué haría)
"""
import os, sys, re, json, time, glob, socket, getpass, argparse, traceback, subprocess, unicodedata, configparser, logging, math
from logging.handlers import RotatingFileHandler
from datetime import datetime, timedelta, timezone

try:
    import requests
    import openpyxl
    from openpyxl.utils import get_column_letter
except ImportError as e:  # pragma: no cover
    print('Falta instalar dependencias. Ejecute instalar.bat (pip install requests openpyxl).\n', e)
    input('Enter para salir…'); sys.exit(1)

VERSION = '1.0'
ESPERA_COPIA = float(os.environ.get('BOT_ESPERA_COPIA', 20))
BASE = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, 'frozen', False) else __file__))
log = logging.getLogger('bot')

# ───────────────────────── utilidades ─────────────────────────
def norm(s):
    s = unicodedata.normalize('NFD', str(s if s is not None else ''))
    s = ''.join(c for c in s if unicodedata.category(c) != 'Mn').lower()
    return re.sub(r'[^a-z0-9]', '', s)

def now_iso():
    return datetime.now(timezone.utc).isoformat(timespec='milliseconds').replace('+00:00', 'Z')

def parse_iso(s):
    try:
        return datetime.fromisoformat(str(s).replace('Z', '+00:00'))
    except Exception:
        return None

def split_mails(t):
    out = []
    for x in re.split(r'[;,\s]+', str(t or '')):
        x = x.strip().lower()
        if re.fullmatch(r'\S+@\S+\.\S+', x): out.append(x)
    return out

def uniq(l):
    seen, out = set(), []
    for x in l:
        if x not in seen: seen.add(x); out.append(x)
    return out

def cell_str(v):
    """Equivalente a cell() de la app: texto recortado (números enteros sin .0)."""
    if v is None: return ''
    if isinstance(v, datetime): return v
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v).strip()

# ───────────────────────── configuración ─────────────────────────
DEF_CFG = {
    'firebase': {'api_key': '', 'project_id': 'pedidos-tasa', 'dominio': 'pedidos-tasa.app', 'usuario': 'bot', 'clave': ''},
    'carpetas': {'raices': r'Z:\Diseño\RESERVAS\Reservas\{año}; Z:\Diseño\RESERVAS\Reservas\{año_anterior}',
                 'sistemas': '*', 'carpeta_especialidad': 'TUBERIAS', 'subcarpeta_solicitados': 'Solicitados', 'subcarpeta_reservados': 'Reservados',
                 'ejecutable': 'C*digo_reserva*.exe'},
    'proceso': {'intervalo_minutos': '15', 'exportar': 'si', 'ejecutar_exe': 'no', 'leer_reservados': 'si',
                'tiempo_max_exe_minutos': '60', 'operador_sap': '', 'espera_respuesta_minutos': '10',
                'argumentos_exe': '--auto --operador {operador} --espera {espera}', 'reintentar_minutos': '60',
                'agrupar_solicitudes': 'si', 'juntar_carpetas': 'si', 'consolidar_materiales': 'si', 'procesar_desde': '', 'modo_prueba': 'no', 'zona_horaria': '-5'},
    'red': {'proxy': ''},
    'actividades': {'actualizar': 'no', 'cada_minutos': '60', 'carpeta': r'%USERPROFILE%\OneDrive - Tecnológica de Alimentos S.A\Escritorio\Actividades',
                    'sociedad': 'TA10', 'favorito': 'F00005', 'transaccion': '', 'disposicion_fila': '1', 'ventanas': '3'},
}

class Cfg:
    def automatiza(self, sistema):
        return self.todos or norm(sistema) in self.sis_norm

    def carpeta_de(self, sistema):
        """Nombre de la carpeta de especialidad (p. ej. '2. TUBERIAS') donde va una solicitud de ese sistema."""
        return self.mapa_carpeta.get(norm(sistema)) or self.carpeta_def or sistema

    def carpetas_esp(self):
        return list(dict.fromkeys([v for v in [self.carpeta_def, *self.mapa_carpeta.values()] if v] or
                                  ([] if self.todos else self.sistemas)))

    def __init__(self, path, prueba=False):
        cp = configparser.ConfigParser(interpolation=None, inline_comment_prefixes=(';', '#'))
        cp.optionxform = str
        cp.read_dict(DEF_CFG)
        if not os.path.exists(path):
            raise SystemExit(f'No existe {path}. Copie config.ini.ejemplo como config.ini y complételo.')
        for enc in ('utf-8-sig', 'cp1252'):
            try:
                with open(path, encoding=enc) as f: cp.read_file(f)
                break
            except UnicodeDecodeError:
                continue
        g = lambda s, k: cp.get(s, k, fallback=DEF_CFG.get(s, {}).get(k, '')).strip()
        si = lambda s, k: g(s, k).lower() in ('si', 'sí', 'true', '1', 'yes')
        self.api_key = g('firebase', 'api_key'); self.project = g('firebase', 'project_id')
        self.dominio = g('firebase', 'dominio'); self.usuario = g('firebase', 'usuario').lower(); self.clave = g('firebase', 'clave')
        hoy = datetime.now()
        self.raices = [r.strip().replace('{año}', str(hoy.year)).replace('{ano}', str(hoy.year))
                       .replace('{año_anterior}', str(hoy.year - 1)).replace('{ano_anterior}', str(hoy.year - 1))
                       for r in g('carpetas', 'raices').split(';') if r.strip()]
        self.sistemas = [x.strip() for x in re.split(r'[;,]', g('carpetas', 'sistemas')) if x.strip()] or ['*']
        self.todos = '*' in self.sistemas
        self.carpeta_def = g('carpetas', 'carpeta_especialidad')
        self.mapa_carpeta = {}
        if cp.has_section('carpeta_por_sistema'):
            for k, v in cp.items('carpeta_por_sistema'):
                if v.strip(): self.mapa_carpeta[norm(k)] = v.strip()
        self.sub_sol = g('carpetas', 'subcarpeta_solicitados'); self.sub_res = g('carpetas', 'subcarpeta_reservados')
        self.exe_patron = g('carpetas', 'ejecutable')
        self.intervalo = max(1, int(float(g('proceso', 'intervalo_minutos') or 15)))
        self.exportar = si('proceso', 'exportar'); self.ejecutar_exe = si('proceso', 'ejecutar_exe')
        self.leer_res = si('proceso', 'leer_reservados')
        self.exe_timeout = max(1, int(float(g('proceso', 'tiempo_max_exe_minutos') or 60))) * 60
        self.operador = g('proceso', 'operador_sap').upper()
        self.espera = max(1, int(float(g('proceso', 'espera_respuesta_minutos') or 10)))
        self.exe_args = g('proceso', 'argumentos_exe').replace('{operador}', self.operador or 'AIDROGO').replace('{espera}', str(self.espera)).split()
        self.reintentar = int(float(g('proceso', 'reintentar_minutos') or 0))
        self.agrupar = si('proceso', 'agrupar_solicitudes'); self.juntar = si('proceso', 'juntar_carpetas')
        self.consolidar = si('proceso', 'consolidar_materiales')
        self.procesar_desde = g('proceso', 'procesar_desde')
        self.prueba = prueba or si('proceso', 'modo_prueba')
        self.tz = timezone(timedelta(hours=float(g('proceso', 'zona_horaria') or -5)))
        self.proxy = g('red', 'proxy')
        self.act_on = si('actividades', 'actualizar')
        self.act_cada = max(10, int(float(g('actividades', 'cada_minutos') or 60)))
        self.act_carpeta = os.path.expandvars(g('actividades', 'carpeta'))
        self.act_sociedad = g('actividades', 'sociedad') or 'TA10'
        self.act_favorito = g('actividades', 'favorito') or 'F00005'
        self.act_tx = g('actividades', 'transaccion')
        self.act_fila = int(float(g('actividades', 'disposicion_fila') or 1))
        self.act_ventanas = max(1, min(5, int(float(g('actividades', 'ventanas') or 3))))
        self.alias = {}
        self.sis_norm = {norm(x) for x in self.sistemas}
        if cp.has_section('alias_proyectos'):
            for k, v in cp.items('alias_proyectos'):
                if v.strip(): self.alias[norm(k)] = v.strip()
        self.desc = ('todos los sistemas' if self.todos else ', '.join(self.sistemas)) + f' → carpeta {self.carpeta_def or "(la del sistema)"}'
        if not self.api_key or not self.clave:
            raise SystemExit('Complete api_key y clave en config.ini (sección [firebase]).')

# ───────────────────────── Firestore REST ─────────────────────────
def enc(v):
    if v is None: return {'nullValue': None}
    if isinstance(v, bool): return {'booleanValue': v}
    if isinstance(v, int): return {'integerValue': str(v)}
    if isinstance(v, float): return {'doubleValue': v}
    if isinstance(v, dict): return {'mapValue': {'fields': {k: enc(x) for k, x in v.items()}}}
    if isinstance(v, (list, tuple)): return {'arrayValue': {'values': [enc(x) for x in v]}}
    return {'stringValue': str(v)}

def dec(v):
    if 'nullValue' in v: return None
    if 'booleanValue' in v: return v['booleanValue']
    if 'integerValue' in v: return int(v['integerValue'])
    if 'doubleValue' in v: return float(v['doubleValue'])
    if 'stringValue' in v: return v['stringValue']
    if 'timestampValue' in v: return v['timestampValue']
    if 'mapValue' in v: return {k: dec(x) for k, x in (v['mapValue'].get('fields') or {}).items()}
    if 'arrayValue' in v: return [dec(x) for x in (v['arrayValue'].get('values') or [])]
    if 'referenceValue' in v: return v['referenceValue']
    if 'geoPointValue' in v: return v['geoPointValue']
    if 'bytesValue' in v: return v['bytesValue']
    return None

class Conflicto(Exception):
    pass

class FS:
    AUTH = 'https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key='
    REFRESH = 'https://securetoken.googleapis.com/v1/token?key='
    BASE_URL = 'https://firestore.googleapis.com/v1/projects/{}/databases/(default)/documents'

    def __init__(self, cfg):
        self.c = cfg; self.tok = None; self.ref = None; self.exp = 0
        self.ses = requests.Session()
        if cfg.proxy: self.ses.proxies = {'http': cfg.proxy, 'https': cfg.proxy}
        self.base = (os.environ.get('BOT_FS_BASE') or self.BASE_URL.format(cfg.project))
        self.auth_url = os.environ.get('BOT_AUTH_URL')

    def _login(self):
        email = f'{self.c.usuario}@{self.c.dominio}'
        url = (self.auth_url + '/login') if self.auth_url else self.AUTH + self.c.api_key
        r = self.ses.post(url, json={'email': email, 'password': self.c.clave, 'returnSecureToken': True}, timeout=30)
        if r.status_code != 200:
            msg = r.text
            try: msg = r.json()['error']['message']
            except Exception: pass
            raise RuntimeError(f'No se pudo iniciar sesión como "{self.c.usuario}": {msg}')
        j = r.json(); self.tok = j['idToken']; self.ref = j.get('refreshToken'); self.exp = time.time() + int(j.get('expiresIn', 3600))

    def _token(self):
        if not self.tok or time.time() > self.exp - 300:
            if self.ref and not self.auth_url:
                try:
                    r = self.ses.post(self.REFRESH + self.c.api_key, data={'grant_type': 'refresh_token', 'refresh_token': self.ref}, timeout=30)
                    if r.status_code == 200:
                        j = r.json(); self.tok = j['id_token']; self.ref = j['refresh_token']; self.exp = time.time() + int(j.get('expires_in', 3600)); return self.tok
                except requests.RequestException:
                    pass
            self._login()
        return self.tok

    def _req(self, method, url, **kw):
        for intento in range(3):
            try:
                r = self.ses.request(method, url, headers={'Authorization': 'Bearer ' + self._token()}, timeout=60, **kw)
            except requests.RequestException as e:
                if intento == 2: raise RuntimeError(f'Sin conexión con Firebase: {e}')
                time.sleep(5 * (intento + 1)); continue
            if r.status_code == 401 and intento < 2:
                self.tok = None; continue
            if r.status_code in (500, 502, 503, 504) and intento < 2:
                time.sleep(5 * (intento + 1)); continue
            return r
        return r

    def listar(self, col):
        out, tok = [], None
        while True:
            params = {'pageSize': 300}
            if tok: params['pageToken'] = tok
            r = self._req('GET', f'{self.base}/{col}', params=params)
            if r.status_code != 200: raise RuntimeError(f'Error leyendo {col}: {r.status_code} {r.text[:300]}')
            j = r.json()
            for d in j.get('documents', []):
                did = d['name'].rsplit('/', 1)[1]
                data = {k: dec(v) for k, v in (d.get('fields') or {}).items()}
                data['id'] = did; data['_ut'] = d.get('updateTime')
                out.append(data)
            tok = j.get('nextPageToken')
            if not tok: return out

    def leer(self, path):
        r = self._req('GET', f'{self.base}/{path}')
        if r.status_code == 404: return None
        if r.status_code != 200: raise RuntimeError(f'Error leyendo {path}: {r.status_code} {r.text[:300]}')
        d = r.json(); data = {k: dec(v) for k, v in (d.get('fields') or {}).items()}
        data['id'] = path.rsplit('/', 1)[1]; data['_ut'] = d.get('updateTime'); return data

    def escribir(self, path, data, campos=None, update_time=None):
        """campos=None reemplaza el documento; con campos solo actualiza esos. update_time = control de concurrencia."""
        params = []
        if campos:
            params += [('updateMask.fieldPaths', k) for k in campos]
        if update_time:
            params.append(('currentDocument.updateTime', update_time))
        body = {'fields': {k: enc(v) for k, v in data.items() if not k.startswith('_') and k != 'id' and (not campos or k in campos)}}
        r = self._req('PATCH', f'{self.base}/{path}', params=params, json=body)
        if r.status_code in (400, 409, 412) and update_time and ('FAILED_PRECONDITION' in r.text or r.status_code in (409, 412)):
            raise Conflicto(path)
        if r.status_code != 200: raise RuntimeError(f'Error guardando {path}: {r.status_code} {r.text[:300]}')
        return r.json().get('updateTime')

# ───────────────────────── descarga de actividades desde SAP ─────────────────────────
ARBOL_FAV = "wnd[0]/usr/cntlIMAGE_CONTAINER/shellcont/shell/shellcont[0]/shell"
GRILLA_LAYOUT = "wnd[1]/usr/subSUB_CONFIGURATION:SAPLSALV_CUL_LAYOUT_CHOOSE:0500/cntlD500_CONTAINER/shellcont/shell"

class DescargaSAP:
    """Reproduce la grabación de SAP: favorito 'Utilitario de Proyectos' (F00005) → Sociedad + Proyecto → F8 →
    Disposición (fila 1) → Exportar a hoja de cálculo (XLSX). Guarda <carpeta>/<embarcación>/<embarcación>.XLSX."""
    def __init__(self, cfg, sid=None):
        import win32com.client  # solo en la PC del bot (pywin32)
        self.w32 = win32com.client
        self.c = cfg
        app = win32com.client.GetObject('SAPGUI').GetScriptingEngine
        if app.Children.Count == 0 or app.Children(0).Children.Count == 0:
            raise RuntimeError('SAP no está abierto o no tiene sesión iniciada en esta PC.')
        self.s = app.findById(sid) if sid else app.Children(0).Children(0)
        self.sid = str(self.s.Id)

    def abrir_ventana(self):
        """Abre una ventana (sesión) adicional de SAP y devuelve su Id. SAP no siempre usa el número siguiente."""
        con = self.s.Parent
        antes = {con.Children(i).Id for i in range(con.Children.Count)}
        if con.Children.Count >= 6: raise RuntimeError('SAP ya tiene 6 ventanas abiertas')
        self.s.createSession(); t0 = time.time()
        while time.time() - t0 < 25:
            time.sleep(0.5)
            try:
                nuevas = [con.Children(i) for i in range(con.Children.Count) if con.Children(i).Id not in antes]
                if nuevas and not nuevas[0].busy:
                    time.sleep(0.8); return str(nuevas[0].Id)
            except Exception: pass
        raise RuntimeError('SAP no abrió la ventana nueva a tiempo')

    def cerrar_ventana(self):
        """Cierra esta ventana si es adicional (nunca la principal)."""
        if self.sid.endswith('ses[0]'): return
        try:
            self.s.findById('wnd[0]/tbar[0]/okcd').text = '/n'; self.s.findById('wnd[0]').sendVKey(0); self._esperar(0.5)
        except Exception: pass
        try: self.s.Parent.CloseSession(self.sid)
        except Exception: pass

    def _esperar(self, pausa=0.3, max_seg=180):
        time.sleep(pausa); t0 = time.time()
        try:
            while self.s.busy and time.time() - t0 < max_seg: time.sleep(0.2)
        except Exception: pass

    def _existe(self, ruta):
        try: self.s.findById(ruta); return True
        except Exception: return False

    def _barra(self):
        try:
            sb = self.s.findById('wnd[0]/sbar'); return str(sb.messageType), str(sb.text)
        except Exception: return '', ''

    def _abrir_reporte(self):
        s = self.s
        s.findById('wnd[0]').maximize()
        if self.c.act_tx:
            s.findById('wnd[0]/tbar[0]/okcd').text = '/n' + self.c.act_tx; s.findById('wnd[0]').sendVKey(0); self._esperar(1.0); return
        self._ir_easy_access()
        if not self._existe(ARBOL_FAV):
            raise RuntimeError('No se pudo abrir SAP Easy Access con los favoritos.')
        arbol = s.findById(ARBOL_FAV)
        arbol.selectedNode = self.c.act_favorito
        arbol.doubleClickNode(self.c.act_favorito); self._esperar(1.5)

    def _boton_easy_access(self, obj=None, prof=0):
        """Busca en la pantalla el botón "Iniciar SAP Easy Access" (sin depender de su Id)."""
        try:
            obj = obj or self.s.findById('wnd[0]/usr')
            for i in range(obj.Children.Count):
                c = obj.Children(i)
                if 'Button' in str(c.Type) and 'easy access' in str(getattr(c, 'Text', '')).lower():
                    return c
                if prof < 3 and getattr(c, 'ContainerType', False):
                    r = self._boton_easy_access(c, prof + 1)
                    if r: return r
        except Exception:
            pass
        return None

    def _ir_easy_access(self):
        """Llega al menú SAP Easy Access (con Favoritos) como lo haría una persona:
        /n → si no aparece el menú, botón "Iniciar SAP Easy Access" → solo como último recurso, la transacción SMEN."""
        s = self.s
        s.findById('wnd[0]/tbar[0]/okcd').text = '/n'; s.findById('wnd[0]').sendVKey(0); self._esperar(1.0)
        if self._existe(ARBOL_FAV): return
        b = self._boton_easy_access()
        if b is not None:
            try: b.press(); self._esperar(1.5)
            except Exception: pass
            if self._existe(ARBOL_FAV): return
        for _ in range(2):
            s.findById('wnd[0]/tbar[0]/okcd').text = '/nSMEN'; s.findById('wnd[0]').sendVKey(0); self._esperar(1.5)
            if self._existe(ARBOL_FAV): return

    @staticmethod
    def _cerrar_excel(ruta, esperar_seg=0):
        """SAP abre en Excel el archivo recién exportado (unos segundos después de guardarlo). Se espera a que
        aparezca y se cierra SOLO ese libro, sin guardar; los demás libros abiertos no se tocan."""
        import win32com.client
        nombre = os.path.basename(ruta).lower(); t0 = time.time(); cerrado = False
        while True:
            try:
                xl = win32com.client.GetActiveObject('Excel.Application')
                for i in range(xl.Workbooks.Count, 0, -1):
                    wb = xl.Workbooks(i)
                    if os.path.basename(str(wb.FullName)).lower() == nombre or str(wb.Name).lower() == nombre:
                        wb.Close(False); cerrado = True
                if cerrado:
                    try:
                        if xl.Workbooks.Count == 0: xl.Quit()   # Excel quedó vacío: lo abrió SAP, se cierra
                    except Exception: pass
                    return True
            except Exception:
                pass
            if time.time() - t0 >= esperar_seg: return cerrado
            time.sleep(1)

    def descargar(self, codigo, nombre):
        s = self.s
        base = re.sub(r'[\\/*?:"<>|]', '_', str(nombre or codigo)).strip().rstrip('.')
        carpeta = os.path.join(self.c.act_carpeta, base); os.makedirs(carpeta, exist_ok=True)
        archivo = f'{base}.XLSX'; destino = os.path.join(carpeta, archivo)
        self._cerrar_excel(destino)
        previo = os.path.getmtime(destino) if os.path.exists(destino) else None
        self._abrir_reporte()
        if not self._existe('wnd[0]/usr/ctxtS_PSPID-LOW'):
            raise RuntimeError('No apareció la pantalla de selección del reporte (campo Proyecto).')
        try: s.findById('wnd[0]/usr/ctxtPA_BUKRS').text = self.c.act_sociedad
        except Exception: pass
        s.findById('wnd[0]/usr/ctxtS_PSPID-LOW').text = codigo
        s.findById('wnd[0]/tbar[1]/btn[8]').press(); self._esperar(2.0, 300)
        tipo, txt = self._barra()
        if tipo in ('E', 'A'): raise RuntimeError(f'SAP: {txt}')
        try:
            s.findById('wnd[0]/tbar[1]/btn[33]').press(); self._esperar(0.8)
            g = s.findById(GRILLA_LAYOUT); g.setCurrentCell(self.c.act_fila, 'TEXT'); g.selectedRows = str(self.c.act_fila); g.clickCurrentCell(); self._esperar(1.0)
        except Exception as e:
            log.warning(f'Actividades {codigo}: no se pudo elegir la disposición ({e}); se exporta con las columnas actuales.')
            try: s.findById('wnd[1]/tbar[0]/btn[12]').press()
            except Exception: pass
        s.findById('wnd[0]/tbar[1]/btn[43]').press(); self._esperar(1.0)
        if not self._existe('wnd[1]/usr/ctxtDY_PATH'):
            try: s.findById('wnd[1]/tbar[0]/btn[0]').press(); self._esperar(1.0)
            except Exception: pass
        if not self._existe('wnd[1]/usr/ctxtDY_PATH'):
            raise RuntimeError('No apareció la ventana de carpeta / nombre de archivo del export.')
        s.findById('wnd[1]/usr/ctxtDY_PATH').text = carpeta
        s.findById('wnd[1]/usr/ctxtDY_FILENAME').text = archivo
        if previo is not None:
            try: s.findById('wnd[1]/tbar[0]/btn[11]').press()      # Reemplazar
            except Exception: s.findById('wnd[1]').sendVKey(0)
        else:
            s.findById('wnd[1]').sendVKey(0)                           # Generar
        self._esperar(1.0)
        for b in ('wnd[2]/usr/btnSPOP-OPTION1', 'wnd[2]/tbar[0]/btn[0]', 'wnd[1]/tbar[0]/btn[11]'):
            if self._existe(b):
                try: s.findById(b).press(); self._esperar(1.0)
                except Exception: pass
        t0, tam = time.time(), -1
        while time.time() - t0 < 90:
            if os.path.exists(destino) and (previo is None or os.path.getmtime(destino) > previo):
                t = os.path.getsize(destino)
                if t > 0 and t == tam: break
                tam = t
            time.sleep(1)
        else:
            raise RuntimeError(f'SAP no generó el archivo {destino}')
        time.sleep(2)
        grafos, proyecto = leer_export_actividades(destino)
        self._cerrar_excel(destino, esperar_seg=20)
        try:   # volver al menú para dejar SAP como estaba
            s.findById('wnd[0]/tbar[0]/okcd').text = '/n'; s.findById('wnd[0]').sendVKey(0)
        except Exception: pass
        return destino, grafos, proyecto

def leer_export_actividades(ruta):
    """Lee el export (Proyecto, Elem.PEP, Grafo, Descripción Grafo, Operación, Descripción Operación) → grafos con sus operaciones.
    Se lee una copia porque SAP deja el archivo abierto en Excel."""
    import shutil, tempfile
    tmp = os.path.join(tempfile.gettempdir(), f'act_{os.getpid()}_{int(time.time())}.xlsx')
    shutil.copy2(ruta, tmp)
    try:
        wb = openpyxl.load_workbook(tmp, read_only=True, data_only=True); ws = wb.worksheets[0]
        filas = [list(r) for r in ws.iter_rows(values_only=True)]; wb.close()
    finally:
        try: os.remove(tmp)
        except Exception: pass
    if not filas: return [], ''
    cab = [norm(c).replace(' ', '').replace('.', '') for c in filas[0]]
    ix = lambda *n: next((i for i, c in enumerate(cab) if c in n), None)
    ig, idg, io, ido, ip = ix('grafo'), ix('descripciongrafo'), ix('operacion'), ix('descripcionoperacion', 'descripcionoper'), ix('proyecto')
    if ig is None or io is None:
        raise RuntimeError(f'El Excel no tiene las columnas Grafo / Operación (columnas: {filas[0]})')
    G, proyecto = {}, ''
    for r in filas[1:]:
        g = codigo(r[ig]) if ig < len(r) else ''
        op = str(r[io] or '').strip() if io < len(r) else ''
        if not g or not op: continue
        if ip is not None and r[ip] and not proyecto: proyecto = str(r[ip]).strip()
        t = re.sub(r'\.0+$', '', op)
        pos = (str(int(t) // 10) if int(t) >= 10 and int(t) % 10 == 0 else str(int(t))) if t.isdigit() else t
        gr = G.setdefault(g, {'grafo': g, 'desc': str(r[idg] or '').strip().upper() if idg is not None else '', 'ops': []})
        if not any(o['pos'] == pos for o in gr['ops']):
            gr['ops'].append({'op': t.zfill(4) if t.isdigit() else t, 'pos': pos, 'nombre': str(r[ido] or '').strip() if ido is not None else ''})
    out = sorted(G.values(), key=lambda x: (x['desc'], x['grafo']))
    for gr in out: gr['ops'].sort(key=lambda o: int(o['pos']) if o['pos'].isdigit() else 9999)
    return out, proyecto

# ───────────────────────── reglas de la app (port de index.html) ─────────────────────────
EN_CURSO = ['Enviada', 'Validada', 'Exportada']
EST_SAP = ['', 'Reservado', 'Bloqueado', 'Desbloqueo solicitado', 'Desbloqueado', 'Cargado']
DEF_DISENO = ['aidrogo@tasa.com.pe', 'onavarro@tasa.com.pe', 'hcuellar@tasa.com.pe', 'lmontenegro@tasa.com.pe', 'gmunoz@tasa.com.pe']
CARGO_ALERTA = 'Encargado de diseño'
XL_HEAD = ['Código', 'Texto breve de material', 'Un. medida de entrada', 'Cantidad', 'Observaciones', 'Reserva', 'Posición', 'Estado',
           'Proyecto', 'Sistema', 'Grafo', 'Pos.', 'Empresa', 'Correo 1', 'Correo 2', 'Correo 3', 'Consideraciones', 'Fecha solicitud',
           'Fecha de carga', 'Nombre de actividad', 'Última Pos.', 'Solicitado por', 'Prioridad', 'ID solicitud', 'Lote', 'Acción']
XL_WCH = [10, 36, 8, 9, 14, 11, 8, 8, 16, 14, 10, 5, 12, 26, 28, 28, 40, 19, 11, 34, 9, 14, 10, 22, 14, 10]

def tiene_res(it): return bool(it.get('reserva')) or bool(re.match(r'^reserv', str(it.get('estado') or ''), re.I))
def is_bloq(it): return it.get('estado') in ('Bloqueado', 'Desbloqueo solicitado', 'Desbloqueado') and not it.get('reserva')

def set_est_sap(it, v):
    b = it.get('bloqueo') or {}; it['bloqueo'] = b; n = now_iso(); it['estado'] = v
    if v == 'Bloqueado' and not b.get('desde'): b['desde'] = n
    if v in ('Cargado', 'Reservado'): b['cargado'] = n

def as_num(v):
    s = str(v if v is not None else '').strip()
    return int(s) if re.fullmatch(r'\d+', s) else (s or None)

def fmt(n):
    if n is None or n == '': return ''
    try: x = float(str(n).strip())
    except ValueError: return ''
    if math.isnan(x) or math.isinf(x): return ''
    x = math.floor(x * 1000 + 0.5) / 1000
    return str(int(x)) if x == int(x) else repr(x)

def dmy(d): return d.strftime('%d.%m.%Y')
def sanitize(s): return re.sub(r'[^A-Za-z0-9]', '_', str(s or ''))

class Datos:
    """Foto de la base de datos en un ciclo."""
    def __init__(self, fs):
        self.sol = fs.listar('solicitudes')
        self.emb = fs.listar('embarcaciones')
        self.empresas = {e['id']: e for e in fs.listar('empresas')}
        self.cuentas = {c['id']: c for c in fs.listar('cuentas')}
        d = fs.leer('config/diseno')
        self.diseno = (d or {}).get('list') or DEF_DISENO

    def emb_by(self, nombre):
        n = norm(nombre)
        return next((e for e in self.emb if norm(e.get('nombre')) == n), None)

    def ultima_pos(self, h):
        """Última Pos. del grafo según el listado de actividades (como ultimaPos() de la app)."""
        e = self.emb_by(h.get('proyecto'))
        if not e: return None
        g = re.sub(r'\D', '', str(h.get('grafo') or ''))
        sis = e.get('sistemas') or []
        s = next((x for x in sis if g and re.sub(r'\D', '', str(x.get('grafo') or '')) == g), None) or \
            next((x for x in sis if norm(x.get('nombre')) == norm(h.get('sistema'))), None)
        ps = []
        for a in (s or {}).get('actividades') or []:
            try: ps.append(int(str(a.get('pos')).strip()))
            except (TypeError, ValueError): pass
        return max(ps) if ps else None

    def cerrada(self, s):
        e = self.emb_by((s.get('header') or {}).get('proyecto'))
        return bool(e and e.get('estado') == 'Cerrado')

    def correos(self, s):
        c = self.cuentas.get(s.get('createdBy'))
        if not (c and c.get('empresaId') and c.get('empresaId') == s.get('empresaId')): c = None
        propios = split_mails(';'.join(str(c.get(k) or '') for k in ('correo1', 'correo2', 'correo3'))) if c else []
        e = self.empresas.get(s.get('empresaId')) or {}
        c1 = uniq(propios or split_mails(';'.join(str(e.get(k) or '') for k in ('correo1', 'correo2', 'correo3'))))
        emb = self.emb_by((s.get('header') or {}).get('proyecto'))
        con = [x for x in ((emb or {}).get('contactos') or []) if x.get('correo') and x.get('alerta') is not False]
        c3 = uniq(list(self.diseno) + [m for x in con if x.get('cargo') == CARGO_ALERTA for m in split_mails(x['correo'])])
        c2 = [m for m in uniq([m for x in con if x.get('cargo') != CARGO_ALERTA for m in split_mails(x['correo'])]) if m not in c3]
        return c1, c2, c3, e

def fecha_local(iso, tz):
    d = parse_iso(iso)
    return d.astimezone(tz).replace(tzinfo=None) if d else None

def nombre_archivo(s, tz):
    h = s.get('header') or {}
    d = fecha_local(s.get('fechaSolicitud'), tz) or datetime.now()
    txt = str(h.get('consideraciones') or h.get('nombreActividad') or '')[:52]
    return f"{sanitize(h.get('proyecto'))}-{sanitize(h.get('sistema'))}-{sanitize(txt)}_{d:%Y-%m-%d}_{d:%H-%M-%S}.xlsx"

def archivo_de(s, tz):
    """Nombre del Excel de carga de la solicitud (el del grupo, si fue agrupada)."""
    g = s.get('grupoCarga') or {}
    return g.get('archivo') or nombre_archivo(s, tz)

def nombre_grupo(sols, tz):
    base = nombre_archivo(sols[0], tz)[:-5]
    return f"{base}_AGRUPADO-{len(sols)}.xlsx" if len(sols) > 1 else base + '.xlsx'

MAX_TXT_SAP = 40   # el Reservatron escribe Observaciones en el texto de la posición (RESBD-POTX1: 40 caracteres)

def _obs_partes(obs):
    """'300 x 300 (2 pzas)' → ('300 x 300', 2). Sin '(N pzas)' cuenta como 1 pieza."""
    t = re.sub(r'\s+', ' ', str(obs or '')).strip()
    m = re.match(r'^(.*?)\s*\((\d+)\s*pzas?\.?\)\s*$', t, re.I)
    return (m.group(1).strip(), int(m.group(2))) if m else (t, 1)

def unir_obs(lista):
    """Suma los textos de medidas de un mismo material: medidas iguales suman piezas, distintas se unen con '+'.
    Devuelve None si el texto no entra en el campo de SAP (entonces no se consolida ese material)."""
    orden, cuenta = [], {}
    for o in lista:
        base, n = _obs_partes(o)
        if not base: continue
        k = re.sub(r'\s*([x×*])\s*', 'x', base.lower()).replace(' ', '')
        if k not in cuenta: orden.append((k, base)); cuenta[k] = 0
        cuenta[k] += n
    if not orden: return ''
    largo = ' + '.join(b if cuenta[k] == 1 else f'{b} ({cuenta[k]} pzas)' for k, b in orden)
    if len(largo) <= MAX_TXT_SAP: return largo
    corto = '+'.join((re.sub(r'\s*([x×*])\s*', 'x', b) + (f'({cuenta[k]})' if cuenta[k] > 1 else '')) for k, b in orden)
    return corto if len(corto) <= MAX_TXT_SAP else None

def consolidar_filas(filas):
    """Junta en UNA posición los materiales con el mismo código y unidad de varias solicitudes (o repetidos):
    suma la cantidad, une los textos de medidas y guarda en 'ID solicitud' todas las solicitudes que la comparten."""
    out, por_clave = [], {}
    for f in filas:
        cod = str(f['codigo'] or '').strip()
        if not cod or f.get('reserva') or f.get('estado') not in (None, ''):
            out.append(dict(f, ids=[f['id']])); continue
        k = (cod.upper(), norm(f.get('um')), str(f.get('lote') or '').upper())   # un lote distinto (BSU) va en su propia posición
        if k in por_clave:
            g = por_clave[k]
            g['_obs'].append(f.get('obs') or ''); g['_cant'].append(f.get('cantidad')); g['ids'].append(f['id']); g['_n'] += 1
        else:
            g = dict(f, ids=[f['id']], _obs=[f.get('obs') or ''], _cant=[f.get('cantidad')], _n=1)
            por_clave[k] = g; out.append(g)
    res = []
    for g in out:
        if g.get('_n', 1) == 1:
            g.pop('_obs', None); g.pop('_cant', None); g.pop('_n', None); res.append(g); continue
        txt = unir_obs(g['_obs'])
        try:
            total = sum(float(str(c).replace(',', '.')) for c in g['_cant'] if str(c or '').strip())
        except ValueError:
            total = None
        if txt is None or total is None:   # no entra en SAP o cantidad rara: se dejan separadas
            for o, c, i in zip(g['_obs'], g['_cant'], g['ids']):
                res.append({**{k: v for k, v in g.items() if not k.startswith('_')}, 'obs': o, 'cantidad': c, 'id': i, 'ids': [i]})
            continue
        res.append({**{k: v for k, v in g.items() if not k.startswith('_')}, 'obs': txt or None, 'cantidad': fmt(total),
                    'ids': g['ids'], 'nfilas': g['_n']})   # un ID por cada fila juntada (se repite si la solicitud la pedía 2 veces)
    return res

def construir_excel(sols, D, tz, destino, consolidar=True):
    """Mismo contenido que buildXL() de la app (hoja 'Pedido'). Con varias solicitudes (agrupadas: mismo grafo,
    Pos. y contrata) se arma UNA sola carga: los datos de cabecera de la fila 2 (los que usa el Reservatron) reúnen
    los de todas, y cada fila lleva en 'ID solicitud' a qué solicitud pertenece, para devolverle su reserva."""
    if isinstance(sols, dict): sols = [sols]
    s0 = sols[0]; h0 = s0.get('header') or {}
    C1, C2, C3, e = [], [], [], {}
    for s in sols:
        c1, c2, c3, e1 = D.correos(s); C1 += c1; C2 += c2; C3 += c3; e = e or e1
    C1, C3 = uniq(C1), uniq(C3); C2 = [m for m in uniq(C2) if m not in C3]
    cons = ' / '.join(uniq([str((s.get('header') or {}).get('consideraciones') or '').strip() for s in sols if str((s.get('header') or {}).get('consideraciones') or '').strip()]))
    pedidos = ', '.join(uniq([str(s.get('createdBy') or '').upper() for s in sols if s.get('createdBy')]))
    prio = 'ALTA' if any(s.get('prioridad') for s in sols) else ''
    fsol = fecha_local(s0.get('fechaSolicitud'), tz)
    fcar = next((s.get('fechaCarga') for s in sols if s.get('fechaCarga')), None) or dmy(datetime.now(tz))
    filas = []
    for s in sols:
        # BSU parcial: primero, ajustar la cantidad de la posición original (fila 'AJUSTAR' para el Reservatron)
        for itb in s.get('items') or []:
            bd = itb.get('bsuDe') or {}
            if not bd.get('sol'): continue
            s0 = next((x for x in D.sol if x.get('id') == bd['sol']), None)
            try: it0 = (s0.get('items') or [])[int(bd.get('i', -1))] if s0 else None
            except (ValueError, IndexError, TypeError): it0 = None
            aj = (it0 or {}).get('ajusteCant') or {}
            if it0 and aj and not aj.get('hecho') and it0.get('reserva') and it0.get('posicion'):
                filas.append({'codigo': str(it0.get('codigo') or '').strip(), 'desc': it0.get('desc'), 'um': it0.get('um'), 'cantidad': fmt(aj.get('a')),
                              'obs': None, 'reserva': it0.get('reserva'), 'posicion': it0.get('posicion'), 'estado': None, 'id': s0['id'],
                              'lote': '', 'accion': 'AJUSTAR'})
        for it in s.get('items') or []:
            est = it.get('estado') or ''
            filas.append({'codigo': str(it.get('codigo') or '').strip(), 'desc': it.get('desc'), 'um': it.get('um'), 'cantidad': fmt(it.get('cantidad')),
                          'obs': it.get('obs') or None, 'reserva': it.get('reserva'), 'posicion': it.get('posicion'),
                          'estado': ('Sin código' if not str(it.get('codigo') or '').strip() else (None if est in EST_SAP else est)), 'id': s.get('id') or '',
                          'lote': str(it.get('lote') or '').strip()})
    filas = consolidar_filas(filas) if consolidar else [dict(f, ids=[f['id']]) for f in filas]
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Pedido'
    ws.append(XL_HEAD)
    for f in filas:
        ws.append([as_num(f['codigo']), f['desc'], f['um'], f['cantidad'], f['obs'],
                   as_num(f['reserva']), as_num(f['posicion']), f['estado'],
                   h0.get('proyecto'), h0.get('sistema'), as_num(h0.get('grafo')), as_num(h0.get('pos')),
                   e.get('nombre') or h0.get('empresaTxt') or '', ';'.join(C1), ';'.join(C2), ';'.join(C3),
                   cons, fsol, fcar, h0.get('nombreActividad') or '',
                   D.ultima_pos(h0), pedidos, prio, ';'.join(f['ids']), f.get('lote') or None, f.get('accion') or None])
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 18).number_format = 'yyyy-mm-dd hh:mm:ss'
    for i, w in enumerate(XL_WCH, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    tmp = destino + '.tmp'
    wb.save(tmp); os.replace(tmp, destino)

# ───────────────────────── carpetas ─────────────────────────
def clave_proy(nombre):
    s = unicodedata.normalize('NFD', str(nombre or '')); s = ''.join(c for c in s if unicodedata.category(c) != 'Mn').upper()
    t = re.findall(r'[A-Z]+|\d+', s)
    t = ['RM' if x in ('REM', 'RM', 'REMOLCADOR') else x for x in t]
    return ' '.join(t)

def clave_sis(nombre):
    return norm(re.sub(r'^\s*\d+\s*[\.\-\)_]?\s*', '', str(nombre or '')))

class Carpetas:
    def __init__(self, cfg):
        self.c = cfg; self.proy = {}
        for raiz in cfg.raices:
            if not os.path.isdir(raiz): continue
            for d in os.listdir(raiz):
                p = os.path.join(raiz, d)
                if os.path.isdir(p): self.proy.setdefault(clave_proy(d), p)
        self.raices_ok = [r for r in cfg.raices if os.path.isdir(r)]

    def proyecto(self, nombre):
        a = self.c.alias.get(norm(nombre))
        if a:
            for raiz in self.raices_ok:
                p = os.path.join(raiz, a)
                if os.path.isdir(p): return p
            if os.path.isabs(a) and os.path.isdir(a): return a
        return self.proy.get(clave_proy(nombre))

    @staticmethod
    def sistema(pdir, sistema):
        if not pdir: return None
        k = clave_sis(sistema)
        for d in sorted(os.listdir(pdir)):
            p = os.path.join(pdir, d)
            if os.path.isdir(p) and clave_sis(d) == k: return p
        return None

    def subdir(self, sdir, nombre):
        for d in os.listdir(sdir):
            if norm(d) == norm(nombre) and os.path.isdir(os.path.join(sdir, d)): return os.path.join(sdir, d)
        return os.path.join(sdir, nombre)

    def exe(self, sdir):
        if os.path.isabs(self.c.exe_patron):  # instalación central del Reservatron (se le pasa --carpeta)
            return self.c.exe_patron if os.path.isfile(self.c.exe_patron) else None
        l = sorted(glob.glob(os.path.join(sdir, self.c.exe_patron)))
        return l[0] if l else None

    def carpetas_sistema(self):
        """Todas las carpetas de los sistemas habilitados, en todos los proyectos."""
        out = []
        for pdir in self.proy.values():
            for s in self.c.carpetas_esp():
                sd = self.sistema(pdir, s)
                if sd: out.append(sd)
        return out

# ───────────────────────── lectura del Excel devuelto ─────────────────────────
def leer_excel(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]; filas = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if not filas: return []
    cab = [norm(x) for x in filas[0]]
    out = []
    for f in filas[1:]:
        if f is None or all(v is None or str(v).strip() == '' for v in f): continue
        r = {}
        for k, v in zip(cab, f):
            if k and k not in r: r[k] = cell_str(v)
        out.append(r)
    return out

def col_res(r):
    for k, v in r.items():
        if 'reserva' in k and not re.search(r'fecha|estado|tipo|clase', k) and str(v).strip() != '': return str(v).strip()
    return ''

def col_pos_res(r):
    for k in ('posicion', 'posicionreserva', 'posreserva', 'posres', 'itemreserva', 'posicionres'):
        if k in r and str(r[k]).strip() != '': return str(r[k]).strip()
    for k, v in r.items():
        if (k.startswith('posicion') or ('pos' in k and 'res' in k)) and str(v).strip() != '': return str(v).strip()
    return ''

def col_est(r):
    for k, v in r.items():
        if k.startswith('estado') and str(v).strip() != '': return str(v).strip()
    return ''

def parse_fecha(v):
    if isinstance(v, datetime): return v
    for f in ('%Y-%m-%d %H:%M:%S.%f', '%Y-%m-%d %H:%M:%S', '%d/%m/%Y %H:%M:%S', '%d/%m/%Y %H:%M', '%Y-%m-%dT%H:%M:%S.%f', '%Y-%m-%dT%H:%M:%S'):
        try: return datetime.strptime(str(v).strip(), f)
        except ValueError: pass
    return None

def codigo(v): return re.sub(r'\.0+$', '', str(v or '').strip())

def buscar_solicitud(rows, D, tz):
    r0 = rows[0]
    proy = r0.get('proyecto', ''); fsol = parse_fecha(r0.get('fechasolicitud'))
    cand = [s for s in D.sol if s.get('estado') != 'Anulada' and (not proy or norm((s.get('header') or {}).get('proyecto')) == norm(proy))]
    if fsol:
        m = [s for s in cand if (fl := fecha_local(s.get('fechaSolicitud'), tz)) and abs((fl - fsol).total_seconds()) < 2]
        if len(m) == 1: return m[0], 'fecha'
        if len(m) > 1: cand = m
    # respaldo: grafo + pos + códigos
    g, p = codigo(r0.get('grafo')), codigo(r0.get('pos'))
    codes = {codigo(r.get('codigo')) for r in rows if r.get('codigo')}
    mejor, ms = None, 0
    for s in cand:
        h = s.get('header') or {}
        if g and codigo(h.get('grafo')) != g: continue
        if p and codigo(h.get('pos')) != p: continue
        sc = {codigo(i.get('codigo')) for i in s.get('items') or [] if i.get('codigo')}
        if not sc or not codes: continue
        sim = len(sc & codes) / len(sc | codes)
        if sim > ms: mejor, ms = s, sim
    return (mejor, f'códigos {ms:.0%}') if mejor and ms >= 0.8 else (None, '')

def aplicar_reservas(s, rows):
    """Port de resXL(): devuelve (nR, nB, nSinNum, noEnc, cambió)."""
    items = s.get('items') or []; antes = json.dumps(items, sort_keys=True); est0 = s.get('estado')
    nR = nB = nSin = 0; used = set(); noenc = []; ahora = now_iso()
    sc = lambda v: codigo(v).lstrip('0')
    for r in rows:
        c = codigo(r.get('codigo'))
        if not c: continue
        res, p, est = col_res(r), col_pos_res(r), col_est(r)
        if str(r.get('accion') or '').strip().upper().startswith('AJUST'):
            # fila de ajuste de cantidad de una posición existente (BSU parcial)
            it = next((x for x in items if x.get('ajusteCant') and sc(x.get('reserva')) == sc(res) and sc(x.get('posicion')) == sc(p)), None)
            if it is not None:
                aj = it['ajusteCant']
                if est.lower() == 'ajustado':
                    if not aj.get('hecho'): aj.update({'hecho': True, 'hechoEn': ahora, 'hechoPor': 'bot'}); aj.pop('error', None)
                elif est and aj.get('error') != est and not aj.get('hecho'):
                    aj['error'] = est
            continue
        bq = bool(re.search('bloq', est, re.I))
        i = next((ix for ix, it in enumerate(items) if ix not in used and str(it.get('codigo') or '').strip().upper() == c.upper() and (not it.get('reserva') if bq else True)), -1)
        if i < 0: noenc.append(c); continue
        used.add(i); it = items[i]
        if bq:
            if not is_bloq(it): set_est_sap(it, 'Bloqueado')
            nB += 1; continue
        es_res = bool(re.search('reserv', est, re.I))
        if not res and not es_res: continue
        if (it.get('bloqueo') or {}).get('desde') or it.get('refId'):
            if not (it.get('reserva') == res and res): it['liberadoEn'] = ahora
        if is_bloq(it): set_est_sap(it, 'Reservado')
        if res: it['reserva'] = res; it['posicion'] = p or it.get('posicion') or ''
        else: nSin += 1
        if r.get('_compartida'):
            it['posCompartida'] = {'n': r['_compartida'], 'total': str(r.get('cantidad') or ''), 'txt': str(r.get('observaciones') or '')}
        elif it.get('posCompartida'):
            it.pop('posCompartida', None)
        it['estado'] = 'Reservado' if (es_res or not est) else est
        nR += 1
    if items and all(tiene_res(i) or is_bloq(i) for i in items) and any(tiene_res(i) for i in items) and s.get('estado') in EN_CURSO:
        s['estado'] = 'Reservada'
    elif s.get('estado') == 'Validada' and any(tiene_res(i) for i in items):
        s['estado'] = 'Exportada'
    s['items'] = items
    return nR, nB, nSin, noenc, (json.dumps(items, sort_keys=True) != antes or s.get('estado') != est0)

# ───────────────────────── el bot ─────────────────────────
class Bot:
    def __init__(self, cfg):
        self.c = cfg; self.fs = FS(cfg)
        self.est_path = os.path.join(BASE, 'estado_bot.json')
        try:
            with open(self.est_path, encoding='utf-8') as f: self.st = json.load(f)
        except Exception:
            self.st = {}
        self.st.setdefault('procesados', {})
        if not self.st.get('procesar_desde'):
            self.st['procesar_desde'] = cfg.procesar_desde or datetime.now().strftime('%Y-%m-%d %H:%M')
        if cfg.procesar_desde: self.st['procesar_desde'] = cfg.procesar_desde
        self.eventos = []; self.alertas = []; self.ultimo_error = ''
        self.pc = socket.gethostname(); self.win_user = getpass.getuser()

    def guardar_estado(self):
        if len(self.st['procesados']) > 3000:
            self.st['procesados'] = dict(sorted(self.st['procesados'].items(), key=lambda kv: kv[1].get('t', ''))[-2000:])
        tmp = self.est_path + '.tmp'
        with open(tmp, 'w', encoding='utf-8') as f: json.dump(self.st, f, ensure_ascii=False, indent=1)
        os.replace(tmp, self.est_path)

    def ev(self, nivel, m):
        getattr(log, {'ok': 'info', 'info': 'info', 'aviso': 'warning', 'error': 'error'}.get(nivel, 'info'))(m)
        self.eventos.append({'t': now_iso(), 'n': nivel, 'm': m}); self.eventos = self.eventos[-60:]

    def alerta(self, m):
        if m not in self.alertas:
            self.alertas.append(m); log.warning('ATENCIÓN: ' + m)

    def hist(self, s, a):
        s.setdefault('historial', []).append({'t': now_iso(), 'uid': self.c.usuario, 'a': a})

    def guardar_sol(self, s, campos, msg):
        if self.c.prueba:
            self.ev('info', '[PRUEBA] ' + msg); return True
        s['updatedAt'] = now_iso()
        try:
            self.fs.escribir('solicitudes/' + s['id'], s, campos=campos + ['updatedAt'], update_time=s.get('_ut'))
            return True
        except Conflicto:
            return False

    # ── 1. exportar ──
    @staticmethod
    def clave_grupo(s):
        """Se cargan juntas las solicitudes de la MISMA contrata para el mismo grafo y Pos."""
        h = s.get('header') or {}
        return (codigo(h.get('grafo')), codigo(h.get('pos')), s.get('empresaId') or norm(h.get('empresaTxt')) or norm(s.get('createdBy')))

    def exportar(self, D, K):
        hechos = set()
        val = [s for s in D.sol if s.get('estado') == 'Validada']
        # Cola: primero las marcadas como PRIORIDAD (en el orden en que se marcaron), luego por fecha de solicitud
        orden = lambda s: (0 if s.get('prioridad') else 1, str(s.get('prioridadEn') or '') if s.get('prioridad') else '', str(s.get('fechaSolicitud') or ''))
        val.sort(key=orden)
        npr = sum(1 for s in val if s.get('prioridad'))
        if npr: log.info(f'Cola: {npr} solicitud(es) con ⚡ PRIORIDAD van primero.')
        omit = lambda ref, m: (self.ev('info', f'Omitida {ref}: {m}') if self.c.prueba else log.debug(f'Omitida {ref}: {m}'))
        log.info(f'Solicitudes en la app: {len(D.sol)} · Validadas: {len(val)} · a automatizar ({self.c.desc}): '
                 f'{sum(1 for s in val if self.c.automatiza((s.get("header") or {}).get("sistema")))}')
        # 1) solicitudes listas para exportar, con su carpeta
        grupos = {}
        for s in val:
            h = s.get('header') or {}
            ref = f"{h.get('proyecto')} · {h.get('sistema') or '(sin sistema)'} · Pos {h.get('pos') or '—'}"
            if not self.c.automatiza(h.get('sistema')):
                omit(ref, f'el sistema "{h.get("sistema") or ""}" no está en "sistemas" de config.ini'); continue
            if D.cerrada(s):
                omit(ref, 'el proyecto está Cerrado'); continue
            if not h.get('grafo') or not h.get('pos'):
                self.alerta(f'{ref}: validada sin grafo o Pos.; no se exporta.'); continue
            if not s.get('items'):
                omit(ref, 'no tiene materiales'); continue
            pdir = K.proyecto(h.get('proyecto'))
            if not pdir:
                self.alerta(f'No encuentro la carpeta del proyecto "{h.get("proyecto")}" en {"; ".join(self.c.raices)}. Agregue un alias en config.ini.'); continue
            carp = self.c.carpeta_de(h.get('sistema'))
            sdir = K.sistema(pdir, carp)
            if not sdir:
                self.alerta(f'No encuentro la carpeta "{carp}" dentro de {pdir}.'); continue
            k = (sdir,) + (self.clave_grupo(s) if self.c.agrupar else (s['id'],))
            g = grupos.setdefault(k, {'sdir': sdir, 'ref': ref, 'nuevas': [], 'previas': []})
            g['nuevas'].append(s)
        # 2) se suman las ya exportadas del mismo grafo/Pos./contrata cuyo Excel aún espera en Solicitados (no cargado)
        if self.c.agrupar and grupos:
            for s in D.sol:
                if s.get('estado') != 'Exportada' or any(tiene_res(i) for i in s.get('items') or []): continue
                for k, g in grupos.items():
                    if k[1:] != self.clave_grupo(s): continue
                    sol_dir = K.subdir(g['sdir'], self.c.sub_sol)
                    if os.path.exists(os.path.join(sol_dir, archivo_de(s, self.c.tz))):
                        g['previas'].append(s)
                    break
        # 3) un Excel por grupo
        for k, g in grupos.items():
            self.exportar_grupo(g, D, K, hechos, orden)
        return hechos

    def exportar_grupo(self, g, D, K, hechos, orden):
        sdir, ref = g['sdir'], g['ref']
        sol_dir = K.subdir(sdir, self.c.sub_sol); res_dir = K.subdir(sdir, self.c.sub_res)
        miembros = sorted(g['previas'] + g['nuevas'], key=lambda s: str(s.get('fechaSolicitud') or ''))
        viejos = {os.path.join(sol_dir, archivo_de(s, self.c.tz)) for s in g['previas']}
        if len(miembros) == 1 and not g['previas']:
            s = miembros[0]; nombre = nombre_archivo(s, self.c.tz)
        else:
            nombre = nombre_grupo(miembros, self.c.tz)
        destino = os.path.join(sol_dir, nombre)
        ya = len(miembros) == 1 and (os.path.exists(destino) or os.path.exists(os.path.join(res_dir, nombre)))
        txt_grupo = f' · AGRUPADA: {len(miembros)} solicitudes en una sola carga' if len(miembros) > 1 else ''
        if self.c.prueba:
            self.ev('info', f'[PRUEBA] Exportaría {ref}{txt_grupo} → {destino}{" (ya existe)" if ya else ""}'); return
        for intento in range(3):
            if len(miembros) > 1:
                gid = 'GC-' + datetime.now(self.c.tz).strftime('%y%m%d-%H%M%S') + f"-{codigo((miembros[0].get('header') or {}).get('grafo'))[-4:]}"
                info = {'id': gid, 'archivo': nombre, 'en': now_iso(), 'n': len(miembros),
                        'sols': [{'id': m['id'], 'fecha': m.get('fechaSolicitud') or '', 'por': m.get('createdBy') or '',
                                  'act': (m.get('header') or {}).get('nombreActividad') or (m.get('header') or {}).get('consideraciones') or '',
                                  'items': len(m.get('items') or [])} for m in miembros]}
            else:
                info = None
            if not ya:
                os.makedirs(sol_dir, exist_ok=True)
                construir_excel(miembros, D, self.c.tz, destino, self.c.consolidar)
            caidas = []
            for s in miembros:
                guardada = False
                for _ in range(3):
                    if not s.get('fechaCarga'): s['fechaCarga'] = dmy(datetime.now(self.c.tz))
                    era = s.get('estado'); s['estado'] = 'Exportada'
                    campos = ['estado', 'fechaCarga', 'historial']
                    if info is not None or s.get('grupoCarga'):
                        s['grupoCarga'] = info; campos.append('grupoCarga')
                    self.hist(s, f'🤖 Bot: {"el Excel ya estaba" if ya else "generó el Excel"} en {sol_dir if not ya else "la carpeta"} ({nombre})'
                                 + (f' · agrupada en {info["id"]} con {len(miembros) - 1} solicitud(es) más del mismo grafo y Pos.' if info else ''))
                    if self.guardar_sol(s, campos, ''):
                        guardada = True; break
                    s2 = self.fs.leer('solicitudes/' + s['id'])   # alguien la editó: volver a leer
                    if not s2 or s2.get('estado') not in ('Validada', 'Exportada'): break
                    s.clear(); s.update(s2)
                if not guardada: caidas.append(s)
            if not caidas:
                break
            # alguna cambió en la app mientras se exportaba: se rehace la carga sin ella
            for s in caidas:
                self.ev('aviso', f'{ref}: una solicitud cambió en la app mientras se exportaba; se quitó de la carga.')
            miembros = [m for m in miembros if m not in caidas]
            if not miembros:
                if not ya and os.path.exists(destino): os.remove(destino)
                return
            if len(miembros) == 1:
                if os.path.exists(destino) and not ya: os.remove(destino)
                nombre = nombre_archivo(miembros[0], self.c.tz); destino = os.path.join(sol_dir, nombre)
            else:
                nombre = nombre_grupo(miembros, self.c.tz); destino2 = os.path.join(sol_dir, nombre)
                if destino2 != destino and os.path.exists(destino): os.remove(destino)
                destino = destino2
        for v in viejos:   # los Excel anteriores quedan reemplazados por el agrupado
            if os.path.normcase(v) != os.path.normcase(destino) and os.path.exists(v):
                try: os.remove(v); self.st.setdefault('exportados', {}).pop(v, None)
                except OSError as ex: self.alerta(f'No se pudo borrar {v} (ya está incluido en {nombre}): {ex}')
        self.ev('ok', f'Exportada {ref}{txt_grupo} → {destino}'); hechos.add(sdir)
        self.st.setdefault('exportados', {})[destino] = now_iso()

    # ── 2. ejecutable ──
    def carpetas_con_prioridad(self, D, K):
        """Carpetas (sistema) que tienen en Solicitados el Excel de alguna solicitud marcada como PRIORIDAD."""
        out = {}
        if D is None: return out
        for s in D.sol:
            if not s.get('prioridad') or s.get('estado') not in ('Validada', 'Exportada'): continue
            h = s.get('header') or {}
            try:
                pdir = K.proyecto(h.get('proyecto'))
                sdir = K.sistema(pdir, self.c.carpeta_de(h.get('sistema'))) if pdir else None
                if sdir and os.path.exists(os.path.join(K.subdir(sdir, self.c.sub_sol), archivo_de(s, self.c.tz))):
                    t = str(s.get('prioridadEn') or '')
                    out[sdir] = min(out.get(sdir, t), t)
            except Exception:
                pass
        return out

    def ejecutar(self, carpetas, K, D=None):
        prio = self.carpetas_con_prioridad(D, K)
        orden = sorted(carpetas, key=lambda d: (0 if d in prio else 1, prio.get(d, ''), d))
        if prio:
            log.info('Prioridad: primero se cargan ' + ', '.join(os.path.basename(os.path.dirname(d)) for d in orden if d in prio) + '.')
        trabajos = []
        for sdir in orden:
            sol_dir = K.subdir(sdir, self.c.sub_sol)
            pend = [p for p in glob.glob(os.path.join(sol_dir, '*.xls*')) if not os.path.basename(p).startswith('~$')]
            if not pend: continue
            if not K.exe(sdir):
                self.alerta(f'No hay ejecutable ({self.c.exe_patron}) en {sdir}.'); continue
            trabajos.append((sdir, pend))
        if not trabajos: return
        if self.c.juntar and len(trabajos) > 1:
            # Una sola corrida del Reservatron para TODAS las carpetas: así los grafos de distintos proyectos/sistemas
            # se reparten entre las ventanas de SAP en paralelo (antes cada carpeta esperaba a que terminara la anterior).
            self.correr_reservatron(trabajos[0][0], trabajos, K)
        else:
            for t in trabajos:
                self.correr_reservatron(t[0], [t], K)

    def correr_reservatron(self, sdir, trabajos, K):
        exe = K.exe(sdir)
        pend = [p for _, l in trabajos for p in l]
        extra = [d for d, _ in trabajos if d != sdir]
        nombre = lambda d: f'{os.path.basename(os.path.dirname(d))} / {os.path.basename(d)}'
        donde = nombre(sdir) + (f' + {len(extra)} carpeta(s) más' if extra else '')
        if self.c.prueba:
            self.ev('info', f'[PRUEBA] Ejecutaría {exe} en {donde} ({len(pend)} archivo(s) en Solicitados)'); return
        self.ev('info', f'Ejecutando {os.path.basename(exe)} en {donde} ({len(pend)} archivo(s))…')
        if extra: log.info('Carga conjunta (ventanas de SAP en paralelo por grafo): ' + '; '.join(nombre(d) for d, _ in trabajos))
        self.estado_app('ejecutando', f'Cargando en SAP: {donde}')
        t0 = time.time()
        try:
            kw = {'creationflags': subprocess.CREATE_NEW_CONSOLE} if os.name == 'nt' else {}
            cmd = ([exe] if exe.lower().endswith('.exe') or os.name == 'nt' else [sys.executable, exe]) + self.c.exe_args
            if os.path.normcase(os.path.dirname(os.path.abspath(exe))) != os.path.normcase(os.path.abspath(sdir)):
                cmd += ['--carpeta', sdir]
            if extra:
                cmd += ['--extra', '|'.join(K.subdir(d, self.c.sub_sol) for d in extra)]
            for d, _ in trabajos:
                self.st.setdefault('intentos', {})[d] = now_iso()
            import threading
            fin_hb = threading.Event()
            def _latido():  # mantiene "en línea" en la app mientras el Reservatron trabaja
                while not fin_hb.wait(120):
                    self.estado_app('ejecutando', f'Cargando en SAP: {donde}')
            threading.Thread(target=_latido, daemon=True).start()
            try:
                r = subprocess.run(cmd, cwd=sdir, timeout=self.c.exe_timeout, stdin=subprocess.DEVNULL, **kw)
            finally:
                fin_hb.set()
            quedan = [p for p in pend if os.path.exists(p)]
            resumen = self.resumen_reservatron(sdir)
            proy = os.path.basename(os.path.dirname(sdir)) + (f' (+{len(extra)} carpeta(s))' if extra else '')
            txt = {0: 'todo procesado', 1: 'quedaron archivos pendientes', 2: 'error general (¿SAP abierto y con sesión?)',
                   3: 'otro Reservatron ya estaba trabajando en esa carpeta'}.get(r.returncode, f'código {r.returncode}')
            lvl = 'ok' if r.returncode == 0 and not quedan else ('error' if r.returncode == 2 else 'aviso')
            self.ev(lvl, f'Reservatron en {proy}: {txt} ({time.time() - t0:.0f} s). {len(pend) - len(quedan)} de {len(pend)} archivo(s) pasaron a Reservados.'
                         + (f' {resumen}' if resumen else ''))
            if r.returncode == 2: self.alerta(f'Reservatron en {proy} no pudo trabajar: {resumen or "revise SAP"}')
            if extra and all(os.path.exists(p) for _, l in trabajos[1:] for p in l) and len(quedan) < len(pend) and \
                    any(not os.path.exists(p) for p in trabajos[0][1]):
                self.alerta(f'El Reservatron de {nombre(sdir)} no cargó las otras carpetas: actualícelo a la versión con "--extra" '
                            f'o ponga juntar_carpetas = no en config.ini.')
            for q in quedan: self.alerta(f'Quedó en Solicitados sin procesar: {q}')
        except subprocess.TimeoutExpired:
            self.ev('error', f'{os.path.basename(exe)} superó {self.c.exe_timeout // 60} min en {donde}; se dejó de esperar.')
        except Exception as e:
            self.ev('error', f'No se pudo ejecutar {exe}: {e}')

    @staticmethod
    def resumen_reservatron(sdir):
        """Última línea RESUMEN del Reservatron_auto.log de esa carpeta."""
        try:
            with open(os.path.join(sdir, 'Reservatron_auto.log'), encoding='utf-8', errors='replace') as f:
                lineas = f.readlines()[-60:]
            for l in reversed(lineas):
                if l.startswith('RESUMEN:'): return l.strip()
        except Exception:
            pass
        return ''

    def pendientes_de_la_app(self, D, K):
        """Excel en Solicitados de solicitudes que en la app siguen 'Exportada' (sin reserva aún).
        No depende del archivo de estado: sirve aunque el bot se haya reiniciado o movido de carpeta."""
        out = []
        for s in D.sol:
            if s.get('estado') != 'Exportada': continue
            h = s.get('header') or {}
            if not self.c.automatiza(h.get('sistema')): continue
            try:
                pdir = K.proyecto(h.get('proyecto'))
                sdir = K.sistema(pdir, self.c.carpeta_de(h.get('sistema'))) if pdir else None
                if not sdir: continue
                p = os.path.join(K.subdir(sdir, self.c.sub_sol), archivo_de(s, self.c.tz))
                if os.path.exists(p): out.append(p)
            except Exception as e:
                log.debug(f'pendientes_de_la_app: {e}')
        return out

    def carpetas_a_ejecutar(self, exportadas, K, forzar, D=None):
        """Carpetas donde correr el Reservatron: las que recibieron Excel en este ciclo y, para reintentar,
        las que aún tienen en Solicitados algún Excel que dejó el bot (nunca por archivos ajenos)."""
        exp = self.st.setdefault('exportados', {})
        if D is not None:
            for p in self.pendientes_de_la_app(D, K):
                if p not in exp:
                    exp[p] = now_iso()
                    log.info(f'Pendiente en Solicitados (solicitud Exportada en la app): {p}')
        for pth in list(exp):
            if not os.path.exists(pth): del exp[pth]
        carp = set(exportadas)
        ahora = datetime.now(timezone.utc)
        for pth in exp:
            sdir = os.path.dirname(os.path.dirname(pth))
            ult = parse_iso(self.st.get('intentos', {}).get(sdir))
            if forzar or (self.c.reintentar > 0 and (not ult or (ahora - ult).total_seconds() > self.c.reintentar * 60)):
                if sdir not in carp:
                    log.info(f'Reintento en {os.path.basename(os.path.dirname(sdir))}: queda {os.path.basename(pth)} en Solicitados.')
                carp.add(sdir)
            elif sdir not in carp and self.c.reintentar > 0:
                falta = self.c.reintentar - (ahora - ult).total_seconds() / 60
                log.info(f'Pendiente en {os.path.basename(os.path.dirname(sdir))}: se reintenta en {max(0, falta):.0f} min ({os.path.basename(pth)})')
        return carp

    # ── 3. reservados ──
    def leer_reservados(self, D, K):
        desde = parse_fecha(self.st['procesar_desde'] + (':00' if len(self.st['procesar_desde']) == 16 else '')) or parse_fecha(self.st['procesar_desde'] + ' 00:00:00')
        n = 0
        for sdir in K.carpetas_sistema():
            rdir = K.subdir(sdir, self.c.sub_res)
            if not os.path.isdir(rdir): continue
            for path in sorted(glob.glob(os.path.join(rdir, '*.xls*'))):
                base = os.path.basename(path)
                if base.startswith('~$') or base.endswith('.tmp'): continue
                try: stt = os.stat(path)
                except OSError: continue
                key = f'{path}|{int(stt.st_mtime)}|{stt.st_size}'
                if key in self.st['procesados']: continue
                if desde and datetime.fromtimestamp(stt.st_mtime) < desde:
                    continue
                if time.time() - stt.st_mtime < ESPERA_COPIA: continue  # aún se está copiando
                try:
                    rows = leer_excel(path)
                except PermissionError:
                    continue
                except Exception as e:
                    self.ev('aviso', f'No se pudo leer {base}: {e}'); self.st['procesados'][key] = {'t': now_iso(), 'r': 'ilegible'}; continue
                if not rows:
                    self.st['procesados'][key] = {'t': now_iso(), 'r': 'vacío'}; continue
                # Excel agrupado (o con columna 'ID solicitud'): cada fila vuelve a SU solicitud
                por_id = {}
                for r in rows:
                    ids = [x.strip() for x in re.split(r'[;,]', str(r.get('idsolicitud') or '')) if x.strip()]
                    for rid in ids:   # posición consolidada: la misma reserva/posición vale para cada solicitud que la comparte
                        por_id.setdefault(rid, []).append(dict(r, _compartida=len(ids)) if len(ids) > 1 else r)
                if por_id and all(str(r.get('idsolicitud') or '').strip() for r in rows):
                    partes = []
                    for rid, rr in por_id.items():
                        s = next((x for x in D.sol if x.get('id') == rid), None)
                        if s: partes.append((s, rr, 'ID de la solicitud' + (f' (carga agrupada de {len(por_id)})' if len(por_id) > 1 else '')))
                        else: self.alerta(f'{base}: la solicitud {rid} ya no existe en la app.')
                else:
                    s, como = buscar_solicitud(rows, D, self.c.tz)
                    partes = [(s, rows, como)] if s else []
                if not partes:
                    self.alerta(f'Excel sin solicitud en la app: {path}')
                    self.st['procesados'][key] = {'t': now_iso(), 'r': 'sin solicitud'}; continue
                todo_ok = True
                for s, rows_s, como in partes:
                    ok, n1 = self.aplicar_excel(s, rows_s, base, como)
                    n += n1; todo_ok = todo_ok and ok
                if todo_ok and not self.c.prueba:
                    self.st['procesados'][key] = {'t': now_iso(), 'r': ','.join(x[0]['id'] for x in partes)}
        return n

    def aplicar_excel(self, s, rows, base, como):
        """Pasa a la solicitud las reservas de sus filas del Excel devuelto. Devuelve (ok, 1 si actualizó)."""
        h = s.get('header') or {}; ref = f"{h.get('proyecto')} · {h.get('sistema')} · Pos {h.get('pos') or '—'}"
        n = 0
        ok = False
        for intento in range(3):
            nR, nB, nSin, noenc, cambio = aplicar_reservas(s, rows)
            if not cambio:
                ok = True; break
            det = f'{nR} reservado(s)' + (f', {nB} bloqueado(s)' if nB else '') + (f', {nSin} sin número' if nSin else '') + (f', {len(noenc)} código(s) no encontrados' if noenc else '')
            self.hist(s, f'🤖 Bot: actualizó reserva desde {base} ({det})')
            if self.guardar_sol(s, ['items', 'estado', 'historial'], f'Actualizaría {ref} desde {base}: {det}'):
                if not self.c.prueba:
                    self.ev('ok', f'Reserva registrada: {ref} ← {base} ({det}; asociada por {como}){" → Reservada" if s.get("estado") == "Reservada" else ""}')
                if noenc: self.alerta(f'{base}: códigos que no están en la solicitud: {", ".join(noenc[:8])}')
                ok = True; n += 1; break
            s2 = self.fs.leer('solicitudes/' + s['id'])
            if not s2: break
            s.clear(); s.update(s2)
        return ok, n

    # ── estado en la app ──
    def actualizar_actividades(self, D, forzar=False):
        """Cada N minutos descarga de SAP las actividades de cada embarcación con código de proyecto y las deja en la app
        (colección sapActividades). La app compara y avisa al administrador las nuevas o renombradas para revisar."""
        if not self.c.act_on: return 0
        ult = parse_iso(self.st.get('act_ultima'))
        if not forzar and ult and (datetime.now(timezone.utc) - ult).total_seconds() < self.c.act_cada * 60: return 0
        embs = [e for e in D.emb if str(e.get('estado') or 'Activo') != 'Cerrado'
                and str(e.get('codigoSap') or (e.get('sap') or {}).get('proyecto') or '').strip()]
        if not embs:
            self.st['act_ultima'] = now_iso(); return 0
        self.estado_app('trabajando', f'Descargando actividades de SAP ({len(embs)} proyecto(s))…')
        try:
            principal = DescargaSAP(self.c)
        except Exception as e:
            self.alerta(f'Actividades SAP: no se pudo conectar a SAP ({e}). Se reintenta en el próximo ciclo.'); return 0
        import threading, pythoncom
        nv = min(self.c.act_ventanas, len(embs))
        ventanas = [None]                                   # None = la ventana principal
        for _ in range(nv - 1):
            try: ventanas.append(principal.abrir_ventana())
            except Exception as ex:
                log.warning(f'Actividades: no se pudo abrir otra ventana de SAP ({ex}); se sigue con {len(ventanas)}.'); break
        if len(ventanas) > 1:
            log.info(f'Actividades: {len(embs)} proyecto(s) en {len(ventanas)} ventanas de SAP en paralelo.')
        cola, lock, resultados = list(embs), threading.Lock(), []

        def trabajador(sid):
            pythoncom.CoInitialize()
            try:
                d = DescargaSAP(self.c, sid)
                while True:
                    with lock:
                        if not cola: break
                        e = cola.pop(0)
                    cod = str(e.get('codigoSap') or (e.get('sap') or {}).get('proyecto')).strip().upper()
                    try:
                        destino, grafos, proyecto = d.descargar(cod, e.get('nombre'))
                        resultados.append((e, cod, destino, grafos, proyecto, None))
                    except Exception as ex:
                        resultados.append((e, cod, None, None, None, ex)); log.debug(traceback.format_exc())
                d.cerrar_ventana()
            except Exception as ex:
                log.warning(f'Actividades: error en la ventana {sid or "principal"}: {ex}')
            finally:
                pythoncom.CoUninitialize()

        if len(ventanas) == 1:
            trabajador(None)
        else:
            hilos = [threading.Thread(target=trabajador, args=(sid,), daemon=True) for sid in ventanas]
            for h in hilos: h.start(); time.sleep(1.5)
            for h in hilos: h.join()
        n = 0
        for e, cod, destino, grafos, proyecto, ex in resultados:
            if ex is not None:
                self.alerta(f"Actividades {e.get('nombre')} ({cod}): {ex}"); continue
            try:
                nops = sum(len(g['ops']) for g in grafos)
                previo = self.fs.leer(f"sapActividades/{e['id']}") or {}
                if json.dumps(previo.get('grafos') or [], sort_keys=True) == json.dumps(grafos, sort_keys=True):
                    log.info(f"Actividades {e.get('nombre')} ({cod}): sin cambios en SAP ({len(grafos)} grafos, {nops} operaciones).")
                    if not self.c.prueba:
                        self.fs.escribir(f"sapActividades/{e['id']}", {'revisado': now_iso()}, campos=['revisado'])
                else:
                    log.info(f"Actividades {e.get('nombre')} ({cod}): {len(grafos)} grafos, {nops} operaciones → enviadas a la app para revisión.")
                    if not self.c.prueba:
                        self.fs.escribir(f"sapActividades/{e['id']}", {'proyecto': proyecto or cod, 'embarcacion': e.get('nombre'), 'fecha': now_iso(),
                                                                        'revisado': now_iso(), 'archivo': os.path.basename(destino), 'grafos': grafos, 'nOps': nops})
                n += 1
            except Exception as ex2:
                self.alerta(f"Actividades {e.get('nombre')} ({cod}): {ex2}")
        self.st['act_ultima'] = now_iso()
        return n

    def estado_app(self, fase, detalle=''):
        if self.c.prueba: return
        data = {'version': VERSION, 'pc': self.pc, 'usuarioWindows': self.win_user, 'ultimoContacto': now_iso(),
                'fase': fase, 'detalle': detalle, 'intervaloMin': self.c.intervalo, 'sistemas': [self.c.desc],
                'raices': self.c.raices, 'ejecutaExe': self.c.ejecutar_exe, 'ultimoCiclo': self.st.get('ultimo_ciclo', ''),
                'proximoCiclo': self.st.get('proximo_ciclo', ''), 'ultimoError': self.ultimo_error,
                'log': self.eventos[-40:], 'alertas': self.alertas[:30], 'resumen': self.st.get('resumen', {})}
        try:
            self.fs.escribir('botEstado/estado', data)
        except Exception as e:
            log.warning(f'No se pudo publicar el estado en la app: {e}')

    def orden_pendiente(self):
        try:
            o = self.fs.leer('botEstado/orden')
        except Exception:
            return False
        p = (o or {}).get('pedido') or ''
        if p and p > self.st.get('ultima_orden', ''):
            self.st['ultima_orden'] = p
            self.ev('info', f'"Ejecutar ahora" solicitado desde la app por {(o or {}).get("por") or "?"}.')
            return True
        return False

    # ── ciclo completo ──
    def ciclo(self, forzar_exe=False):
        self.alertas = []
        t0 = time.time()
        try:
            self.estado_app('trabajando', 'Revisando solicitudes y carpetas…')
            K = Carpetas(self.c)
            if not K.raices_ok:
                raise RuntimeError(f'No se puede acceder a la carpeta de reservas ({"; ".join(self.c.raices)}). ¿Está conectada la unidad Z:?')
            D = Datos(self.fs)
            exp = self.exportar(D, K) if self.c.exportar else set()
            if not self.c.ejecutar_exe and (exp or self.st.get('exportados')):
                log.warning('ejecutar_exe = no en config.ini: hay Excel en Solicitados pero el bot no ejecuta el Reservatron.')
            if self.c.ejecutar_exe:
                carp = self.carpetas_a_ejecutar(exp, K, forzar_exe, D)
                self.ejecutar(carp, K, D)
                if carp: D = Datos(self.fs)
            nres = self.leer_reservados(D, K) if self.c.leer_res else 0
            try:
                self.actualizar_actividades(D, forzar=getattr(self, '_forzar_act', False))
            finally:
                self._forzar_act = False
            pend = []
            for sdir in K.carpetas_sistema():
                sd = K.subdir(sdir, self.c.sub_sol)
                for p in glob.glob(os.path.join(sd, '*.xls*')):
                    if not os.path.basename(p).startswith('~$') and time.time() - os.path.getmtime(p) > 3600: pend.append(p)
            for p in pend[:10]: self.alerta(f'En Solicitados hace más de 1 h: {p}')
            self.ultimo_error = ''
            self.st['ultimo_ciclo'] = now_iso()
            self.st['resumen'] = {'exportadas': len(exp), 'reservasLeidas': nres, 'proyectos': len(K.proy), 'seg': round(time.time() - t0)}
            log.info(f'Ciclo terminado en {time.time() - t0:.0f} s: {len(exp)} carpeta(s) con exportaciones, {nres} reserva(s) leída(s).')
        except Exception as e:
            self.ultimo_error = f'{type(e).__name__}: {e}'
            self.ev('error', f'Error en el ciclo: {e}'); log.debug(traceback.format_exc())
        finally:
            self.st['proximo_ciclo'] = (datetime.now(timezone.utc) + timedelta(minutes=self.c.intervalo)).isoformat(timespec='seconds').replace('+00:00', 'Z')
            if not self.c.prueba: self.guardar_estado()
            self.estado_app('esperando', '')

    def correr(self, una_vez=False):
        self.ev('info', f'Bot de reservas v{VERSION} iniciado en {self.pc} ({self.win_user}). Automatiza: {self.c.desc}. Cada {self.c.intervalo} min.'
                        + (' MODO PRUEBA: no se escribe nada.' if self.c.prueba else ''))
        self.orden_pendiente()  # descarta órdenes antiguas
        while True:
            self.ciclo()
            if una_vez: return
            fin = time.time() + self.c.intervalo * 60; ult_hb = time.time()
            while time.time() < fin:
                time.sleep(30)
                if self.orden_pendiente():
                    self._forzar_act = True   # "Ejecutar ahora" también descarga las actividades de SAP
                    self.ciclo(forzar_exe=True); fin = time.time() + self.c.intervalo * 60
                if time.time() - ult_hb > 300:
                    self.estado_app('esperando', ''); ult_hb = time.time()

def diagnostico(cfg):
    print(f'\n=== Diagnóstico del bot (no escribe nada) ===\nUsuario: {cfg.usuario}@{cfg.dominio} · Proyecto Firebase: {cfg.project}')
    fs = FS(cfg); D = Datos(fs); K = Carpetas(cfg)
    print(f'\nRaíces: ' + '; '.join(f'{r} [{"OK" if os.path.isdir(r) else "NO EXISTE"}]' for r in cfg.raices))
    print(f'Carpetas de proyecto encontradas: {len(K.proy)}')
    from collections import Counter
    print(f'\nSolicitudes que ve el bot: {len(D.sol)}  ' + ', '.join(f'{k}: {v}' for k, v in Counter(s.get("estado") for s in D.sol).most_common()))
    for s in D.sol:
        if s.get('estado') not in ('Validada', 'Exportada', 'Enviada'): continue
        h = s.get('header') or {}
        pdir = K.proyecto(h.get('proyecto')); sdir = K.sistema(pdir, cfg.carpeta_de(h.get('sistema'))) if pdir else None
        print(f'\n• [{s.get("estado")}] {h.get("proyecto")} · sistema "{h.get("sistema")}" · grafo {h.get("grafo") or "—"} · Pos {h.get("pos") or "—"} · {len(s.get("items") or [])} materiales')
        print(f'    se automatiza: {"SÍ" if cfg.automatiza(h.get("sistema")) else "NO"} · carpeta proyecto: {pdir or "NO ENCONTRADA"}'
              f' · carpeta destino: {sdir or "NO ENCONTRADA (" + cfg.carpeta_de(h.get("sistema")) + ")"}')
        if sdir:
            sol_dir = K.subdir(sdir, cfg.sub_sol); nom = archivo_de(s, cfg.tz)
            print(f'    Excel esperado: {nom} → {"ESTÁ en Solicitados" if os.path.exists(os.path.join(sol_dir, nom)) else ("ya en Reservados" if os.path.exists(os.path.join(K.subdir(sdir, cfg.sub_res), nom)) else "NO está en Solicitados ni en Reservados")}')
    print('\n=== Excel que hay ahora en las carpetas Solicitados ===')
    for sdir in K.carpetas_sistema():
        for p in sorted(glob.glob(os.path.join(K.subdir(sdir, cfg.sub_sol), '*.xls*'))):
            if not os.path.basename(p).startswith('~$'): print(f'  {p}')
    print(f'\n=== Configuración que está usando ({os.path.abspath(cfg.ruta) if hasattr(cfg, "ruta") else "config.ini"}) ===')
    print(f'  intervalo_minutos = {cfg.intervalo} · reintentar_minutos = {cfg.reintentar} · exportar = {"si" if cfg.exportar else "no"}'
          f' · ejecutar_exe = {"si" if cfg.ejecutar_exe else "NO  <-- con esto el bot NUNCA ejecuta el Reservatron"}')
    print(f'  ejecutable = {cfg.exe_patron} · argumentos = {" ".join(cfg.exe_args)}')
    for sdir in K.carpetas_sistema():
        sol = [p for p in glob.glob(os.path.join(K.subdir(sdir, cfg.sub_sol), '*.xls*')) if not os.path.basename(p).startswith('~$')]
        if sol:
            print(f'  {sdir}: {len(sol)} Excel en Solicitados · ejecutable encontrado: {K.exe(sdir) or "NINGUNO  <-- no puede ejecutar"}')
    est = os.path.join(BASE, 'estado_bot.json')
    print(f'\nArchivo de estado del bot: {est} [{"existe" if os.path.exists(est) else "NO EXISTE"}]')
    try:
        with open(est, encoding='utf-8') as f: st = json.load(f)
        for p, t in (st.get('exportados') or {}).items():
            print(f'  anotado como exportado: {p} ({t}) {"" if os.path.exists(p) else "[ya no existe]"}')
        for d, t in (st.get('intentos') or {}).items():
            print(f'  último intento en {d}: {t}')
    except Exception as e:
        print(f'  (no se pudo leer: {e})')
    print()

def main():
    ap = argparse.ArgumentParser(description='Bot de reservas — Pedidos de Material TASA')
    ap.add_argument('--config', default=os.path.join(BASE, 'config.ini'))
    ap.add_argument('--una-vez', action='store_true', help='Un solo ciclo y termina')
    ap.add_argument('--prueba', action='store_true', help='No escribe en la app ni en carpetas, no ejecuta el .exe')
    ap.add_argument('--diagnostico', action='store_true', help='Lista las solicitudes que ve el bot y las carpetas que encuentra')
    ap.add_argument('--actividades', action='store_true', help='Solo descarga ahora las actividades de SAP de todas las embarcaciones con código y termina')
    a = ap.parse_args()
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)-7s %(message)s', datefmt='%Y-%m-%d %H:%M:%S',
                        handlers=[logging.StreamHandler(sys.stdout),
                                  RotatingFileHandler(os.path.join(BASE, 'bot_reservas.log'), maxBytes=2_000_000, backupCount=3, encoding='utf-8')])
    try:
        cfg = Cfg(a.config, prueba=a.prueba or a.diagnostico)
        if a.diagnostico:
            diagnostico(cfg); return
        if a.actividades:
            cfg.act_on = True
            b = Bot(cfg); n = b.actualizar_actividades(Datos(b.fs), forzar=True)
            if not cfg.prueba: b.guardar_estado()
            log.info(f'Descarga de actividades terminada: {n} proyecto(s).'); return
        Bot(cfg).correr(una_vez=a.una_vez)
    except KeyboardInterrupt:
        log.info('Bot detenido por el usuario.')
    except SystemExit as e:
        log.error(str(e));
        if not a.una_vez: input('Enter para salir…')
        sys.exit(1)

if __name__ == '__main__':
    main()
