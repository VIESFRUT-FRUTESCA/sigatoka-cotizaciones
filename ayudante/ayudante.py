"""Ayudante de Sigatoka Cotizaciones: baja las proformas del correo a Dropbox.

Revisa la bandeja de entrada (solo lectura, no marca como leído, no borra ni envía nada).
Si un correo viene de un proveedor (correos de Ajustes > Proveedores) o el asunto dice
proforma / cotización, sube sus adjuntos (PDF, Excel, fotos) a /sigatoka/proformas en Dropbox
y los anota en /sigatoka/proformas/indice.json. La app los lee con «Buscar proformas en el correo».

Uso:
  python ayudante.py configurar   (una vez: correo, contraseña y permiso de Dropbox)
  python ayudante.py              (revisa el correo; lo corre la tarea programada cada 15 min)

La contraseña y el permiso de Dropbox se guardan cifrados con Windows (DPAPI) en
%USERPROFILE%\\SigatokaAyudante\\secreto.bin: solo este usuario de Windows los puede abrir.
"""
import base64, ctypes, ctypes.wintypes as wt, datetime as dt, email, email.header, email.utils
import getpass, hashlib, imaplib, json, os, re, secrets, sys, unicodedata, urllib.error, urllib.parse, urllib.request, webbrowser

IMAP_HOST = 'mail.viesfrut.net'
DBX_KEY = 'op9snb8kuor4s1r'          # app de Dropbox de los datos (carpeta de la app)
CARPETA = '/sigatoka/proformas'
EXT = ('.pdf', '.xlsx', '.xls', '.csv', '.jpg', '.jpeg', '.png', '.webp')
DIR = os.path.join(os.path.expanduser('~'), 'SigatokaAyudante')
SECRETO = os.path.join(DIR, 'secreto.bin')
ESTADO = os.path.join(DIR, 'estado.json')
LOG = os.path.join(DIR, 'ayudante.log')


def log(*a):
    os.makedirs(DIR, exist_ok=True)
    msg = dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S ') + ' '.join(str(x) for x in a)
    print(msg)
    with open(LOG, 'a', encoding='utf8') as f:
        f.write(msg + '\n')


# ---------- cifrado con Windows (DPAPI) ----------
class BLOB(ctypes.Structure):
    _fields_ = [('cbData', wt.DWORD), ('pbData', ctypes.POINTER(ctypes.c_char))]


def _blob(b):
    buf = ctypes.create_string_buffer(b, len(b))
    return BLOB(len(b), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char))), buf


def dpapi(data, proteger):
    i, _keep = _blob(data)
    o = BLOB()
    fn = ctypes.windll.crypt32.CryptProtectData if proteger else ctypes.windll.crypt32.CryptUnprotectData
    if not fn(ctypes.byref(i), None, None, None, None, 0, ctypes.byref(o)):
        raise OSError('No se pudo ' + ('cifrar' if proteger else 'descifrar') + ' con Windows')
    try:
        return ctypes.string_at(o.pbData, o.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(o.pbData)


def guardar_secreto(d):
    os.makedirs(DIR, exist_ok=True)
    with open(SECRETO, 'wb') as f:
        f.write(dpapi(json.dumps(d).encode('utf8'), True))


def leer_secreto():
    with open(SECRETO, 'rb') as f:
        return json.loads(dpapi(f.read(), False).decode('utf8'))


# ---------- Dropbox ----------
def post(url, data=None, headers=None):
    req = urllib.request.Request(url, data=data, headers=headers or {}, method='POST')
    with urllib.request.urlopen(req, timeout=300) as r:
        return r.read()


def dbx_token(sec):
    j = json.loads(post('https://api.dropboxapi.com/oauth2/token', urllib.parse.urlencode(
        {'grant_type': 'refresh_token', 'refresh_token': sec['dbx_refresh'], 'client_id': DBX_KEY}).encode()))
    return j['access_token']


def dbx_rpc(tok, ep, body):
    return json.loads(post('https://api.dropboxapi.com/2/' + ep, json.dumps(body).encode(),
                           {'Authorization': 'Bearer ' + tok, 'Content-Type': 'application/json'}))


def dbx_arg(o):
    return re.sub(r'[\u007f-￿]', lambda m: '\\u%04x' % ord(m.group(0)), json.dumps(o))


def dbx_down(tok, path):
    try:
        return post('https://content.dropboxapi.com/2/files/download', b'',
                    {'Authorization': 'Bearer ' + tok, 'Dropbox-API-Arg': dbx_arg({'path': path}), 'Content-Type': 'text/plain'})
    except urllib.error.HTTPError as e:
        if e.code == 409:
            return None
        raise


def dbx_up(tok, path, data, modo='add'):
    return json.loads(post('https://content.dropboxapi.com/2/files/upload', data, {
        'Authorization': 'Bearer ' + tok, 'Content-Type': 'application/octet-stream',
        'Dropbox-API-Arg': dbx_arg({'path': path, 'mode': modo, 'autorename': modo == 'add', 'mute': True})}))


# ---------- configurar ----------
def configurar():
    print('Configuración del ayudante de proformas (Sigatoka Cotizaciones)\n')
    for intento in range(5):
        usuario = input('Correo de Viesfrut que recibe las proformas (completo, ej. compras@viesfrut.net): ').strip().lower()
        clave = getpass.getpass('Contraseña de ese correo (no se ve al escribir; Enter al terminar): ')
        print('Probando el correo…')
        try:
            m = imaplib.IMAP4_SSL(IMAP_HOST, 993, timeout=30)
            m.login(usuario, clave)
            m.logout()
            break
        except imaplib.IMAP4.error:
            print('\n  El servidor no aceptó ese correo y contraseña. Revise mayúsculas, que el correo esté completo\n'
                  '  y que sea la misma contraseña con la que entra al webmail de Viesfrut. Intente otra vez.\n')
    else:
        print('No se pudo entrar al correo. Cierre esta ventana y avise.')
        return
    print('Correo OK.\n')
    ver = base64.urlsafe_b64encode(secrets.token_bytes(48)).rstrip(b'=').decode()
    chal = base64.urlsafe_b64encode(hashlib.sha256(ver.encode()).digest()).rstrip(b'=').decode()
    url = 'https://www.dropbox.com/oauth2/authorize?' + urllib.parse.urlencode({
        'client_id': DBX_KEY, 'response_type': 'code', 'code_challenge': chal,
        'code_challenge_method': 'S256', 'token_access_type': 'offline'})
    print('Ahora se abre Dropbox en el navegador. Presione «Permitir» y copie el código que aparece.')
    print(url + '\n')
    webbrowser.open(url)
    code = input('Pegue aquí el código de Dropbox: ').strip()
    j = json.loads(post('https://api.dropboxapi.com/oauth2/token', urllib.parse.urlencode({
        'grant_type': 'authorization_code', 'code': code, 'client_id': DBX_KEY, 'code_verifier': ver}).encode()))
    guardar_secreto({'usuario': usuario, 'clave': clave, 'dbx_refresh': j['refresh_token']})
    tok = dbx_token(leer_secreto())
    dbx_rpc(tok, 'files/get_metadata', {'path': '/sigatoka/config.json'})
    print('\nListo: correo y Dropbox guardados cifrados en', SECRETO)


# ---------- revisar el correo ----------
def norm(s):
    s = unicodedata.normalize('NFD', str(s or '')).encode('ascii', 'ignore').decode().upper()
    return re.sub(r'[^A-Z0-9]', '', s)


def dec(h):
    out = ''
    for t, cs in email.header.decode_header(h or ''):
        out += t.decode(cs or 'utf8', 'replace') if isinstance(t, bytes) else t
    return out


def revisar():
    sec = leer_secreto()
    tok = dbx_token(sec)
    scfg = json.loads(dbx_down(tok, '/sigatoka/config.json') or b'{}')
    correos = {}
    for pv, d in (scfg.get('provCond') or {}).items():
        for e in str((d or {}).get('email') or '').split(','):
            if e.strip():
                correos[e.strip().lower()] = pv
    dominios = {e.split('@')[1]: pv for e, pv in correos.items()
                if '@' in e and e.split('@')[1] not in ('gmail.com', 'hotmail.com', 'outlook.com', 'yahoo.com', 'live.com')}
    est = json.load(open(ESTADO, encoding='utf8')) if os.path.exists(ESTADO) else {}
    m = imaplib.IMAP4_SSL(IMAP_HOST, 993, timeout=60)
    m.login(sec['usuario'], sec['clave'])
    m.select('INBOX', readonly=True)
    r_uv = m.response('UIDVALIDITY')[1][0]
    uv = r_uv.decode() if r_uv else ''
    if est.get('uidvalidity') != uv:
        est = {'uidvalidity': uv, 'ultimo': 0}
    if est['ultimo']:
        typ, d = m.uid('search', None, 'UID %d:*' % (est['ultimo'] + 1))
    else:
        desde = (dt.date.today() - dt.timedelta(days=21)).strftime('%d-%b-%Y')
        typ, d = m.uid('search', None, 'SINCE', desde)
    uids = [int(x) for x in (d[0] or b'').split() if int(x) > est['ultimo']]
    indice = None
    nuevos = 0
    try:
        for uid in uids:
            typ, md = m.uid('fetch', str(uid), '(BODY.PEEK[])')
            raw = next((x[1] for x in md if isinstance(x, tuple)), None)
            if raw:
                g = guardar_mensaje(tok, raw, correos, dominios, indice)
                if g:
                    indice, n = g
                    nuevos += n
            est['ultimo'] = max(est['ultimo'], uid)
    finally:
        try:
            m.logout()
        except Exception:
            pass
        if indice is not None:
            dbx_up(tok, CARPETA + '/indice.json', json.dumps(indice[-500:], ensure_ascii=False).encode('utf8'), 'overwrite')
        os.makedirs(DIR, exist_ok=True)
        json.dump(est, open(ESTADO, 'w', encoding='utf8'))
    log('Revisado: %d correos nuevos, %d proformas' % (len(uids), nuevos))


NO_PROFORMA = re.compile(r'FICHA|TECNICA|SEGURIDAD|MSDS|ETIQUETA|CATALOGO|BROCHURE')


def guardar_mensaje(tok, raw, correos, dominios, indice):
    msg = email.message_from_bytes(raw)
    de = email.utils.parseaddr(msg.get('From', ''))[1].lower()
    asunto = dec(msg.get('Subject', ''))
    pv = correos.get(de) or dominios.get(de.split('@')[-1])
    if not pv and (de.endswith('@viesfrut.net') or not re.search(r'PROFORM|COTIZ', norm(asunto))):
        return None
    try:
        fecha = email.utils.parsedate_to_datetime(msg.get('Date')).astimezone().strftime('%Y-%m-%dT%H:%M')
    except Exception:
        fecha = dt.datetime.now().strftime('%Y-%m-%dT%H:%M')
    n = 0
    for part in msg.walk():
        nombre = dec(part.get_filename() or '')
        low = nombre.lower()
        if not nombre or not low.endswith(EXT) or NO_PROFORMA.search(norm(nombre)):
            continue
        if low.endswith(('.png', '.jpg', '.jpeg', '.webp')) and (re.match(r'image\d+\.', low) or
                                                                 (part.get('Content-ID') and 'attachment' not in str(part.get('Content-Disposition', '')).lower()
                                                                  and len(part.get_payload(decode=True) or b'') < 40000)):
            continue  # logos e imágenes de la firma
        data = part.get_payload(decode=True)
        if not data or len(data) < 2000 or len(data) > 15_000_000:
            continue
        if indice is None:
            indice = json.loads(dbx_down(tok, CARPETA + '/indice.json') or b'[]')
        limpio = re.sub(r'[\\/:*?"<>|]+', '_', nombre)[-80:]
        path = '%s/%s_%s_%s' % (CARPETA, fecha.replace(':', '').replace('-', ''), norm(pv or de.split('@')[0])[:20], limpio)
        try:
            r = dbx_up(tok, path, data, 'overwrite')
        except Exception as e:
            log('No se pudo subir', nombre, repr(e)[:120])
            continue
        indice[:] = [x for x in indice if x['path'].lower() != r['path_display'].lower()]
        indice.append({'path': r['path_display'], 'nombre': nombre, 'prov': pv or '', 'de': de,
                       'asunto': asunto[:150], 'fecha': fecha})
        n += 1
        log('Proforma guardada:', pv or de, '-', nombre)
    if n == 0:  # sin adjunto: los precios vienen escritos en el correo
        cuerpo = texto_correo(msg)
        if re.search(r'\d+[.,]\d{2}', cuerpo):
            if indice is None:
                indice = json.loads(dbx_down(tok, CARPETA + '/indice.json') or b'[]')
            nombre = re.sub(r'[\\/:*?"<>|]+', '_', asunto or 'correo')[:70] + '.txt'
            path = '%s/%s_%s_%s' % (CARPETA, fecha.replace(':', '').replace('-', ''), norm(pv or de.split('@')[0])[:20], nombre)
            r = dbx_up(tok, path, cuerpo.encode('utf8'), 'overwrite')
            indice[:] = [x for x in indice if x['path'].lower() != r['path_display'].lower()]
            indice.append({'path': r['path_display'], 'nombre': 'Texto del correo: ' + nombre, 'prov': pv or '', 'de': de,
                           'asunto': asunto[:150], 'fecha': fecha})
            n += 1
            log('Cotización en el texto del correo:', pv or de, '-', asunto)
    return (indice, n) if indice is not None else None


def texto_correo(msg):
    plano, html = '', ''
    for part in msg.walk():
        if part.get_filename():
            continue
        ct = part.get_content_type()
        if ct in ('text/plain', 'text/html'):
            try:
                raw = part.get_payload(decode=True) or b''
            except Exception:
                continue
            try:
                t = raw.decode(part.get_content_charset() or 'utf8')
            except (UnicodeDecodeError, LookupError):
                t = raw.decode('cp1252', 'replace')
            if ct == 'text/plain':
                plano += t
            else:
                html += t
    if not plano.strip() and html:
        import html as H
        t = re.sub(r'(?is)<(script|style).*?</\1>', '', html)
        t = re.sub(r'(?i)</(tr|p|div|li|h\d)>|<br\s*/?>', '\n', t)
        t = re.sub(r'(?i)</t[dh]>', ' ', t)
        plano = H.unescape(re.sub(r'<[^>]+>', '', t))
    plano = re.split(r'\n\s*(?:De|From):\s', plano)[0]  # sin el correo citado
    return '\n'.join(x.strip() for x in plano.splitlines() if x.strip())

if __name__ == '__main__':
    try:
        if len(sys.argv) > 1 and sys.argv[1] == 'configurar':
            configurar()
        else:
            revisar()
    except Exception as e:
        log('ERROR:', repr(e)[:300])
        sys.exit(1)
