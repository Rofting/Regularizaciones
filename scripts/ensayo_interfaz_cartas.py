import ctypes
import json
import os
import sqlite3
import subprocess
import sys
import time
import unicodedata
from contextlib import closing
from pathlib import Path

ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
import psutil
import pyautogui as mouse
import pytesseract
import win32con
import win32gui
import win32process
from PIL import ImageGrab, ImageOps

def norm(value):
    return ''.join(c for c in unicodedata.normalize('NFKD', value).lower() if c.isalnum())

def wait(fn, label, timeout=30):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        value = fn()
        if value:
            return value
        time.sleep(0.25)
    print('Ventana activa', win32gui.GetWindowText(win32gui.GetForegroundWindow()), flush=True)
    raise AssertionError('No se pudo comprobar: ' + label)

def pids():
    return {p.pid for p in psutil.process_iter(['exe'], ad_value='')
            if os.path.normcase(p.info.get('exe') or '') == os.path.normcase(str(exe))}

def window(match):
    result = []
    expected = pids()
    def visit(handle, unused):
        if win32gui.IsWindowVisible(handle) and win32process.GetWindowThreadProcessId(handle)[1] in expected:
            if match(norm(win32gui.GetWindowText(handle))):
                result.append(handle)
        return True
    win32gui.EnumWindows(visit, None)
    return next(iter(result), None)

def named(title):
    return wait(lambda: window(lambda text: text == norm(title)), title)

def bounds(handle):
    x, y = win32gui.ClientToScreen(handle, (0, 0))
    _, _, w, h = win32gui.GetClientRect(handle)
    return x, y, w, h

def snap(label):
    ImageGrab.grab().save(out / (label + '.png'))

def words(handle, mode=11, header=False):
    x, y, width, height = bounds(handle)
    if header:
        width, height = min(width, 800), min(height, 350)
    view = ImageGrab.grab(bbox=(x, y, x + width, y + height)).convert('L')
    view = ImageOps.autocontrast(view.resize((width * 2, height * 2)))
    data = pytesseract.image_to_data(view, lang='eng', config=f'--psm {mode}', output_type=pytesseract.Output.DICT, timeout=12)
    return [(norm(word), x + (data['left'][i] + data['width'][i]/2)/2, y + (data['top'][i] + data['height'][i]/2)/2)
            for i, word in enumerate(data['text']) if norm(word)]

def top_left(handle):
    win32gui.SetWindowPos(handle, 0, 3, 5, 0, 0, win32con.SWP_NOSIZE | win32con.SWP_NOZORDER | win32con.SWP_NOACTIVATE)
    time.sleep(.4)


def screen_mode():
    import win32api
    modes = []
    for i in range(500):
        try:
            mode = win32api.EnumDisplaySettings(None, i)
        except Exception:
            break
        if 1280 <= mode.PelsWidth <= 1920 and 850 <= mode.PelsHeight <= 1080 and mode.BitsPerPel == 32:
            modes.append(mode)
    if modes:
        mode = max(modes, key=lambda x: (x.PelsWidth*x.PelsHeight, x.DisplayFrequency))
        print('Pantalla', mode.PelsWidth, mode.PelsHeight, win32api.ChangeDisplaySettings(mode, 0), flush=True)
    print('Resolucion efectiva', mouse.size(), flush=True)



exe=Path(sys.argv[1]).resolve();profiles=Path(sys.argv[2]).resolve();out=Path(sys.argv[3]).resolve();out.mkdir(exist_ok=True,parents=True)
pytesseract.pytesseract.tesseract_cmd=os.environ['TESSERACT_CMD']
import pdfplumber,re
from contextlib import closing

def start_profile(key):
    p=subprocess.Popen([str(exe)],cwd=exe.parent,env={**os.environ,'REGULARIZACIONES_HOME':str(profiles/key)})
    root=wait(lambda:window(lambda t:t.startswith('regularizacio')),'Ventana principal del ejecutable',90)
    time.sleep(2)
    welcome=window(lambda t:t==norm('Datos del despacho'))
    if welcome: win32gui.PostMessage(welcome,win32con.WM_CLOSE,0,0)
    win32gui.ShowWindow(root,win32con.SW_MAXIMIZE);time.sleep(1)
    return p,root

def text_point(handle,phrase):
    expected=[norm(w) for w in phrase.split()]
    for mode in (11,6):
        data=words(handle,mode)
        for anchor,x,y in data:
            if anchor!=expected[0]: continue
            line=sorted(((cx,cy,w) for w,cx,cy in data if cx>=x-3 and abs(cy-y)<10),key=lambda obj:obj[0])
            if [r[2] for r in line[:len(expected)]]==expected: return x,y
    return None

def press_text(handle,phrase):
    point=wait(lambda:text_point(handle,phrase),phrase,25)
    print('CLIC EN TEXTO',phrase,point,flush=True);mouse.click(*point);time.sleep(.4)

def confirm_letters(handle):
    x,y,w,h=bounds(handle)
    screen=ImageGrab.grab(bbox=(x,y,x+w,y+h)).convert('RGB')
    strip=screen.crop((0,int(h*.75),w,h)); mask=strip.convert('L')
    mask.putdata([255 if rgb==(15,118,110) else 0 for rgb in strip.getdata()]); box=mask.getbbox()
    assert box and 80<=box[2]-box[0]<=260 and 14<=box[3]-box[1]<=70,box
    crop=strip.crop(box).convert('L').point(lambda p:0 if p>175 else 255)
    crop=ImageOps.expand(crop.resize((crop.width*3,crop.height*3)),border=15,fill='white')
    label=pytesseract.image_to_string(crop,lang='eng',config='--psm 7');print('BOTON',label.strip(),box,flush=True)
    assert 'generarcartas' in norm(label),label
    mouse.click(x+(box[0]+box[2])//2,y+int(h*.75)+(box[1]+box[3])//2)



def check_modal(handle,title,filename):
    top_left(handle);time.sleep(.65)
    found=''
    for mode in (6,11):
        found=''.join(w for w,x,y in words(handle,mode))
        if norm(filename) in found:break
    assert norm(filename) in found,(title,filename,found)
    snap('ventana-'+filename.split('.')[0]);return dict(ventana=win32gui.GetWindowText(handle),archivo=filename)

def get_pdf(result,code,who,billed,actual,amount):
    import shutil
    import pymupdf
    from decimal import Decimal
    from docx import Document
    to_decimal = lambda v: Decimal(v.replace('.', '').replace(',', '.'))
    owner_expected = {'1 11': ('Total a pagar','Se cargará','Alto','30 m³'),
                      '11 1': ('Saldo a su favor','Se descontará','Bajo','10 m³')}
    title, action, band, units = owner_expected[code]
    balance = to_decimal(actual) - to_decimal(billed)
    assert abs(balance) == to_decimal(amount) and (balance > 0) == (code == '1 11')
    word = Document(result.with_suffix('.docx'))
    labels = [t for t in word.tables if t.cell(0,0).text.splitlines()[0] == title]
    assert len(labels) == 1 and labels[0].cell(0,1).text == amount + ' €'
    assert action in labels[0].cell(0,0).text
    table = next(t for t in word.tables if t.cell(0,0).text == 'Concepto')
    assert [c.text for c in table.rows[0].cells] == ['Concepto','Cobrado','Coste real','Diferencia']
    sign = '+' if balance > 0 else '−'
    assert [c.text for c in table.rows[-1].cells] == ['TOTAL',billed+' €',actual+' €',sign+' '+amount+' €']
    with pymupdf.open(result) as pdf:
        assert len(pdf)==1,(result,len(pdf))
        page=pdf[0];assert abs(page.rect.width-595.28)<1 and abs(page.rect.height-841.89)<1
        info=page.get_text('dict'); spans=[sp for block in info['blocks'] if 'lines' in block for line in block['lines'] for sp in line['spans']]
        text=' '.join(s['text'].strip() for s in spans);assert 'Vivienda '+code in text and 'Vecino '+code in text,text
        hit=next(s for s in spans if s['text'].strip()==title); big=[s for s in spans if s['size']>=23.5 and s['text'].strip()==amount+' €'];assert len(big)==1,text
        amount_run=big[0];assert hit['color']==amount_run['color']==0x003C81
        pos=lambda phrase:next(s['bbox'][1] for s in spans if phrase in s['text'])
        assert abs(hit['bbox'][1]-amount_run['bbox'][1])<24 and hit['bbox'][2]<amount_run['bbox'][0]
        assert action in text and hit['bbox'][1]<pos('Concepto')<pos('TOTAL')<pos('La Administración')<pos('Cobrado y coste real')
        assert 'Su vivienda: '+band+' ('+units+')' in text,text
        assert all(0<=s['bbox'][0]<s['bbox'][2]<=page.rect.width+.5 for s in spans if s['text'].strip())
        assert len(page.get_images())>=3, 'Falta el logo o una gráfica'
        page.get_pixmap(matrix=pymupdf.Matrix(1.7,1.7)).save(out/(result.stem+'.png'))
        (out/(result.stem+'.txt')).write_text(page.get_text(),encoding='utf-8')
    shutil.copyfile(result,out/result.name)
    return dict(vivienda=code,saldo=title,euros=amount,cobrado=billed,coste_real=actual,franja=band,consumo=units,paginas=1,A4=True,puntos=amount_run['size'],pdf=result.name)

def close_window(p,h):
    win32gui.PostMessage(h,win32con.WM_CLOSE,0,0); assert p.wait(timeout=55)==0

def run():
    screen_mode()
    evidence=[]
    p,root=start_profile('cartas');snap('expediente-conciliado')
    press_text(root,'Generar cartas');dlg=named('Preparar cartas');top_left(dlg);snap('selector');confirm_letters(dlg)
    def result_ready():
        h=window(lambda t:t==norm('Cartas disponibles'))
        if h:return h
        bad=window(lambda t:t in (norm('Sin cartas disponibles'),norm('Cartas pendientes de revisión')))
        if bad: raise AssertionError('Resultado inesperado: '+win32gui.GetWindowText(bad))
    h=wait(result_ready,'resultado de dos cartas',160);snap('resultado')
    folder=profiles/'cartas';db=folder/'data'/'gestion.db'
    with closing(sqlite3.connect(db.as_uri()+'?mode=ro',uri=True)) as con:
        rows=con.execute('SELECT p.codigo_vivienda,g.pdf_path,g.status FROM generated_letters g JOIN propietarios p USING(id_propietario) ORDER BY p.codigo_vivienda').fetchall()
    assert len(rows)==2 and all(r[2]=='generated' for r in rows),rows
    data=[]
    for (code,path,status),expected in zip(rows,[('1 11','Importe a pagar','60,00','62,50','2,50'),('11 1','Importe a su favor','44,00','37,50','6,50')]):
        assert code==expected[0] and Path(path).resolve().is_relative_to(folder)
        data.append(get_pdf(Path(path),*expected))
    (out/'verificado.json').write_text(json.dumps(dict(clics=evidence,cartas=data),indent=2,ensure_ascii=False),encoding='utf-8')
    print('PRUEBA FINAL',json.dumps(data,ensure_ascii=False),flush=True)
    no=win32gui.GetDlgItem(h,win32con.IDNO);assert no;win32gui.SendMessage(no,win32con.BM_CLICK,0,0);wait(lambda:not win32gui.IsWindow(h),'cerrar resumen');close_window(p,root)
try:run()
except BaseException:
    snap('error');h=win32gui.GetForegroundWindow()
    print('VENTANA',win32gui.GetWindowText(h),flush=True)
    try: print('OCR',[(t,int(x),int(y)) for t,x,y in words(h,11)],flush=True)
    except Exception:pass
    raise
