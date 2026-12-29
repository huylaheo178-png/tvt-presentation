from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from pathlib import Path
from urllib.parse import quote, unquote
import json, os, secrets, subprocess, threading, time, webbrowser, sys, re
from updater import Session

bundle = Path(__file__).resolve().parent
session = Session(Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else bundle, bundle)
root = session.root
interface = session.app / "MO TRINH CHIEU.html"
if not interface.is_file():
    interface = Path(__file__).resolve().parent / "MO TRINH CHIEU.html"
data_root = Path(os.environ.get("HOINGHI_DATA") or (root / "Du-lieu"))
for argument in sys.argv[1:]:
    if re.fullmatch(r"--event=[A-Za-z0-9_-]{1,64}", argument):
        data_root = data_root / "Su-kien" / argument.split("=",1)[1]
        break
data_root.mkdir(parents=True, exist_ok=True)
main = data_root / "_trong.pptx"
decks = [main]
opening_deck=data_root/'_trong.pptx'
directory = data_root / "Slides"
files = {"":interface}
types = {".m4a":"audio/mp4",".html":"text/html; charset=utf-8",".mp3":"audio/mpeg",".mp4":"video/mp4",".jpg":"image/jpeg"}
prefix = "/" + secrets.token_urlsafe(22) + "/"
lock = threading.Lock()
# Use an existing Windows sound to test the browser output without event media.
windows_sound = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "Media" / "Windows Notify System Generic.wav"
if windows_sound.is_file():
    files["diagnostic-sound.wav"] = windows_sound
    types[".wav"] = "audio/wav"

def refresh():
    for folder in (directory,):
        for path in sorted(folder.glob("*.pptx")):
            if path not in decks and not path.name.startswith("~$") and path.is_file():
                decks.append(path)
refresh()

import hashlib
import backdrops
backdrops.DRUM_DECK = backdrops.local_drum_deck(root)
import shutil
import tempfile
from zipfile import ZipFile, BadZipFile
from xml.etree import ElementTree

cache = directory / "Anh-trinh-chieu"
cache.mkdir(parents=True,exist_ok=True)
catalog = {}
pending = set()
guard = threading.Lock()
export_script = """
$ErrorActionPreference='Stop'
$app=New-Object -ComObject PowerPoint.Application
$deck=$app.Presentations.Open($env:HOINGHI_INPUT,-1,0,0)
try {
    $width=$deck.PageSetup.SlideWidth
    $height=$deck.PageSetup.SlideHeight
    $scale=[Math]::Min(1920/$width,1080/$height)
    foreach($slide in $deck.Slides){
        $output=Join-Path $env:HOINGHI_OUTPUT ("{0}.jpg" -f $slide.SlideIndex)
        $slide.Export($output,'JPG',[int]($width*$scale),[int]($height*$scale))
    }
} finally {
    $deck.Close()
}
"""
def slides_for(path):
    with path.open("rb") as stream:
        key = hashlib.file_digest(stream,"sha256").hexdigest()
    result = cache / key
    with ZipFile(path) as archive:
        if any(n.lower().endswith("vbaproject.bin") for n in archive.namelist()):
            raise ValueError("Macro")
        xml = ElementTree.fromstring(archive.read("ppt/presentation.xml"))
        count = len(xml.findall("./{*}sldIdLst/{*}sldId"))
    if not count:
        raise ValueError("No slides")
    if not result.exists():
        with tempfile.TemporaryDirectory(dir=cache) as temp:
            copy = Path(temp)/"source.pptx"
            shutil.copyfile(path,copy)
            output = Path(temp)/"pages"
            output.mkdir()
            subprocess.run(["powershell.exe","-NoProfile","-STA","-Command",export_script],
                           env=dict(os.environ,HOINGHI_INPUT=str(copy),HOINGHI_OUTPUT=str(output)),
                           creationflags=subprocess.CREATE_NO_WINDOW,check=True,timeout=240,capture_output=True)
            for i in range(1,count+1):
                if (output/f"{i}.jpg").stat().st_size < 100:
                    raise ValueError("Empty page")
            try:
                output.rename(result)
            except FileExistsError:
                pass
    urls = []
    for i in range(1,count+1):
        url=f"slides/{key}/{i}.jpg"
        files[url]=result/f"{i}.jpg"
        urls.append(url)
    return urls

def scan():
    while True:
        with guard:
            candidates=list(decks[1:])
        for path in candidates:
            try:
                stat=path.stat()
                signature=(stat.st_size,stat.st_mtime_ns)
            except OSError:
                continue
            with guard:
                if catalog.get(path,{}).get("signature")==signature:
                    continue
                pending.add(path)
            try:
                pages=slides_for(path)
                entry={"signature":signature,"pages":pages}
                try:
                    entry["motion"]=backdrops.register(path,files[pages[0]].parent,files)
                except Exception:
                    # An optional animation can never make a static page unavailable.
                    entry["motion"]={}
            except Exception:
                entry={"signature":signature,"error":True}
            with guard:
                catalog[path]=entry
                pending.discard(path)
        time.sleep(1)

def inventory():
    with guard:
        return [dict(name=path.stem,id=i,key=deck_key(path),loading=path in pending or path not in catalog,
                     pages=catalog.get(path,{}).get("pages",[]),
                     motion=catalog.get(path,{}).get("motion",{}),
                     error=catalog.get(path,{}).get("error",False))
                for i,path in enumerate(decks) if i and path.is_file()]

image_directory = directory / "Phong-da-them"
image_directory.mkdir(exist_ok=True)
order_file = directory / "Thu-tu-trinh-chieu.json"
image_types = {".jpg": "image/jpeg", ".png": "image/png", ".webp": "image/webp", ".gif": "image/gif", ".bmp": "image/bmp"}
types.update(image_types)
media_directory = directory / "Nhac-va-video"
playback_types = {".mp3":"audio/mpeg",".m4a":"audio/mp4",".aac":"audio/aac",".ogg":"audio/ogg",".wav":"audio/wav",".flac":"audio/flac",".mp4":"video/mp4",".webm":"video/webm",".mov":"video/quicktime",".m4v":"video/mp4"}
types.update(playback_types)

def read_default_tracks():
    """Use opt-in local role mapping; no music files or real names ship in source."""
    labels = {"waiting": "Nhạc nền", "flowers": "Nhạc đại biểu"}
    mapping = {"waiting": "waiting.m4a", "flowers": "flowers.mp3"}
    cfg = root / "default-media-local.json"
    try:
        if cfg.is_file() and cfg.stat().st_size <= 4096:
            stored = json.loads(cfg.read_text(encoding="utf-8-sig"))
            if isinstance(stored, dict):
                for role in labels:
                    v = stored.get(role)
                    if (isinstance(v, str) and 1 <= len(v) <= 240
                        and Path(v).name == v and "/" not in v and chr(92) not in v
                        and ":" not in v and Path(v).suffix.lower() in playback_types
                        and playback_types[Path(v).suffix.lower()].startswith("audio/")):
                        mapping[role] = v
    except (OSError, ValueError, UnicodeError):
        pass
    return {name: (labels[role], role) for role, name in mapping.items()}

default_tracks = read_default_tracks()

def media_catalog():
    result=[]
    for filename, (label, role) in default_tracks.items():
        track = root / "media" / filename
        if not track.is_file():
            continue
        url = "extras/default/" + filename
        files[url] = track
        result.append(dict(name=label,src=quote(url),audio=True,role=role))
    if media_directory.is_dir():
        for path in sorted(media_directory.iterdir()):
            mime=playback_types.get(path.suffix.lower())
            if not mime or not path.is_file(): continue
            files["extras/"+path.name]=path
            result.append(dict(name=path.stem,src="extras/"+quote(path.name),audio=mime.startswith("audio/")))
    return result

def photo_catalog():
    photos = []
    for path in sorted(image_directory.iterdir(), key=lambda entry: entry.name):
        key, separator, name = path.stem.partition("_")
        if not path.is_file() or path.suffix.lower() not in image_types or not separator or not re.fullmatch(r"[0-9a-f]{16}", key):
            continue
        url = "photos/" + path.name
        files[url] = path
        photos.append(dict(key="photo:" + key, name=name, src="photos/" + quote(path.name)))
    return photos

def read_order():
    if not order_file.is_file():
        return []
    order = json.loads(order_file.read_text(encoding="utf-8"))
    if not valid_order(order):
        raise ValueError("Invalid slide order")
    return order

def valid_order(order):
    return (isinstance(order, list) and len(order) <= 5000
            and all(isinstance(key, str) and re.fullmatch(r"(base:[0-9]+|photo:[a-f0-9]{16}|deck:[a-f0-9]{24}:[0-9]+)", key) for key in order)
            and len(set(order)) == len(order))

def save_order(order):
    if not valid_order(order):
        raise ValueError("Invalid slide order")
    temporary = order_file.with_suffix("." + secrets.token_hex(8) + ".tmp")
    temporary.write_text(json.dumps(order), encoding="utf-8")
    temporary.replace(order_file)

def save_photo(name, content):
    if content.startswith(b"\x89PNG\r\n\x1a\n"):
        suffix = ".png"
    elif content.startswith(b"\xff\xd8\xff"):
        suffix = ".jpg"
    elif content.startswith(b"RIFF") and content[8:12] == b"WEBP":
        suffix = ".webp"
    elif content.startswith((b"GIF89a", b"GIF87a")):
        suffix = ".gif"
    elif content.startswith(b"BM"):
        suffix = ".bmp"
    else:
        raise ValueError("Unsupported image")
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", Path(name).stem).strip(". ")[:90] or "Phông"
    key = secrets.token_hex(8)
    filename = key + "_" + name + suffix
    destination = image_directory / filename
    temporary = destination.with_suffix(".upload")
    temporary.write_bytes(content)
    temporary.replace(destination)
    url = "photos/" + filename
    files[url] = destination
    return dict(key="photo:" + key, name=name, src="photos/" + quote(filename))

def deck_key(path):
    relative = path.relative_to(directory).as_posix().casefold()
    return hashlib.sha256(relative.encode("utf-8")).hexdigest()[:24]

hidden_file=directory/"Muc-da-bo.json"

def hidden():
    if not hidden_file.is_file():return []
    return json.loads(hidden_file.read_text(encoding="utf8"))

def save_hidden(items):
    if not isinstance(items,list) or len(items)>10000:raise ValueError("Bad list")
    for item in items:
        if not (isinstance(item,dict) and set(item)=={"key","name"} and
                all(isinstance(x,str) and 1<=len(x)<=2048 for x in item.values()) and
                item["key"].startswith(("photo:","deck:","base:","extras/"))):
            raise ValueError("Bad item")
    if all(any(item["key"]=="base:"+str(i) for item in items) for i in range(6)):
        raise ValueError("Keep one base slide")
    tmp=hidden_file.with_suffix("."+secrets.token_hex(8)+".tmp")
    tmp.write_text(json.dumps(items,ensure_ascii=False),encoding="utf8")
    tmp.replace(hidden_file)

def restore_import(path):
    items=hidden()
    if path.suffix.lower()==".pptx":
        prefix="deck:"+deck_key(path)+":"
        kept=[item for item in items if not item["key"].startswith(prefix)]
    else:
        kept=[item for item in items if item["key"]!="extras/"+quote(path.name)]
    if items!=kept:save_hidden(kept)


def playlist():
    return dict(decks=inventory(), photos=photo_catalog(), order=read_order(), media=media_catalog(), hidden=hidden())



def import_file(handler):
    leaf=unquote(handler.headers.get('X-File-Name',''))
    suffix=Path(leaf).suffix.lower()
    if not leaf or '/' in leaf or '\\' in leaf or suffix not in (*playback_types, '.pptx'):
        raise ValueError('Invalid file')
    stem=re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', Path(leaf).stem).strip(' .')[:100] or 'Tep'
    if re.match(r'^(con|aux|nul|prn|com[0-9]|lpt[0-9])(?:\.|$)',stem,re.I):stem='_'+stem
    dest=directory if suffix=='.pptx' else media_directory
    dest.mkdir(exist_ok=True)
    size=int(handler.headers.get('Content-Length','0'))
    if not 0<size<shutil.disk_usage(dest).free:
        raise ValueError('Invalid length')
    temp=dest/(secrets.token_hex(12)+'.upload')
    try:
        handler.connection.settimeout(60)
        with temp.open('xb') as stream:
            remaining=size
            while remaining:
                chunk=handler.rfile.read(min(remaining,1024*1024))
                if not chunk:raise ValueError('Interrupted transfer')
                stream.write(chunk)
                remaining-=len(chunk)
        if suffix=='.pptx':
            with ZipFile(temp) as deck:
                if 'ppt/presentation.xml' not in deck.namelist() or any(n.lower().endswith('vbaproject.bin') for n in deck.namelist()):
                    raise ValueError('Invalid deck')
        import filecmp
        with lock:
            if dest==media_directory:
                for filename in default_tracks:
                    track = root / "media" / filename
                    if track.is_file() and filecmp.cmp(temp,track,shallow=False):
                        key = "extras/default/" + quote(filename)
                        items = hidden()
                        if any(item["key"]==key for item in items):
                            save_hidden([item for item in items if item["key"]!=key])
                        return
            candidate=dest/(stem+suffix)
            i=2
            while candidate.exists():
                if filecmp.cmp(temp,candidate,shallow=False):return restore_import(candidate)
                candidate=dest/(stem+' ('+str(i)+')'+suffix)
                i+=1
            temp.rename(candidate)
            restore_import(candidate)
    finally:
        temp.unlink(missing_ok=True)


talk_dir=directory/'Bai-phat-bieu'
talk_dir.mkdir(exist_ok=True)
talk_lock=threading.Lock()
def talk_path(key):
    if not re.fullmatch(r'[a-f0-9]{32}',key):raise ValueError('Invalid key')
    return talk_dir/(key+'.json')

def read_talk(key):
    data=json.loads(talk_path(key).read_text(encoding='utf8'))
    for page in data['pages']:
        url=page['src']
        if re.fullmatch(r'talks/[a-f0-9]{32}\.(png|jpg|gif|bmp|webp)',url):
            files[url]=talk_dir/url.split('/')[-1]
        elif re.fullmatch(r'slides/[a-f0-9]{64}/[0-9]+\.jpg',url):
            files[url]=cache/url.split('/')[1]/url.split('/')[2]
        else:raise ValueError('Invalid page')
        page.setdefault('note','')
    return data

def write_talk(data):
    path=talk_path(data['id'])
    tmp=path.with_suffix('.tmp')
    tmp.write_text(json.dumps(data,ensure_ascii=False),encoding='utf8')
    tmp.replace(path)

def delete_talk(key):
    path=talk_path(key)
    with talk_lock:
        if not path.exists():raise ValueError('Not found')
        path.unlink()
    return {'ok':True}

def talk_request(handler,action):
    key=action.split('/')[-1]
    if action=='talk/list':
        with talk_lock:
            return [read_talk(p.stem) for p in sorted(talk_dir.glob('*.json'),key=lambda p:p.stat().st_mtime,reverse=True) if re.fullmatch('[a-f0-9]{32}',p.stem)]
    path=talk_path(key)
    if action=='talk/delete/'+key:
        return delete_talk(key)
    if action=='talk/add/'+key:
        name=unquote(handler.headers.get('X-Talk','')).strip()[:90]
        filename=unquote(handler.headers.get('X-File-Name',''))
        suffix=Path(filename).suffix.lower()
        if suffix=='.jpeg':suffix='.jpg'
        if not name or suffix not in (*image_types,'.pptx'):raise ValueError('Format')
        keyfile=secrets.token_hex(16)
        target=talk_dir/(keyfile+suffix)
        limit=300*1024*1024 if suffix=='.pptx' else 48*1024*1024
        size=int(handler.headers.get('Content-Length',0))
        if not 0<size<=min(limit,shutil.disk_usage(talk_dir).free):raise ValueError('Too large')
        committed=False
        try:
            with target.open('xb') as f:
                while size:
                    block=handler.rfile.read(min(size,1024*1024))
                    if not block:raise ValueError('Incomplete')
                    f.write(block)
                    size-=len(block)
            if suffix=='.pptx':
                urls=slides_for(target)
            else:
                urls=['talks/'+target.name]
                files[urls[0]]=target
            pages=[dict(id=secrets.token_hex(8),src=u,name=Path(filename).stem[:90]+(' · '+str(i+1) if len(urls)>1 else ''),note='') for i,u in enumerate(urls)]
            with talk_lock:
                data=read_talk(key) if path.exists() else dict(id=key,name=name,pages=[])
                data['pages'].extend(pages)
                write_talk(data)
            committed=True
            return data
        finally:
            if not committed:
                if suffix!='.pptx':files.pop('talks/'+target.name,None)
                target.unlink(missing_ok=True)
    if action=='talk/update/'+key:
        change=json.loads(handler.read_body(1000000))
        with talk_lock:
            data=read_talk(key)
            pages={p['id']:p for p in data['pages']}
            if 'note' in change:
                note=change['note']
                if not isinstance(note,str) or len(note)>60000 or change.get('id') not in pages:raise ValueError('Note')
                pages[change['id']]['note']=note
            else:
                order=change['order']
                if not order or len(set(order))!=len(order) or not set(order)<=set(pages):raise ValueError('Order')
                data['pages']=[pages[k] for k in order]
            write_talk(data)
            return {'ok':True}
    if action=='talk/open/'+key:
        data=read_talk(key)
        pos=int(handler.headers.get('X-Page',0))
        open_images([files[p['src']] for p in data['pages']],pos)
        return {'ok':True}
    raise ValueError('Unknown')

def open_images(paths,index):
    if not 0<=index<len(paths):raise ValueError('Index')
    script=r"""
$ErrorActionPreference='Stop'
$app=New-Object -ComObject PowerPoint.Application
$p=$app.Presentations.Add(0)
try {
 $p.PageSetup.SlideWidth=960
 $p.PageSetup.SlideHeight=540
 $i=0
 foreach($file in (Get-Content -LiteralPath $env:IMAGES_JSON -Raw -Encoding UTF8|ConvertFrom-Json)){
  $i++
  $slide=$p.Slides.Add($i,12)
  $pic=$slide.Shapes.AddPicture($file,0,-1,0,0,-1,-1)
  $pic.LockAspectRatio=-1
  if ($pic.Width/$pic.Height -ge 960/540){$pic.Width=960}else{$pic.Height=540}
  $pic.Left=(960-$pic.Width)/2
  $pic.Top=(540-$pic.Height)/2
 }
 $p.Saved=-1
 if($env:AWARD_PREVIEW -eq 'test'){
  $p.Slides.Item([int]$env:AWARD_NUM).Export($env:PREVIEW_TARGET,'PNG',960,540)
  $p.Close()
 } else {
  $app.Visible=-1
  $window=$p.NewWindow()
  $window.View.GotoSlide([int]$env:AWARD_NUM)
  $window.Activate()
  $app.Activate()
 }
} catch {
 $p.Saved=-1
 $p.Close()
 throw
}
"""
    with tempfile.TemporaryDirectory(dir=cache) as td:
        f=Path(td)/'images.json'
        f.write_text(json.dumps([str(x) for x in paths]),encoding='utf8')
        subprocess.run(["powershell.exe","-NoProfile","-STA","-Command",script],env=dict(os.environ,IMAGES_JSON=str(f),AWARD_NUM=str(index+1)),creationflags=subprocess.CREATE_NO_WINDOW,check=True,timeout=120,capture_output=True)

def open_award_slides(index):
    raise ValueError('Khong co')
    if index==8:return open_images([root/'media/Khen-thuong-Doan.png'],0)
    base_files=[root/'Tuyen-duong'/f'{i}.jpg' for i in (1,8,7,6,5,4,3,2)]
    order=None
    pfile=directory/'Chuong-trinh.json'
    if pfile.is_file():
        try:
            cand=json.loads(pfile.read_text(encoding='utf8')).get('awardOrder')
            if isinstance(cand,list) and len(cand)==8 and set(cand)==set(range(8)):
                order=cand
        except (OSError,ValueError,TypeError):
            order=None
    paths=[base_files[i] for i in order] if order else base_files
    open_images(paths,index)


program_file=directory/'Chuong-trinh.json'
program_lock=threading.Lock()

def safe_qr_url():
    for ext in ('.png','.jpg','.webp','.gif','.bmp'):
        p=directory/('qr-custom'+ext)
        if p.is_file():
            url='program-qr/'+p.name
            files[url]=p
            return url
    return ''

def read_program():
    if not program_file.is_file():
        data={}
    else:
        data=json.loads(program_file.read_text(encoding='utf8'))
        if not isinstance(data,dict):data={}
    qr=safe_qr_url()
    if qr:data['qrUrl']=qr
    return data

def valid_notes(notes):
    if not isinstance(notes,list) or not 1<=len(notes)<=200:raise ValueError('Bad notes')
    cleaned=[]
    for item in notes:
        if not isinstance(item,dict):raise ValueError('Bad cue')
        title=str(item.get('title','')).strip()[:120]
        t=str(item.get('time','')).strip()[:30]
        lines=item.get('lines',[])
        if not title or not isinstance(lines,list) or len(lines)>500:raise ValueError('Bad cue fields')
        cleaned.append(dict(title=title,time=t,hint=str(item.get('hint','')).strip()[:200],lines=[str(x)[:4000] for x in lines]))
    return cleaned

def valid_index_order(val,size):
    return isinstance(val,list) and len(val)==size and set(val)==set(range(size)) and all(isinstance(x,int) and not isinstance(x,bool) for x in val)

def save_program_data(raw):
    if not isinstance(raw,dict):raise ValueError('Bad program')
    out={}
    if 'title' in raw:out['title']=str(raw['title']).strip()[:120]
    if 'subtitle' in raw:out['subtitle']=str(raw['subtitle']).strip()[:160]
    if 'date' in raw:out['date']=str(raw['date']).strip()[:60]
    if 'driveUrl' in raw:
        u=str(raw['driveUrl']).strip()[:1000]
        if u and not re.match(r'^https?://',u,re.I):raise ValueError('Bad URL')
        out['driveUrl']=u
    if 'notes' in raw:
        out['notes']=valid_notes(raw['notes'])
    if 'openingOrder' in raw:
        if raw['openingOrder'] is None:out['openingOrder']=None
        elif valid_index_order(raw['openingOrder'],12):out['openingOrder']=raw['openingOrder']
        else:raise ValueError('Bad openingOrder')
    if 'awardOrder' in raw:
        if raw['awardOrder'] is None:out['awardOrder']=None
        elif valid_index_order(raw['awardOrder'],8):out['awardOrder']=raw['awardOrder']
        else:raise ValueError('Bad awardOrder')
    with program_lock:
        current=read_program()
        current.pop('qrUrl',None)
        for k,v in out.items():
            if v is None:current.pop(k,None)
            else:current[k]=v
        tmp=program_file.with_suffix('.tmp')
        tmp.write_text(json.dumps(current,ensure_ascii=False,indent=2),encoding='utf8')
        tmp.replace(program_file)
    return read_program()

def save_program_qr(content):
    if content.startswith(b'\x89PNG\r\n\x1a\n'):suffix='.png'
    elif content.startswith(b'\xff\xd8\xff'):suffix='.jpg'
    elif content.startswith(b'RIFF') and content[8:12]==b'WEBP':suffix='.webp'
    elif content.startswith((b'GIF89a',b'GIF87a')):suffix='.gif'
    elif content.startswith(b'BM'):suffix='.bmp'
    else:raise ValueError('Unsupported image')
    with program_lock:
        for ext in ('.png','.jpg','.webp','.gif','.bmp'):
            p=directory/('qr-custom'+ext)
            if p.exists():
                files.pop('program-qr/'+p.name,None)
                p.unlink()
        dest=directory/('qr-custom'+suffix)
        tmp=dest.with_suffix('.upload')
        tmp.write_bytes(content)
        tmp.replace(dest)
    return read_program()

def program_request(handler,action):
    if action=='program/get':
        return read_program()
    if action=='program/save':
        return save_program_data(json.loads(handler.read_body(2000000)))
    if action=='program/qr':
        return save_program_qr(handler.read_body(20*1024*1024))
    if action=='program/qr-reset':
        with program_lock:
            for ext in ('.png','.jpg','.webp','.gif','.bmp'):
                p=directory/('qr-custom'+ext)
                if p.exists():
                    files.pop('program-qr/'+p.name,None)
                    p.unlink()
        return read_program()
    raise ValueError('Unknown')


AUDIENCE_HTML = '<!doctype html><html lang="vi" translate="no" class="notranslate"><head><meta charset="utf-8"><meta name="google" content="notranslate"><link rel="icon" href="data:,"><title>__MARKER__</title>\n<style>\n*{box-sizing:border-box}\nhtml,body{margin:0;padding:0;width:100vw;height:100vh;overflow:hidden;background:#000;cursor:none;user-select:none}\n#pic{position:fixed;inset:0;width:100vw;height:100vh;object-fit:contain;background:#000;display:block;z-index:1}\nbody.qr{background:#fff}\nbody.qr #pic{background:#fff;padding:2vh}\n.motion{z-index:2 !important}\n#fg{position:fixed;inset:0;width:100vw;height:100vh;object-fit:contain;background:#000;z-index:5}\n#fg[hidden]{display:none}\n</style></head><body class="notranslate" translate="no">\n<img id="pic" alt="" decoding="sync">\n<video id="fg" muted playsinline hidden></video>\n<script>\nconst pic=document.getElementById(\'pic\');\nconst fg=document.getElementById(\'fg\');\nlet motionStart=0,activeMotion=\'\',curVer=-1,curVideo=\'\',preMap=new Map(),dead=false;\n__BACKDROP_RENDERER__\nfunction preloadList(arr){\n if(!Array.isArray(arr))return;\n for(const u of arr){\n  if(!u||preMap.has(u))continue;\n  const im=new Image();\n  preMap.set(u,im);\n  im.src=u;\n  im.decode?.().catch(()=>{});\n }\n}\nfunction applyState(s){\n document.body.classList.toggle(\'qr\',!!s.qr);\n const imgUrl=s.img||\'\';\n if(imgUrl&&pic.getAttribute(\'src\')!==imgUrl)pic.src=imgUrl;\n const mk=s.motion||\'\';\n if(mk!==activeMotion){\n  motionStart=performance.now();\n  activeMotion=mk;\n  motionOn(document.body,fg,mk||null);\n }\n if(s.video){\n  const target=new URL(s.video,location.href).href;\n  if(curVideo!==target){\n   curVideo=target;\n   fg.src=target;\n  }\n  fg.loop=!!s.videoLoop;\n  fg.hidden=false;\n  const wt=Number(s.videoTime||0);\n  if(Number.isFinite(wt)&&fg.readyState>=1&&Math.abs((fg.currentTime||0)-wt)>0.65){\n   try{fg.currentTime=wt}catch{}\n  }\n  if(s.videoPlaying){\n   if(fg.paused)fg.play().catch(()=>{});\n  }else{\n   if(!fg.paused)fg.pause();\n  }\n }else{\n  if(curVideo){curVideo=\'\';fg.pause();fg.removeAttribute(\'src\');fg.load()}\n  fg.hidden=true;\n }\n preloadList(s.preload);\n}\nasync function loop(){\n while(!dead){\n  try{\n   const r=await fetch(\'audience-state?v=\'+curVer,{cache:\'no-store\'});\n   if(!r.ok)throw new Error(r.status);\n   const s=await r.json();\n   if(s.v!==curVer){curVer=s.v;applyState(s)}\n  }catch{\n   await new Promise(ok=>setTimeout(ok,250));\n  }\n }\n}\nloop();\nwindow.addEventListener(\'beforeunload\',()=>{dead=true});\n</script></body></html>'
def audience_template():
    html=interface.read_text(encoding='utf-8')
    regions=html[html.index('const textRegions='):html.index('let activeMotion=')]
    renderer=html[html.index('function motionOn('):html.index('function syncMotion(')]
    return AUDIENCE_HTML.replace('__BACKDROP_RENDERER__',regions+renderer)


import atexit

_KIOSK_LOCK=threading.Lock()
_KIOSK_COND=threading.Condition(_KIOSK_LOCK)
_KIOSK_PROC=None
_KIOSK_DIR=None
_KIOSK_HWND=0
_KIOSK_TARGET=None
_KIOSK_IDX=0
_AUD_STATE={'v':0,'img':'','qr':False,'motion':'','motionStart':0,'video':'','videoPlaying':False,'videoTime':0,'videoLoop':False,'preload':[]}
_AUD_IMGS={}

def _win32_user32():
    if os.name!='nt':return None
    import ctypes
    from ctypes import wintypes
    u=ctypes.windll.user32
    try:
        u.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
    except Exception:
        try:u.SetProcessDPIAware()
        except Exception:pass
    class RECT(ctypes.Structure):
        _fields_=[('left',wintypes.LONG),('top',wintypes.LONG),('right',wintypes.LONG),('bottom',wintypes.LONG)]
    class MONITORINFOEXW(ctypes.Structure):
        _fields_=[('cbSize',wintypes.DWORD),('rcMonitor',RECT),('rcWork',RECT),('dwFlags',wintypes.DWORD),('szDevice',wintypes.WCHAR*32)]
    return ctypes,wintypes,u,RECT,MONITORINFOEXW

def list_monitors():
    ctx=_win32_user32()
    if not ctx:return []
    ctypes,wintypes,u,RECT,MONITORINFOEXW=ctx
    CB=ctypes.WINFUNCTYPE(ctypes.c_int,wintypes.HMONITOR,wintypes.HDC,ctypes.POINTER(RECT),wintypes.LPARAM)
    mons=[]
    def cb(hmon,hdc,lprc,lparam):
        mi=MONITORINFOEXW()
        mi.cbSize=ctypes.sizeof(MONITORINFOEXW)
        if u.GetMonitorInfoW(hmon,ctypes.byref(mi)):
            r=mi.rcMonitor
            mons.append(dict(device=mi.szDevice,primary=bool(mi.dwFlags&1),left=r.left,top=r.top,right=r.right,bottom=r.bottom,width=r.right-r.left,height=r.bottom-r.top))
        return 1
    u.EnumDisplayMonitors(0,0,CB(cb),0)
    prim=next((m for m in mons if m['primary']),mons[0] if mons else None)
    for m in mons:
        if m['primary'] or not prim:m['side']='chính'
        elif m['right']<=prim['left']:m['side']='bên TRÁI'
        elif m['left']>=prim['right']:m['side']='bên PHẢI'
        elif m['bottom']<=prim['top']:m['side']='ở TRÊN'
        else:m['side']='ở DƯỚI'
    return mons

def _find_hwnd_by_marker(marker):
    ctx=_win32_user32()
    if not ctx:return 0
    ctypes,wintypes,u,_,_=ctx
    CB=ctypes.WINFUNCTYPE(ctypes.c_bool,wintypes.HWND,wintypes.LPARAM)
    found=[0]
    def cb(hwnd,lparam):
        if not u.IsWindowVisible(hwnd):return True
        n=u.GetWindowTextLengthW(hwnd)
        if n<=0:return True
        buf=ctypes.create_unicode_buffer(n+1)
        u.GetWindowTextW(hwnd,buf,n+1)
        if marker in buf.value:
            found[0]=hwnd
            return False
        return True
    u.EnumWindows(CB(cb),0)
    return found[0]

def _find_browser_exe():
    if os.name!='nt':return None
    local_app=os.environ.get('LOCALAPPDATA','')
    candidates=[
        r'C:\Program Files\Google\Chrome\Application\chrome.exe',
        r'C:\Program Files (x86)\Google\Chrome\Application\chrome.exe',
        os.path.join(local_app,r'Google\Chrome\Application\chrome.exe') if local_app else '',
        r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe',
        r'C:\Program Files\Microsoft\Edge\Application\msedge.exe',
    ]
    for p in candidates:
        if p and os.path.isfile(p):return p
    return None

def _pin_kiosk_hwnd(hwnd,target):
    ctx=_win32_user32()
    if not ctx or not hwnd:return False
    ctypes,wintypes,u,RECT,_=ctx
    if not u.IsWindow(hwnd):return False
    HWND_TOPMOST=wintypes.HWND(-1)
    SWP_NOACTIVATE=0x0010
    SWP_SHOWWINDOW=0x0040
    SWP_FRAMECHANGED=0x0020
    u.SetWindowPos(hwnd,HWND_TOPMOST,target['left'],target['top'],target['width'],target['height'],SWP_SHOWWINDOW|SWP_NOACTIVATE|SWP_FRAMECHANGED)
    return True

def _keep_kiosk_topmost(marker,target,prev_fg):
    ctx=_win32_user32()
    if not ctx:return
    ctypes,wintypes,u,RECT,_=ctx
    hwnd=0
    deadline=time.monotonic()+8.0
    while time.monotonic()<deadline:
        hwnd=_find_hwnd_by_marker(marker)
        if hwnd:break
        time.sleep(0.12)
    if not hwnd:return
    with _KIOSK_LOCK:
        global _KIOSK_HWND
        _KIOSK_HWND=hwnd
    _pin_kiosk_hwnd(hwnd,target)
    if prev_fg and prev_fg!=hwnd:
        try:u.SetForegroundWindow(prev_fg)
        except Exception:pass
    # Re-pin once Chrome finishes initial kiosk transition so Windows 11 taskbar stays hidden
    for delay in (0.6,1.2):
        time.sleep(delay)
        with _KIOSK_LOCK:
            if _KIOSK_PROC is None or _KIOSK_PROC.poll() is not None:return
        _pin_kiosk_hwnd(hwnd,target)

def kiosk_alive():
    with _KIOSK_LOCK:
        return _KIOSK_PROC is not None and _KIOSK_PROC.poll() is None

def kiosk_close():
    global _KIOSK_PROC,_KIOSK_DIR,_KIOSK_HWND,_KIOSK_TARGET
    with _KIOSK_LOCK:
        proc=_KIOSK_PROC
        prof=_KIOSK_DIR
        _KIOSK_PROC=None
        _KIOSK_DIR=None
        _KIOSK_HWND=0
        _KIOSK_TARGET=None
    if proc and proc.poll() is None:
        try:proc.terminate()
        except Exception:pass
        try:proc.wait(timeout=2.5)
        except Exception:
            try:proc.kill()
            except Exception:pass
    if prof:
        import shutil as _sh
        for _ in range(3):
            try:_sh.rmtree(prof,ignore_errors=True);break
            except Exception:time.sleep(0.15)
    return dict(ok=True,closed=True)

atexit.register(kiosk_close)

def kiosk_open(prefer_index=0):
    global _KIOSK_PROC,_KIOSK_DIR,_KIOSK_TARGET,_KIOSK_IDX
    mons=list_monitors()
    ext=[m for m in mons if not m['primary']]
    if not ext:
        return dict(ok=True,extended=False,opened=False,reason='no_extend',monitors=mons)
    exe=_find_browser_exe()
    if not exe:
        return dict(ok=True,extended=True,opened=False,reason='no_browser',monitors=mons)
    kiosk_close()
    target=ext[prefer_index%len(ext)]
    import tempfile as _tf
    prof=_tf.mkdtemp(prefix='mttq_kiosk_')
    try:
        def_dir=os.path.join(prof,'Default')
        os.makedirs(def_dir,exist_ok=True)
        prefs={
            'translate':{'enabled':False},
            'translate_blocked_languages':['vi','en'],
            'intl':{'accept_languages':'vi-VN,vi'},
            'profile':{'exit_type':'Normal','exited_cleanly':True},
        }
        with open(os.path.join(def_dir,'Preferences'),'w',encoding='utf-8') as pf:
            json.dump(prefs,pf)
    except Exception:pass
    marker='MTTQ-AUD-'+secrets.token_hex(6)
    ctx=_win32_user32()
    prev_fg=ctx[2].GetForegroundWindow() if ctx else 0
    aud_url='http://'+host+prefix+'audience?m='+marker
    args=[
        exe,
        '--user-data-dir='+prof,
        '--no-first-run',
        '--no-default-browser-check',
        '--disable-session-crashed-bubble',
        '--disable-infobars',
        '--noerrdialogs',
        '--disable-features=Translate,TranslateUI',
        '--lang=vi',
        '--autoplay-policy=no-user-gesture-required',
        f"--window-position={target['left']},{target['top']}",
        f"--window-size={target['width']},{target['height']}",
        '--kiosk',
        aud_url,
    ]
    creationflags=0x08000000 if os.name=='nt' else 0
    proc=subprocess.Popen(args,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,creationflags=creationflags)
    with _KIOSK_LOCK:
        _KIOSK_PROC=proc
        _KIOSK_DIR=prof
        _KIOSK_TARGET=target
        _KIOSK_IDX=prefer_index%len(ext)
    threading.Thread(target=_keep_kiosk_topmost,args=(marker,target,prev_fg),daemon=True).start()
    return dict(ok=True,extended=True,opened=True,target=target,browser=os.path.basename(exe),monitors=mons)

def kiosk_move(prefer_index=0):
    mons=list_monitors()
    ext=[m for m in mons if not m['primary']]
    if not ext:
        return dict(ok=True,extended=False,moved=False,monitors=mons)
    target=ext[prefer_index%len(ext)]
    with _KIOSK_LOCK:
        hwnd=_KIOSK_HWND
        alive=_KIOSK_PROC is not None and _KIOSK_PROC.poll() is None
    if not alive:
        return kiosk_open(prefer_index)
    if hwnd and _pin_kiosk_hwnd(hwnd,target):
        with _KIOSK_LOCK:
            global _KIOSK_TARGET,_KIOSK_IDX
            _KIOSK_TARGET=target
            _KIOSK_IDX=prefer_index%len(ext)
        return dict(ok=True,extended=True,moved=True,target=target,monitors=mons)
    return kiosk_open(prefer_index)

def move_audience_window(marker,prefer_index=0,bar_px=None,want_full=True):
    mons=list_monitors()
    ext=[m for m in mons if not m['primary']]
    if not ext:
        return dict(ok=True,extended=False,moved=False,monitors=mons)
    if not re.fullmatch(r'MTTQ-AUD-[a-f0-9]{8,24}',marker or ''):
        raise ValueError('Bad marker')
    target=ext[prefer_index%len(ext)]
    ctx=_win32_user32()
    ctypes,wintypes,u,RECT,_=ctx
    hwnd=0
    deadline=time.monotonic()+2.5
    while time.monotonic()<deadline:
        hwnd=_find_hwnd_by_marker(marker)
        if hwnd:break
        time.sleep(0.08)
    if not hwnd:
        return dict(ok=True,extended=True,moved=False,reason='not_found',target=target,monitors=mons)
    HWND_TOPMOST=wintypes.HWND(-1)
    GWL_STYLE=-16
    style=getattr(u,'GetWindowLongPtrW',u.GetWindowLongW)(hwnd,GWL_STYLE)
    new_style=(style&~(0x00C00000|0x00040000|0x00020000|0x00010000|0x00080000))|0x80000000|0x10000000
    getattr(u,'SetWindowLongPtrW',u.SetWindowLongW)(hwnd,GWL_STYLE,new_style)
    u.SetWindowPos(hwnd,HWND_TOPMOST,target['left'],target['top'],target['width'],target['height'],0x0020|0x0040|0x0010)
    rc=RECT()
    u.GetWindowRect(hwnd,ctypes.byref(rc))
    return dict(ok=True,extended=True,moved=True,target=target,rect=dict(left=rc.left,top=rc.top,right=rc.right,bottom=rc.bottom,width=rc.right-rc.left,height=rc.bottom-rc.top),monitors=mons)

def serve_audience_get(handler,rel):
    path=rel.split('?',1)[0]
    qs=rel.split('?',1)[1] if '?' in rel else ''
    if path=='audience':
        marker='Hội trường'
        for part in qs.split('&'):
            if part.startswith('m='):
                cand=part[2:]
                if re.fullmatch(r'MTTQ-AUD-[a-f0-9]{8,24}',cand):marker=cand
        body=audience_template().replace('__MARKER__',marker).encode('utf-8')
        handler.send_response(200)
        handler.send_header('Content-Type','text/html; charset=utf-8')
        handler.send_header('Cache-Control','no-store')
        handler.send_header('Content-Length',str(len(body)))
        handler.end_headers()
        handler.wfile.write(body)
        return True
    if path=='audience-state':
        want_v=-1
        for part in qs.split('&'):
            if part.startswith('v='):
                try:want_v=int(part[2:])
                except ValueError:pass
        with _KIOSK_COND:
            if _AUD_STATE['v']==want_v:
                _KIOSK_COND.wait(timeout=1.5)
            snap=dict(_AUD_STATE)
            snap['alive']=_KIOSK_PROC is not None and _KIOSK_PROC.poll() is None
        body=json.dumps(snap).encode('utf-8')
        handler.send_response(200)
        handler.send_header('Content-Type','application/json')
        handler.send_header('Cache-Control','no-store')
        handler.send_header('Content-Length',str(len(body)))
        handler.end_headers()
        handler.wfile.write(body)
        return True
    if path.startswith('audience-img/'):
        key=path[len('audience-img/'):]
        item=_AUD_IMGS.get(key)
        if not item:
            handler.send_error(404)
            return True
        mime,raw=item
        handler.send_response(200)
        handler.send_header('Content-Type',mime)
        handler.send_header('Cache-Control','private, max-age=86400')
        handler.send_header('Content-Length',str(len(raw)))
        handler.end_headers()
        handler.wfile.write(raw)
        return True
    return False

def screen_request(handler,action):
    if action == 'screen/audio':
        from windows_audio import query
        return query(json.loads(handler.read_body(2048)))
    if action=='screen/info':
        mons=list_monitors()
        return dict(ok=True,extended=any(not m['primary'] for m in mons),kioskAlive=kiosk_alive(),monitors=mons)
    if action=='screen/kiosk-open':
        body=json.loads(handler.read_body(10000) or b'{}')
        return kiosk_open(int(body.get('index',0)))
    if action=='screen/kiosk-move':
        body=json.loads(handler.read_body(10000) or b'{}')
        return kiosk_move(int(body.get('index',0)))
    if action=='screen/kiosk-close':
        return kiosk_close()
    if action=='screen/kiosk-img':
        import base64 as _b64
        body=json.loads(handler.read_body(12*1024*1024))
        key=str(body.get('key',''))
        data_url=str(body.get('dataUrl',''))
        if not re.fullmatch(r'[a-zA-Z0-9:_-]{1,64}',key) or not data_url.startswith('data:image/'):
            raise ValueError('Bad image')
        head,b64=data_url.split(',',1)
        mime=head[5:].split(';',1)[0]
        raw=_b64.b64decode(b64)
        _AUD_IMGS[key]=(mime,raw)
        return dict(ok=True,url='audience-img/'+key)
    if action=='screen/kiosk-state':
        body=json.loads(handler.read_body(200000))
        with _KIOSK_COND:
            _AUD_STATE['v']+=1
            for k in ('img','qr','motion','motionStart','video','videoPlaying','videoTime','videoLoop','preload'):
                if k in body:_AUD_STATE[k]=body[k]
            _KIOSK_COND.notify_all()
            v=_AUD_STATE['v']
        return dict(ok=True,v=v,alive=_KIOSK_PROC is not None and _KIOSK_PROC.poll() is None)
    if action=='screen/move-audience':
        body=json.loads(handler.read_body(10000))
        bp=body.get('barPx')
        return move_audience_window(body.get('marker',''),int(body.get('index',0)),None if bp is None else float(bp),bool(body.get('wantFull',True)))
    raise ValueError('Unknown')


class Handler(BaseHTTPRequestHandler):
    def log_message(self,*args):
        pass
    def allowed(self):
        return self.headers.get("Host")==host and self.path.startswith(prefix)
    def do_GET(self):
        rel = self.path[len(prefix):]
        if self.allowed() and serve_audience_get(self, rel):
            return
        file = files.get(unquote(rel.split("?",1)[0]))
        if not self.allowed() or not file or not file.is_file():
            return self.send_error(404)
        size = file.stat().st_size
        start,end = 0,size-1
        requested = self.headers.get("Range")
        if requested:
            match = re.fullmatch(r"bytes=(\d+)-(\d*)",requested)
            if not match:
                return self.send_error(416)
            start = int(match[1])
            end = min(end,int(match[2] or end))
            if start>end:
                return self.send_error(416)
        self.send_response(206 if requested else 200)
        self.send_header("Content-Type",types[file.suffix.lower()])
        self.send_header("Content-Length",str(end-start+1))
        self.send_header("Accept-Ranges","bytes")
        self.send_header("X-Frame-Options","DENY")
        if file.suffix.lower() in (".png",".jpg",".jpeg",".webp",".gif",".bmp",".mp3",".m4a",".mp4",".webm",".wav",".ogg",".flac",".aac",".mov",".m4v"):
            self.send_header("Cache-Control","private, max-age=86400")
        if requested:
            self.send_header("Content-Range",f"bytes {start}-{end}/{size}")
        self.end_headers()
        try:
            with file.open("rb") as stream:
                stream.seek(start)
                while stream.tell()<=end:
                    chunk = stream.read(min(1048576,end+1-stream.tell()))
                    if not chunk: break
                    self.wfile.write(chunk)
        except ConnectionError:
            pass
    def read_body(self, limit):
        size = int(self.headers.get("Content-Length", "0"))
        if not 0 < size <= limit:
            raise ValueError("Invalid body size")
        return self.rfile.read(size)

    def do_POST(self):
        if not self.allowed() or self.headers.get("Origin")!="http://"+host or self.headers.get("X-Hoi-Nghi")!="1":
            return self.send_error(403)
        action = self.path[len(prefix):]
        if action.startswith(("talk/", "program/", "screen/", "update/")):
            try:
                if action=="update/exit":
                    if presenting():
                        return self.send_error(409)
                    result = {"ok": True}
                    threading.Thread(target=server.shutdown, daemon=True).start()
                elif action.startswith("update/"):
                    result = session.updates.request(action[7:])
                elif action.startswith("talk/"):
                    result = talk_request(self, action)
                elif action.startswith("program/"):
                    result = program_request(self, action)
                else:
                    if action=="screen/kiosk-open":
                        session.updates.request("presenting")
                    result = screen_request(self, action)
                content = json.dumps(result).encode()
            except (OSError,IndexError,KeyError,TypeError,ValueError,BadZipFile,subprocess.SubprocessError,ElementTree.ParseError):
                return self.send_error(400)
            self.send_response(200)
            self.send_header("Content-Type","application/json")
            self.send_header("Content-Length",str(len(content)))
            self.end_headers()
            self.wfile.write(content)
            return
        try:
            if re.fullmatch("award-backup/[0-8]",action):
                open_award_slides(int(action[-1]))
                action="list"
            if action=="import-file":import_file(self)
            with lock:
                photo = None
                if action=="set-hidden":
                    save_hidden(json.loads(self.read_body(5000000)))
                elif action=="save-order":
                    save_order(json.loads(self.read_body(750_000)))
                elif action=="add-photo":
                    name = unquote(self.headers.get("X-Photo-Name", "Phông"))
                    photo = save_photo(name, self.read_body(32 * 1024 * 1024))
                elif action=="retry":
                    with guard:
                        for path in list(catalog):
                            if catalog[path].get("error"):catalog.pop(path)
                elif action in ("list","import-file"):
                    refresh()
                elif action=="open/speech" or re.fullmatch(r"open/\d+",action):
                    file = opening_deck if action=="open/speech" else decks[int(action[5:])]
                    if not file.is_file(): return self.send_error(404)
                    office = Path(os.environ["ProgramFiles"])/"Microsoft Office/root/Office16/POWERPNT.EXE"
                    if office.is_file():
                        subprocess.Popen([str(office),str(file)])
                    else:
                        os.startfile(file)
                else:
                    return self.send_error(404)
                content=json.dumps(photo if photo is not None else playlist()).encode()
        except (OSError,IndexError,ValueError,BadZipFile,subprocess.SubprocessError):
            return self.send_error(500)
        self.send_response(200)
        self.send_header("Content-Type","application/json")
        self.end_headers()
        try:
            self.wfile.write(content)
        except ConnectionError:
            pass

def presenting():
    return kiosk_alive() or session.updates.presenting()

def expire():
    if presenting():
        threading.Timer(60, expire).start()
    else:
        server.shutdown()

server = ThreadingHTTPServer(("127.0.0.1",0),Handler,bind_and_activate=False)
server.server_bind()
host = "127.0.0.1:"+str(server.server_port)
url = "http://"+host+prefix
session.ready(interface)
server.server_activate()
threading.Thread(target=scan,daemon=True).start()
if "--check" in sys.argv:
    if getattr(sys, 'frozen', False):
        (data_root / "kiem-tra.tmp").write_text(url, encoding="utf8")
    else:
        print(url,flush=True)
else:
    if not webbrowser.open(url) and session.boot:
        raise SystemExit(1)
    session.watch(lambda: None if presenting() else webbrowser.open(url))
timer = threading.Timer(43200, expire)
timer.daemon = True
timer.start()
threading.Thread(target=session.updates.request, args=("check",), daemon=True).start()
with server:
    server.serve_forever()
