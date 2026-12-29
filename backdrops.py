"""Retain full-frame PowerPoint movies and the existing layered drum scene."""
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import os, posixpath, shutil, subprocess, tempfile, threading, json, re

# The shape IDs, text regions and animation timings belong to this exact deck.
DRUM_DECK = '0000000000000000000000000000000000000000000000000000000000000000'
DRUM_MEDIA = {'red.jpg':'image8.jpeg','drum.png':'image9.png','light.png':'image14.png'}
def local_drum_deck(root):
    """Keep a site-specific legacy mapping outside all application releases."""
    path = Path(root) / "backdrop-local.json"
    try:
        if path.is_symlink():
            return DRUM_DECK
        with path.open("rb") as stream:
            raw = stream.read(257)
        if len(raw) > 256:
            return DRUM_DECK
        value = json.loads(raw.decode("utf8"))
        key = value.get("drum_deck") if isinstance(value, dict) and set(value) == {"drum_deck"} else None
        if isinstance(key, str) and re.fullmatch(r"[0-9a-f]{64}", key):
            return key
    except (OSError, ValueError, UnicodeError):
        pass
    return DRUM_DECK


DRUM_LAYERS = ('sides','head','title','date','bottom','flower23','flower24','flower29','flower30')
REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
render_lock = threading.Lock()

def relationships(z, part):
    folder, name = posixpath.split(part)
    rels = posixpath.join(folder,'_rels',name+'.rels')
    if rels not in z.namelist():
        return {}
    return {r.get('Id'):posixpath.normpath(posixpath.join(folder,r.get('Target',''))).lstrip('/')
            for r in ET.fromstring(z.read(rels)) if r.get('TargetMode','Internal')=='Internal'}

def scenes(z, key):
    if not any(n.lower().endswith('.mp4') for n in z.namelist()) and key!=DRUM_DECK:
        return {}
    part = 'ppt/presentation.xml'
    doc = ET.fromstring(z.read(part))
    size = doc.find('./{*}sldSz')
    if size is None:
        return {}
    w,h = int(size.get('cx')),int(size.get('cy'))
    if w<=0 or h<=0 or abs(w/h-16/9)>0.002:
        return {}
    paths = relationships(z,part)
    plan = {}
    for n, ref in enumerate(doc.findall('./{*}sldIdLst/{*}sldId'),1):
        if n==3 and key==DRUM_DECK:
            plan[n] = ('drum',{out:'ppt/media/'+item for out,item in DRUM_MEDIA.items()},
                       [layer+'.png' for layer in DRUM_LAYERS])
            continue
        slide = paths.get(ref.get(REL+'id'),'')
        if not slide.startswith('ppt/slides/'):
            continue
        rels = relationships(z,slide)
        if not any(path.lower().endswith('.mp4') for path in rels.values()):
            continue
        tree=ET.fromstring(z.read(slide)).find('./{*}cSld/{*}spTree')
        if tree is None or len(tree)<3:
            continue
        # Only a full-slide, unobstructed background movie, below all other shapes.
        pic=tree[2]
        movie=pic.find('./{*}nvPicPr/{*}nvPr/{*}videoFile')
        if movie is None or len(tree.findall('.//{*}videoFile'))!=1:
            continue
        src=rels.get(movie.get(REL+'link'),'')
        if not src.startswith('ppt/media/') or not src.lower().endswith('.mp4'):
            continue
        xf=pic.find('./{*}spPr/{*}xfrm')
        if xf is None or xf.attrib or pic.find('./{*}blipFill/{*}srcRect') is not None:
            continue
        off,ext=xf.find('./{*}off'),xf.find('./{*}ext')
        if off is None or ext is None:
            continue
        if tuple(int(v) for v in (off.get('x'),off.get('y'),ext.get('cx'),ext.get('cy'))) != (0,0,w,h):
            continue
        plan[n]=('movie',{'bg.mp4':src},['overlay.png'])
    return plan

# Export foreground over black and white to retain shadows and transparency.
EXPORT = r"""
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @"
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
public static class Layers {
    static byte[] Pixels(Bitmap b) {
        var rect = new Rectangle(0,0,b.Width,b.Height);
        var data = b.LockBits(rect,ImageLockMode.ReadOnly,PixelFormat.Format32bppArgb);
        var bytes = new byte[b.Width*b.Height*4];
        Marshal.Copy(data.Scan0,bytes,0,bytes.Length);
        b.UnlockBits(data);
        return bytes;
    }
    public static void Combine(string path) {
        using(var black=new Bitmap(path+".b.png"))
        using(var white=new Bitmap(path+".w.png"))
        using(var result=new Bitmap(black.Width,black.Height,PixelFormat.Format32bppArgb)){
            var b=Pixels(black);
            var w=Pixels(white);
            for(int i=0;i<b.Length;i+=4){
                int x=w[i]-b[i], y=w[i+1]-b[i+1], z=w[i+2]-b[i+2];
                int a=Math.Min(255,255-x-y-z+Math.Max(x,Math.Max(y,z))+Math.Min(x,Math.Min(y,z)));
                b[i+3]=(byte)a;
                for(int c=i;c<i+3;c++)
                    b[c]=(byte)(a==0 ? 0 : Math.Min(255,(b[c]*255+a/2)/a));
            }
            var data=result.LockBits(new Rectangle(0,0,result.Width,result.Height),ImageLockMode.WriteOnly,PixelFormat.Format32bppArgb);
            Marshal.Copy(b,0,data.Scan0,b.Length);
            result.UnlockBits(data);
            result.Save(path,ImageFormat.Png);
        }
    }
}
"@
function Export-Foreground($slide,$ids,$layer) {
    if($ids){
        foreach($shape in $slide.Shapes){
            if($ids -contains $shape.Id){$shape.Visible=-1}else{$shape.Visible=0}
        }
    }
    $slide.FollowMasterBackground=0
    $slide.Background.Fill.Solid()
    $slide.Background.Fill.ForeColor.RGB=0
    $slide.Export("$layer.b.png",'PNG',1920,1080)
    $slide.Background.Fill.ForeColor.RGB=16777215
    $slide.Export("$layer.w.png",'PNG',1920,1080)
    [Layers]::Combine($layer)
    Remove-Item -LiteralPath "$layer.b.png","$layer.w.png"
}
$app=New-Object -ComObject PowerPoint.Application
$deck=$app.Presentations.Open($env:HOINGHI_INPUT,-1,-1,0)
try {
    $slide=$deck.Slides.Item([int]$env:HOINGHI_NUMBER)
    $out=$env:HOINGHI_OUTPUT
    if ($env:HOINGHI_KIND -eq 'movie') {
        if($slide.Shapes.Item(1).Type -ne 16){throw 'Unexpected video shape'}
        $slide.Shapes.Item(1).Visible=0
        Export-Foreground $slide $null "$out\overlay.png"
    }else{
        Export-Foreground $slide @(4,5,14,16,17) "$out\sides.png"
        Export-Foreground $slide @(19,2) "$out\head.png"
        Export-Foreground $slide @(21) "$out\date.png"
        Export-Foreground $slide @(22) "$out\title.png"
        Export-Foreground $slide @(31) "$out\bottom.png"
        foreach($id in @(23,24,29,30)){Export-Foreground $slide @($id) "$out\flower$id.png"}
    }
} finally {$deck.Saved=-1;$deck.Close()}
"""

def register(path, folder, files):
    result={}
    key=folder.name
    with render_lock, ZipFile(path) as z:
        for n,(kind,media,layers) in scenes(z,key).items():
            dest=folder/('motion-'+str(n))
            names=[*media,*layers]
            def ready():
                return all((dest/name).is_file() and (dest/name).stat().st_size>100 for name in names)
            try:
                if not ready():
                    with tempfile.TemporaryDirectory(dir=folder) as tmp:
                        source=Path(tmp)/'source.pptx'
                        shutil.copyfile(path,source)
                        for name,part in media.items():
                            if z.getinfo(part).file_size>min(1024**3,shutil.disk_usage(tmp).free):
                                raise ValueError('Media too large')
                            with z.open(part) as inp, (Path(tmp)/name).open('wb') as out:
                                shutil.copyfileobj(inp,out)
                        subprocess.run(['powershell.exe','-NoProfile','-STA','-Command',EXPORT],
                            env=dict(os.environ,HOINGHI_INPUT=str(source),HOINGHI_OUTPUT=tmp,
                                     HOINGHI_NUMBER=str(n),HOINGHI_KIND=kind),
                            creationflags=subprocess.CREATE_NO_WINDOW,check=True,timeout=120,capture_output=True)
                        dest.mkdir(exist_ok=True)
                        for name in names:
                            (Path(tmp)/name).replace(dest/name)
                if ready():
                    url=f'motion/{kind}/{key}/{n}'
                    for name in names:
                        files[url+'/'+name]=dest/name
                    result[str(n)]=url
            except Exception as error:
                if os.getenv('HOINGHI_DEBUG'):
                    print(n,error,getattr(error,'stderr',b''),flush=True)
                result[str(n)]='failed'
    return result
