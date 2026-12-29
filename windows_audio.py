"""Read Windows endpoint and browser session levels using Core Audio."""
import ctypes as c
import hashlib
import os
import threading
import uuid
from contextlib import contextmanager

ptr, uint, integer, scalar = c.c_void_p, c.c_uint32, c.c_int32, c.c_float
byref = c.byref
ole = c.WinDLL("ole32")
kernel = c.WinDLL("kernel32", use_last_error=True)
kernel.OpenProcess.restype = ptr
kernel.OpenProcess.argtypes = [uint, integer, uint]
kernel.QueryFullProcessImageNameW.argtypes = [ptr, uint, c.c_wchar_p, ptr]
kernel.CloseHandle.argtypes = [ptr]
ole.CoTaskMemFree.argtypes = [ptr]
ole.CoCreateInstance.argtypes = [ptr, ptr, uint, ptr, ptr]
ole.PropVariantClear.argtypes = [ptr]
ole.CoInitializeEx.argtypes = [ptr, uint]

def guid(value):
    return (c.c_byte * 16).from_buffer_copy(uuid.UUID(value).bytes_le)

ENUMERATOR = guid('BCDE0395-E52F-467C-8E3D-C4579291692E')
ENUM_IFACE = guid('A95664D2-9614-4F35-A746-DE8DB63617E6')
ENDPOINT = guid('5CDF2C82-841E-4546-9722-0CF74078229A')
SESSION_MANAGER = guid('77AA99A0-1BD6-484F-8BC7-2C654C9A9B6F')
SESSION_CONTROL = guid('bfb7ff88-7239-4fc9-8fa2-07c950be9c6d')
METER = guid('C02216F6-8C67-4B5B-9D00-D008E73E0064')
SIMPLE_VOLUME = guid('87CE5498-68D6-44E5-9215-6DA47EF883D8')
FRIENDLY_NAME = bytes(guid('a45c254e-df1c-4efd-8020-67d146a850e0')) + (14).to_bytes(4,'little')
BROWSERS = {'chrome.exe':'Chrome','msedge.exe':'Edge','brave.exe':'Brave','firefox.exe':'Firefox','browser.exe':'Cốc Cốc','opera.exe':'Opera'}
guard = threading.Lock()

def check(result):
    if result < 0:
        raise OSError('Core Audio HRESULT %08x' % (result & 0xffffffff))

def call(obj, slot, types=(), *args):
    if not obj.value:
        raise OSError('Thiết bị không còn kết nối')
    table = c.cast(obj, c.POINTER(c.POINTER(ptr))).contents
    method = c.WINFUNCTYPE(integer, ptr, *types)(table[slot])
    check(method(obj,*args))

@contextmanager
def owned():
    value=ptr()
    try:
        yield value
    finally:
        if value.value:
            call(value,2)

def read_number(obj,slot,kind=uint):
    result=kind()
    call(obj,slot,(ptr,),byref(result))
    return result.value

def read_text(obj,slot):
    result=ptr()
    call(obj,slot,(ptr,),byref(result))
    try:
        return c.wstring_at(result) if result.value else ''
    finally:
        ole.CoTaskMemFree(result)

def device_name(device):
    with owned() as props:
        call(device,4,(uint,ptr),0,byref(props))
        value=c.create_string_buffer(32)
        key=c.create_string_buffer(FRIENDLY_NAME)
        call(props,5,(ptr,ptr),key,value)
        try:
            if c.c_ushort.from_buffer(value).value==31:
                return c.wstring_at(ptr.from_buffer(value,8).value)
            return 'Thiết bị âm thanh'
        finally:
            ole.PropVariantClear(value)

def process_name(pid):
    handle=kernel.OpenProcess(0x1000,0,pid)
    if not handle:
        return ''
    try:
        size=uint(32768)
        path=c.create_unicode_buffer(size.value)
        if kernel.QueryFullProcessImageNameW(handle,0,path,byref(size)):
            return os.path.basename(path.value).lower()
        return ''
    finally:
        kernel.CloseHandle(handle)

def token(raw):
    return hashlib.sha256(raw.encode()).hexdigest()[:24]

def level_state(interface,key,edit,endpoint=False):
    get_level,get_mute=(9,15) if endpoint else (4,6)
    if edit and edit['key']==key:
        if 'volume' in edit:
            call(interface,7 if endpoint else 3,(scalar,ptr),edit['volume']/100,None)
        else:
            call(interface,14 if endpoint else 5,(integer,ptr),int(edit['muted']),None)
    return dict(key=key,volume=round(read_number(interface,get_level,scalar)*100),
                muted=bool(read_number(interface,get_mute,integer)))

def get_sessions(device,device_id,exe,edit):
    levels=[]
    with owned() as manager, owned() as sessions:
        call(device,3,(ptr,uint,ptr,ptr),SESSION_MANAGER,23,None,byref(manager))
        call(manager,5,(ptr,),byref(sessions))
        for i in range(read_number(sessions,3)):
            try:
                with owned() as base, owned() as control, owned() as mixer:
                    call(sessions,4,(integer,ptr),i,byref(base))
                    call(base,0,(ptr,ptr),SESSION_CONTROL,byref(control))
                    state=read_number(control,3)
                    if state==2 or process_name(read_number(control,14))!=exe:
                        continue
                    key=token(device_id+read_text(control,13))
                    call(base,0,(ptr,ptr),SIMPLE_VOLUME,byref(mixer))
                    row=level_state(mixer,key,edit)
                    peak=None
                    if state==1:
                        try:
                            with owned() as meter:
                                call(base,0,(ptr,ptr),METER,byref(meter))
                                peak=round(read_number(meter,3,scalar),5)
                        except OSError:
                            pass
                    levels.append(dict(row,active=state==1,peak=peak))
            except OSError:
                continue
    return levels

def inspect_devices(exe,edit):
    result=[]
    default_id=None
    with owned() as enum,owned() as devices:
        check(ole.CoCreateInstance(ENUMERATOR,None,1,ENUM_IFACE,byref(enum)))
        try:
            with owned() as default:
                call(enum,4,(uint,uint,ptr),0,1,byref(default))
                default_id=read_text(default,5)
        except OSError:
            pass
        call(enum,3,(integer,uint,ptr),0,1,byref(devices))
        for i in range(read_number(devices,3)):
            try:
                with owned() as device,owned() as master:
                    call(devices,4,(uint,ptr),i,byref(device))
                    did=read_text(device,5)
                    is_default=default_id==did
                    sessions=get_sessions(device,did,exe,edit)
                    if not (is_default or sessions):
                        continue
                    call(device,3,(ptr,uint,ptr,ptr),ENDPOINT,23,None,byref(master))
                    result.append(dict(level_state(master,token(did),edit,True),name=device_name(device),
                                       default=is_default,sessions=sessions))
            except OSError:
                continue
    if edit and not any(row['key']==edit['key'] for d in result for row in [d]+d['sessions']):
        raise ValueError('Đầu ra đã đổi')
    return dict(devices=result,browser=BROWSERS[exe])

def query(params):
    if not isinstance(params,dict):
        raise ValueError('Invalid request')
    exe=params.get('browser')
    if not isinstance(exe,str) or exe not in BROWSERS:
        raise ValueError('Unknown browser')
    change=params.get('change')
    if change is not None:
        if not isinstance(change,dict) or not isinstance(change.get('key'),str):
            raise ValueError('Invalid channel')
        volume=change.get('volume')
        if set(change)=={'key','volume'} and type(volume) is int and 0<=volume<=100:
            pass
        elif set(change)=={'key','muted'} and type(change['muted']) is bool:
            pass
        else:
            raise ValueError('Invalid volume')
    with guard:
        check(ole.CoInitializeEx(None,0))
        try:
            return inspect_devices(exe,change)
        finally:
            ole.CoUninitialize()
