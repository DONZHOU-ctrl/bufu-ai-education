# -*- coding: utf-8 -*-
"""Documentary-leaning original audio for 不服 (30.0s). No copyrighted music."""
from pathlib import Path
import wave, math
import numpy as np

ROOT=Path(__file__).resolve().parent
AUDIO=ROOT/'audio'
SR=48000; DUR=30.0; N=int(SR*DUR)

def read_wav_mono(path):
    w=wave.open(str(path),'rb'); sr=w.getframerate(); ch=w.getnchannels(); n=w.getnframes(); raw=w.readframes(n); w.close()
    d=np.frombuffer(raw,dtype='<i2').astype(np.float32)/32768.0
    if ch>1: d=d.reshape(-1,ch).mean(axis=1)
    if sr!=SR:
        nn=round(len(d)*SR/sr); d=np.interp(np.linspace(0,1,nn),np.linspace(0,1,len(d),endpoint=False),d).astype(np.float32)
    return d

def write_wav(path,data,channels=1):
    data=np.clip(data,-1,1); pcm=(data*32767).astype('<i2')
    w=wave.open(str(path),'wb'); w.setnchannels(channels); w.setsampwidth(2); w.setframerate(SR); w.writeframes(pcm.tobytes()); w.close()

# 1. narration track
starts=[0.40,7.45,12.55,18.55,23.55]
voice=np.zeros(N,np.float32)
for i,st in enumerate(starts,1):
    x=read_wav_mono(AUDIO/f'v{i}.wav')
    f=int(.008*SR); x[:f]*=np.linspace(0,1,f,dtype=np.float32); x[-f:]*=np.linspace(1,0,f,dtype=np.float32)
    a=int(st*SR); b=min(N,a+len(x)); voice[a:b]+=x[:b-a]
voice=voice/np.max(np.abs(voice))*0.82
write_wav(ROOT/'narration_30.wav',voice)

# 2. original score
rng=np.random.default_rng(314)
t=np.arange(N,dtype=np.float64)/SR
mix=np.zeros(N,dtype=np.float64)

def add(sig,st,gain=1.0,arr=None):
    if arr is None: arr=mix
    i=int(round(st*SR));
    if i<0: sig=sig[-i:]; i=0
    j=min(N,i+len(sig))
    if j>i: arr[i:j]+=sig[:j-i]*gain

def env_ad(n,attack,release):
    e=np.ones(n,dtype=np.float32); a=int(attack*SR); r=int(release*SR)
    if a>0: e[:min(a,n)]=np.linspace(0,1,min(a,n),dtype=np.float32)
    if r>0: e[-min(r,n):]=np.minimum(e[-min(r,n):],np.linspace(1,0,min(r,n),dtype=np.float32))
    return e

def chord(freqs,st,dur,gain=.025,attack=1.2,release=1.4):
    n=int(dur*SR); tt=np.arange(n,dtype=np.float32)/SR
    y=np.zeros(n,dtype=np.float32)
    for k,f in enumerate(freqs):
        vib=0.25*np.sin(2*np.pi*(4.0+0.17*k)*tt+k*.7)
        y += (0.60*np.sin(2*np.pi*f*tt + vib + k*.4) + 0.23*np.sin(2*np.pi*f*2*tt + .2*k) + 0.10*np.sin(2*np.pi*f*3*tt+.8*k) + 0.12*np.sin(2*np.pi*f*0.501*tt + .5*k)).astype(np.float32)
    add(y/np.max(np.abs(y)+1e-6)*env_ad(n,attack,release), st, gain)

# D minor → F → Dm → Bb → Gm → D major-ish lift at final
for st,dur,fs in [
    (0.0,7.15,[73.42,110.0,146.83,174.61]),
    (6.7,5.45,[87.31,130.81,174.61,220.0]),
    (11.8,6.35,[73.42,110.0,146.83,220.0]),
    (17.8,5.25,[58.27,116.54,174.61,233.08]),
    (22.7,4.15,[98.0,146.83,196.0,233.08]),
    (26.45,3.55,[73.42,110.0,146.83,185.0,220.0]),
]:
    chord(fs,st,dur,gain=.030,attack=1.05,release=1.5)

def piano(note,st,dur=3.0,amp=.05):
    n=int(dur*SR); tt=np.arange(n,dtype=np.float32)/SR
    y=np.zeros(n,dtype=np.float32)
    # soft felt piano-like tone: fundamental + diminishing partials
    y += 0.68*np.sin(2*np.pi*note*tt)*np.exp(-tt*1.3)
    y += 0.23*np.sin(2*np.pi*note*2.003*tt+.3)*np.exp(-tt*2.0)
    y += 0.09*np.sin(2*np.pi*note*3.01*tt+.8)*np.exp(-tt*3.0)
    a=int(.008*SR); y[:a]*=np.linspace(0,1,a)
    add(y,st,amp)

for note,st,d in [(293.66,0.15,4.0),(349.23,1.4,4.2),(440.00,2.3,3.4),(523.25,8.05,4.0),(440.00,9.4,4.0),(349.23,10.4,3.2),(440.0,13.45,3.0),(523.25,15.0,3.0),(587.33,19.0,3.6),(466.16,20.5,3.0),(392.0,23.2,4.0),(440.0,24.8,3.0),(587.33,27.3,4.0),(440.0,28.0,4.0)]:
    piano(note,st,d,amp=.034)

# low soft impacts (heartbeat / scene transitions)
for st,g in [(0.0,.16),(7.15,.20),(12.2,.11),(18.2,.09),(26.7,.22)]:
    n=int(.9*SR); tt=np.arange(n,dtype=np.float32)/SR
    phase=2*np.pi*(55*tt + (34-55)*tt*tt/(2*.9))
    y=np.sin(phase)*np.exp(-tt*7.0).astype(np.float32)
    add(y,st,g)
    # airy room swell before transition
    wn=int(.6*SR); wt=np.arange(wn,dtype=np.float32)/SR
    no=rng.normal(0,1,wn).astype(np.float32); no=np.convolve(no,np.ones(44)/44,mode='same')
    add(no*np.sin(np.pi*wt/.6)**2,st-.36,.022)

# reverb via synthetic decaying-noise impulse response (FFT convolution)
ir_n=int(2.7*SR); tt=np.arange(ir_n,dtype=np.float32)/SR
ir=(rng.normal(0,1,ir_n).astype(np.float32)*np.exp(-tt*1.8))
# smooth top end of impulse a little
ir=np.convolve(ir,np.ones(20)/20,mode='same'); ir/=np.sqrt(np.sum(ir*ir))
def conv(x,ir):
    n=1<<(len(x)+len(ir)-1).bit_length()
    y=np.fft.irfft(np.fft.rfft(x,n)*np.fft.rfft(ir,n),n)[:len(x)]
    return y.astype(np.float32)
wet=conv(mix.astype(np.float32),ir)
music=mix.astype(np.float32)*0.82 + wet*0.34
# fade in/out
f=int(.6*SR); music[:f]*=np.linspace(0,1,f,dtype=np.float32)**2; music[-int(1.0*SR):]*=np.linspace(1,0,int(1.0*SR),dtype=np.float32)**2
music=music/np.max(np.abs(music)+1e-6)*0.55
# stereo: slight widening, decorrelate with delayed channel, keep centre
delay=int(.008*SR)
left=music
right=np.roll(music,delay)*0.96
stereo=np.stack([left,right],axis=1).astype(np.float32)
write_wav(ROOT/'music_30.wav',stereo,channels=2)
print('voice',np.max(np.abs(voice)),'music peak',np.max(np.abs(stereo)),'len',len(voice))
