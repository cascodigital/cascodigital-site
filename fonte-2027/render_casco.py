import numpy as n
from PIL import Image
from pathlib import Path
# Orthographic studio view of an ellipsoidal carapace. Surface coordinates
# determine each scute and the polished bevel running around its perimeter.
W,H=1200,980
y,x=n.mgrid[:H,:W]; u=(x-W*.5)/485; v=(H*.50-y)/485
def rot(a):
 c,s=n.cos(a),n.sin(a);return n.array([[c,-s],[s,c]])
R=n.eye(3);R[:2,:2]=rot(.40)
T=n.eye(3);T[1:,1:]=rot(-.64);R=R@T
scale=n.array([1.05,.71,.50]);Q=R@n.diag(1/scale**2)@R.T
b=Q[0,2]*u+Q[1,2]*v; d=b*b-Q[2,2]*(Q[0,0]*u*u+2*Q[0,1]*u*v+Q[1,1]*v*v-1)
z=(-b+n.sqrt(n.maximum(0,d)))/Q[2,2]
p=n.stack([u,v,z],axis=-1)@R/scale
sx,sy,sz=p.transpose(2,0,1)
seeds=[]
for a in [-.82,-.43,0,.43,.82]:seeds.append((a,0))
for sign in [-1,1]:
 for a in [-.72,-.245,.245,.72]:seeds.append((a,sign*.53*n.sqrt(1-a*a)))
 for a in n.linspace(-.95,.95,10):seeds.append((a,sign*.92*n.sqrt(1-a*a)))
best=n.full_like(u,10.); second=best.copy()
for a,c in seeds:
 dist=(sx-a)**2+(sy-c)**2*.84
 second=n.minimum(second,n.maximum(best,dist));best=n.minimum(best,dist)
edge=n.sqrt(second)-n.sqrt(best); seam=n.exp(-(edge/.017)**2)
def norm(t):return t/(n.linalg.norm(t,axis=-1,keepdims=True)+1e-9)
N=norm((p/scale)@R.T)
gy,gx=n.gradient(.009*n.exp(-edge/.040)+.007*best)
N=norm(N+n.stack([gx*430,-gy*430,n.zeros_like(u)],axis=-1))
ref=2*N*N[:,:,2,None];ref[:,:,2]-=1
rx,ry,rz=ref.transpose(2,0,1)
def band(t,w):return n.exp(-(t/w)**2)
f=(1-n.clip(N[:,:,2],0,1))**2
s1=band(ry-.55+.23*rx,.115)*(.38+.62*band(rx+.18,.72))
s2=band(rx+.62-.20*ry,.065);s3=band(ry+.59+.21*rx,.09)
# Long studio softboxes and amber light below the translucent shell.
amber=.08+.42*best+ .7*s3+.5*f+.46*n.exp(-edge/.065)
img=n.stack([.034+amber*.76,.045+amber*.33,.05+amber*.074],axis=-1)
img+=(s1*.8+s2*.52)[:,:,None]*n.array([.97,.90,.72])
img+=seam[:,:,None]*n.array([.85,.54,.19])
img+=band(rz-.08,.07)[:,:,None]*n.array([.10,.14,.14])
mask=n.clip(d*95,0,1)
# Glowing base rim surrounds the scutes.
rim=band(sz+.04,.031)+.40*band(sz+.13,.021)
img+=rim[:,:,None]*n.array([.67,.43,.15])
img*=n.where(sz<-.10,.58,1)[:,:,None]
rng=n.random.default_rng(2)
img+=rng.normal(0,.004,size=u.shape)[:,:,None]
rgba=n.dstack([n.clip(img,0,1),mask])
Image.fromarray(n.uint8(rgba*255)).save('/tmp/casco-vitrine/casco.webp',quality=94)
