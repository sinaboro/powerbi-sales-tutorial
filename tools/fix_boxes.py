# 33~112번 캡처의 빨간 상자 바로잡기
# 원인: shot3.ps1 의 -box 는 "x,y,너비,높이" 인데 "x1,y1,x2,y2" 로 넘겨서 상자가 너무 크게 그려졌다.
# 방법: 잘못 그린 상자 선과 번호 원을 주변 픽셀로 메우고(인페인팅), 올바른 상자를 다시 그린다.
# 사용: python -I tools/fix_boxes.py <shots.txt> <images3 폴더>
import re, sys, shutil
from pathlib import Path
import numpy as np
from PIL import Image, ImageDraw, ImageFont

SHOTS, IMGDIR = Path(sys.argv[1]), Path(sys.argv[2])
F = 1920 / 1456.0                      # 클릭 좌표(1456 폭) → 화면 픽셀
PEN = 4 * F / 2.6                      # shot3.ps1 과 같은 선 굵기
FONT_PX = 13 * F / 2.6 * 2.2           # 번호 글자 크기
D = FONT_PX * 1.5                      # 번호 원 지름
RED = (220, 30, 30)

def parse(line):
    name = re.search(r'-name\s+(\S+)', line).group(1)
    crop = re.search(r'-crop\s+"([^"]+)"', line)
    crop = [float(v) for v in crop.group(1).split(',')] if crop else None
    boxes = []
    if '-box' in line:
        for b in re.findall(r'"([\d.,]+)"', line.split('-box', 1)[1]):
            p = b.split(',')
            if len(p) >= 4:
                boxes.append(([float(v) for v in p[:4]], p[4] if len(p) > 4 else ''))
    return name, crop, boxes

def heal(arr, mask, iters=60):
    """mask 영역을 바깥 픽셀 평균으로 반복해서 메운다(간단한 확산 인페인팅)."""
    a = arr.astype(np.float32)
    known = ~mask
    a[mask] = 0
    for _ in range(iters):
        s = np.zeros_like(a); c = np.zeros(mask.shape, np.float32)
        for dy, dx in ((1,0),(-1,0),(0,1),(0,-1)):
            sh = np.roll(np.roll(a, dy, 0), dx, 1)
            kn = np.roll(np.roll(known, dy, 0), dx, 1).astype(np.float32)
            s += sh * kn[..., None]; c += kn
        upd = mask & (c > 0)
        a[upd] = s[upd] / c[upd][:, None]
        known = known | upd
    return a.clip(0, 255).astype(np.uint8)

def heal_local(arr, mask, pad=6):
    """mask 를 연결된 덩어리마다 작은 영역으로 잘라 메운다(빠름)."""
    from scipy import ndimage
    lab, n = ndimage.label(ndimage.binary_dilation(mask, iterations=2))
    for sl in ndimage.find_objects(lab):
        ya, yb = max(0, sl[0].start - pad), min(arr.shape[0], sl[0].stop + pad)
        xa, xb = max(0, sl[1].start - pad), min(arr.shape[1], sl[1].stop + pad)
        sub = mask[ya:yb, xa:xb]
        it = int(max(sub.shape) if min(sub.shape) > 12 else min(sub.shape)) + 4
        arr[ya:yb, xa:xb] = heal(arr[ya:yb, xa:xb], sub, iters=min(it, 40))
    return arr

def fix_lines(arr, rects, band):
    """수평·수직 선 띠는 바로 바깥 줄을 복사해서 메운다(글자 보존에 유리)."""
    h, w = arr.shape[:2]
    for (x0, y0, x1, y1) in rects:
        xa, xb = max(0, int(x0 - band)), min(w, int(x1 + band) + 1)
        ya, yb = max(0, int(y0 - band)), min(h, int(y1 + band) + 1)
        for y in (y0, y1):                       # 위·아래 선
            if not (-band <= y < h + band): continue
            r0, r1 = max(0, int(y - band)), min(h, int(y + band) + 1)
            up, dn = r0 - 1, r1
            for r in range(r0, r1):
                src = up if (r - r0) < (r1 - r0) / 2 and up >= 0 else (dn if dn < h else up)
                if 0 <= src < h: arr[r, xa:xb] = arr[src, xa:xb]
        for x in (x0, x1):                       # 왼쪽·오른쪽 선
            if not (-band <= x < w + band): continue
            c0, c1 = max(0, int(x - band)), min(w, int(x + band) + 1)
            lf, rt = c0 - 1, c1
            for c in range(c0, c1):
                src = lf if (c - c0) < (c1 - c0) / 2 and lf >= 0 else (rt if rt < w else lf)
                if 0 <= src < w: arr[ya:yb, c] = arr[ya:yb, src]
    return arr

def main():
    lines = [l for l in SHOTS.read_text(encoding='utf-8').splitlines() if l.strip()]
    bak = IMGDIR.parent / 'images3_bak'; bak.mkdir(exist_ok=True)
    font = ImageFont.truetype('C:/Windows/Fonts/arialbd.ttf', 20)
    done = 0
    for line in lines:
        name, crop, boxes = parse(line)
        num = int(name.split('_')[0])
        if num < 33 or not boxes: continue
        p = IMGDIR / f'{name}.png'
        if not p.exists(): print('없음', name); continue
        src = bak / p.name
        if not src.exists(): shutil.copy2(p, src)        # 원본 백업(한 번만)
        img = Image.open(src).convert('RGB'); arr = np.array(img)
        cx, cy, cw = (crop[0], crop[1], crop[2]) if crop else (0, 0, 1456)
        s = img.width / (cw * F)                           # 화면 픽셀 → 이미지 픽셀 배율
        def to_img(x, y): return ((x - cx) * F * s, (y - cy) * F * s)
        band = max(2.0, PEN * s / 2 + 1.6)
        wrong, badges = [], []
        for (a, b, c, d), lab in boxes:
            X0, Y0 = to_img(a, b); X1, Y1 = to_img(a + c, b + d)   # 잘못 그려진 상자(x,y,w,h 로 해석된 것)
            wrong.append((X0, Y0, X1, Y1))
            if lab:
                dd = D * s; bx = max(0, X0 - dd * 0.55); by = max(0, Y0 - dd * 0.55)
                badges.append((bx, by, dd))
        arr = fix_lines(arr, wrong, band)
        H, W = arr.shape[:2]
        m = np.zeros((H, W), bool)
        for bx, by, dd in badges:                            # 번호 원 자리
            yy, xx = np.ogrid[:H, :W]
            r = dd / 2 + 2.5; ccx, ccy = bx + dd / 2, by + dd / 2
            m |= (xx - ccx) ** 2 + (yy - ccy) ** 2 <= r * r
        near = np.zeros((H, W), bool)                        # 잘못된 선 주변 띠
        b2 = int(band) + 3
        for (x0, y0, x1, y1) in wrong:
            xa, xb = max(0, int(x0) - b2), min(W, int(x1) + b2 + 1)
            ya, yb = max(0, int(y0) - b2), min(H, int(y1) + b2 + 1)
            for y in (y0, y1):
                if -b2 <= y < H + b2: near[max(0, int(y) - b2):min(H, int(y) + b2 + 1), xa:xb] = True
            for x in (x0, x1):
                if -b2 <= x < W + b2: near[ya:yb, max(0, int(x) - b2):min(W, int(x) + b2 + 1)] = True
        R, G, B = (arr[..., i].astype(int) for i in range(3))
        m |= near & (R - G > 50) & (R - B > 50)              # 남은 빨간 선 조각
        if m.any(): arr = heal_local(arr, m)
        out = Image.fromarray(arr); dr = ImageDraw.Draw(out)
        lw = max(2, round(PEN * s))
        for (a, b, c, d), lab in boxes:                      # 올바른 상자: x1,y1,x2,y2
            X0, Y0 = to_img(a, b); X1, Y1 = to_img(c, d)
            dr.rectangle([X0, Y0, X1, Y1], outline=RED, width=lw)
            if lab:
                dd = D * s; bx = max(0, X0 - dd * 0.55); by = max(0, Y0 - dd * 0.55)
                dr.ellipse([bx, by, bx + dd, by + dd], fill=RED)
                f = font.font_variant(size=max(8, int(FONT_PX * s)))
                dr.text((bx + dd / 2, by + dd / 2), lab, fill='white', font=f, anchor='mm')
        out.save(p); done += 1
    print('고친 캡처', done)

main()
