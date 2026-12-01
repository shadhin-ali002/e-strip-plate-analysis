"""Crop and orient routines."""
from __future__ import annotations

from .inputs import (
    dataclass,
    math,
    re,
)
from .photo_index import (
    Optional,
    Path,
)

import numpy as np

from PIL import Image as PILImage, ImageDraw, ImageFont, ImageOps

from scipy import ndimage, optimize, signal

try:
    import cv2
except ImportError:
    cv2 = None

def safe_name(value):
    return re.sub(r'[^\w. -]', '_', str(value)).strip('. ') or 'unnamed'

FOLDER_RAW_ALIGNED = "NG_Raw_Images"          # cropped + strip vertical JPG

FOLDER_RAW_WHITE = "NG_Raw_W_Images"          # circular white-bg JPG

FOLDER_RAW_TRANSPARENT = "NG_Raw_N_Images"    # circular transparent PNG

IMAGE_TYPE_RAW_JPG = "Raw_Cropped_Aligned_JPG"

IMAGE_TYPE_CIRCULAR_WHITE_JPG = "Circular_WhiteBG_JPG"

IMAGE_TYPE_CIRCULAR_PNG = "Circular_Transparent_PNG"

@dataclass
class PlateRecord:
    image_path: Path
    isolate: str
    antibiotic: str
    mic_value: Optional[str] = None
    category: str = "Unknown"
    mcfarland: Optional[str] = None
    source_folder: str = ""
    image_type: str = IMAGE_TYPE_RAW_JPG  # one of the three types

_LABEL_CROP_MARGIN = 1.10

_LABEL_GENEROUS_MARGIN = 1.35

_LABEL_ORIENT_MIN_CONF = 1.20

_LABEL_CIRC_R_FACTOR = 0.997

_LABEL_AA_SCALE = 4

_LABEL_FONT_FRAC = 0.028

_LABEL_BOX_PAD = 8

_LABEL_GAP_FRAC = 0.010

_LABEL_PAD_FRAC = 0.018

@dataclass(frozen=True)
class _PlateCircle:
    center_x: float
    center_y: float
    radius: float

def _label_detect_circle(image_bgr) -> Optional["_PlateCircle"]:
    height, width = image_bgr.shape[:2]
    if min(height, width) < 100:
        return None
    gray = cv2.cvtColor(image_bgr, cv2.COLOR_BGR2GRAY)
    blur = cv2.medianBlur(gray, 9)
    scale = min(1.0, 900.0 / max(height, width))
    small = cv2.resize(
        blur,
        (max(1, int(round(width * scale))), max(1, int(round(height * scale)))),
        interpolation=cv2.INTER_AREA,
    )
    sh, sw = small.shape[:2]
    md = min(sh, sw)
    circles = cv2.HoughCircles(
        small, cv2.HOUGH_GRADIENT, dp=1.2, minDist=max(50, md // 2),
        param1=80, param2=45, minRadius=max(20, int(md * 0.18)), maxRadius=max(25, int(md * 0.54)),
    )
    if circles is not None:
        center = np.array([sw / 2.0, sh / 2.0])
        best = min(
            circles[0],
            key=lambda c: float(np.linalg.norm(c[:2] - center)) - 0.45 * float(c[2]),
        )
        cx, cy, radius = best / scale
        if radius >= 0.15 * min(height, width):
            return _PlateCircle(float(cx), float(cy), float(radius))
    edges = cv2.Canny(blur, 40, 120)
    edges = cv2.dilate(edges, np.ones((5, 5), np.uint8), iterations=2)
    contours, _ = cv2.findContours(edges, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    if not contours:
        return None
    contour = max(contours, key=cv2.contourArea)
    (cx, cy), radius = cv2.minEnclosingCircle(contour)
    if radius < 0.15 * min(height, width):
        return None
    return _PlateCircle(float(cx), float(cy), float(radius))

def _label_crop_square(image_bgr, circle: "_PlateCircle", margin: float):
    height, width = image_bgr.shape[:2]
    pr = circle.radius * margin
    x0 = int(math.floor(circle.center_x - pr))
    y0 = int(math.floor(circle.center_y - pr))
    x1 = int(math.ceil(circle.center_x + pr))
    y1 = int(math.ceil(circle.center_y + pr))
    pad_l, pad_t = max(0, -x0), max(0, -y0)
    pad_r, pad_b = max(0, x1 - width), max(0, y1 - height)
    padded = cv2.copyMakeBorder(image_bgr, pad_t, pad_b, pad_l, pad_r, cv2.BORDER_REFLECT_101)
    x0 += pad_l; x1 += pad_l; y0 += pad_t; y1 += pad_t
    crop = padded[y0:y1, x0:x1]
    crop_c = _PlateCircle(
        float((circle.center_x + pad_l) - x0),
        float((circle.center_y + pad_t) - y0),
        float(circle.radius),
    )
    return crop, crop_c

def _label_find_strip_angle(crop_bgr, circle: "_PlateCircle"):
    gray = cv2.cvtColor(crop_bgr, cv2.COLOR_BGR2GRAY).astype(np.float32)
    h, w = gray.shape[:2]
    scale = min(1.0, 900.0 / max(h, w))
    if scale < 1.0:
        gray = cv2.resize(gray, (0, 0), fx=scale, fy=scale, interpolation=cv2.INTER_AREA)
    h, w = gray.shape[:2]
    cx, cy, radius = circle.center_x * scale, circle.center_y * scale, circle.radius * scale
    yy, xx = np.mgrid[0:h, 0:w]
    rd = np.sqrt((xx - cx) ** 2 + (yy - cy) ** 2)
    plate_mask = (rd < 0.88 * radius) & (rd > 0.03 * radius)
    values = gray[plate_mask]
    if values.size < 500:
        return None, 0.0
    thr = np.percentile(values, 93)
    bright = ((gray > thr) & plate_mask).astype(np.uint8)
    col = bright.sum(axis=0).astype(np.float32)
    col = cv2.GaussianBlur(col.reshape(1, -1), (1, 25), 0).ravel()
    low = max(0, int(cx - 0.32 * radius))
    high = min(w, int(cx + 0.32 * radius))
    if high <= low:
        return None, 0.0
    peak_x = low + int(np.argmax(col[low:high]))
    peak_v = float(col[peak_x])
    if peak_v < 20:
        return None, 0.0
    left = peak_x
    while left > 0 and col[left] > 0.30 * peak_v:
        left -= 1
    right = peak_x
    while right < w - 1 and col[right] > 0.30 * peak_v:
        right += 1
    sw = right - left + 1
    if sw < 5 or sw > 0.20 * radius:
        peak_x = int(np.argmax(col))
        peak_v = float(col[peak_x])
        left = peak_x
        while left > 0 and col[left] > 0.25 * peak_v:
            left -= 1
        right = peak_x
        while right < w - 1 and col[right] > 0.25 * peak_v:
            right += 1
        sw = right - left + 1
        if sw < 5 or sw > 0.22 * radius:
            return None, 0.0
    band = bright.copy()
    band[:, :max(0, left - 3)] = 0
    band[:, min(w, right + 4):] = 0
    ys, xs = np.where(band > 0)
    if len(xs) < 80:
        return None, 0.0
    pts = np.column_stack((xs.astype(np.float64), ys.astype(np.float64)))
    cen = pts - pts.mean(axis=0)
    cov = (cen.T @ cen) / len(pts)
    evals, evecs = np.linalg.eigh(cov)
    i = int(np.argmax(evals))
    vx, vy = evecs[:, i]
    angle = math.degrees(math.atan2(vy, vx))
    if angle > 90:
        angle -= 180
    if angle < -90:
        angle += 180
    conf = float(evals[i] / (evals.sum() + 1e-9)) * min(5.0, len(xs) / 2000.0)
    return float(angle), max(conf, 1.5)

def _label_rotate_vertical(image_bgr, circle: "_PlateCircle", strip_angle: float):
    pos = 90.0 - strip_angle
    neg = -90.0 - strip_angle
    rot = pos if abs(pos) <= abs(neg) else neg
    M = cv2.getRotationMatrix2D((circle.center_x, circle.center_y), -rot, 1.0)
    h, w = image_bgr.shape[:2]
    return cv2.warpAffine(image_bgr, M, (w, h), flags=cv2.INTER_LINEAR, borderMode=cv2.BORDER_REFLECT_101)

def _label_get_font(size: int):
    for name in ("arialbd.ttf", "Arial Bold.ttf", "DejaVuSans-Bold.ttf", "arial.ttf", "Arial.ttf", "DejaVuSans.ttf"):
        try:
            return ImageFont.truetype(name, size)
        except (OSError, IOError):
            pass
    return ImageFont.load_default()

def _label_square_band(plate_rgb: "PILImage.Image", label_text: str) -> "PILImage.Image":
    w, h = plate_rgb.size
    font = _label_get_font(max(10, int(w * _LABEL_FONT_FRAC)))
    measure = ImageDraw.Draw(plate_rgb)
    bbox = measure.textbbox((0, 0), label_text, font=font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    bw, bh = tw + 2 * _LABEL_BOX_PAD, th + 2 * _LABEL_BOX_PAD
    gap = max(4, int(w * _LABEL_GAP_FRAC))
    bot = max(6, int(w * _LABEL_PAD_FRAC))
    canvas = PILImage.new("RGB", (w, h + gap + bh + bot), (245, 245, 245))
    canvas.paste(plate_rgb.convert("RGB"), (0, 0))
    bx = max(0, min((w - bw) // 2, w - bw))
    by = h + gap
    draw = ImageDraw.Draw(canvas, "RGBA")
    draw.rectangle([bx, by, bx + bw, by + bh], fill=(255, 255, 255, 255))
    draw.text((bx + _LABEL_BOX_PAD - bbox[0], by + _LABEL_BOX_PAD - bbox[1]), label_text, font=font, fill=(0, 0, 0))
    return canvas

def _label_make_circular_rgba(plate_crop_bgr, circle: "_PlateCircle") -> "PILImage.Image":
    h, w = plate_crop_bgr.shape[:2]
    scale = max(1, int(_LABEL_AA_SCALE))
    er = max(1.0, circle.radius * _LABEL_CIRC_R_FACTOR)
    high = np.zeros((h * scale, w * scale), dtype=np.uint8)
    cv2.circle(
        high,
        (int(round(circle.center_x * scale)), int(round(circle.center_y * scale))),
        int(round(er * scale)), 255, thickness=-1, lineType=cv2.LINE_AA,
    )
    alpha = cv2.resize(high, (w, h), interpolation=cv2.INTER_AREA)
    rgba = cv2.cvtColor(plate_crop_bgr, cv2.COLOR_BGR2RGBA)
    rgba[:, :, 3] = alpha
    return PILImage.fromarray(rgba, mode="RGBA")

def _label_circular_labeled(circular: "PILImage.Image", label_text: str) -> "PILImage.Image":
    plate = circular.convert("RGBA")
    w, h = plate.size
    font = _label_get_font(max(10, int(w * _LABEL_FONT_FRAC)))
    measure = ImageDraw.Draw(plate)
    bbox = measure.textbbox((0, 0), label_text, font=font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    bw, bh = tw + 2 * _LABEL_BOX_PAD, th + 2 * _LABEL_BOX_PAD
    gap = max(4, int(w * _LABEL_GAP_FRAC))
    bot = max(6, int(w * _LABEL_PAD_FRAC))
    canvas = PILImage.new("RGBA", (w, h + gap + bh + bot), (0, 0, 0, 0))
    canvas.alpha_composite(plate, (0, 0))
    bx = max(0, min((w - bw) // 2, w - bw))
    by = h + gap
    draw = ImageDraw.Draw(canvas, "RGBA")
    draw.rectangle([bx, by, bx + bw, by + bh], fill=(255, 255, 255, 255))
    draw.text((bx + _LABEL_BOX_PAD - bbox[0], by + _LABEL_BOX_PAD - bbox[1]), label_text, font=font, fill=(0, 0, 0))
    return canvas

def _label_rgba_to_white_rgb(im: "PILImage.Image") -> "PILImage.Image":
    if im.mode == "RGB":
        return im
    bg = PILImage.new("RGB", im.size, (255, 255, 255))
    rgba = im.convert("RGBA")
    bg.paste(rgba, mask=rgba.split()[-1])
    return bg

def plate_circle(image):
    gray=ImageOps.grayscale(image)
    gray.thumbnail((400,400))
    arr=np.asarray(gray,dtype=float)
    h,w=arr.shape
    small=min(w,h)
    dx=ndimage.gaussian_filter(arr,1,order=(0,1))
    dy=ndimage.gaussian_filter(arr,1,order=(1,0))
    ang=np.arange(0,2*np.pi,2*np.pi/100)
    co,si=np.cos(ang),np.sin(ang)
    def contrast(par):
        x,y,r=par
        coords=np.array([y+r*si,x+r*co])
        edge=np.abs(ndimage.map_coordinates(dx,coords,order=1)*co+ndimage.map_coordinates(dy,coords,order=1)*si)
        return float(np.median(edge))
    # Search for a sustained radial edge, suppressing isolated frame corners.
    bounds=((w*.27,w*.73),(h*.27,h*.73),(small*.26,small*.50))
    res=optimize.differential_evolution(lambda par:-contrast(par),bounds,seed=12,popsize=12,maxiter=45,tol=.005)
    if -res.fun<2:
        # A clean, narrow rim on a plain background has a narrow optimum.
        # Sweep radius explicitly to seed a local fit in that case.
        starts=[]
        radii=np.linspace(*bounds[2],100)
        for xx in np.linspace(w*.35,w*.65,13):
            for yy in np.linspace(h*.35,h*.65,13):
                coords=np.array([yy+radii[:,None]*si,xx+radii[:,None]*co])
                edge=np.abs(ndimage.map_coordinates(dx,coords,order=1)*co+ndimage.map_coordinates(dy,coords,order=1)*si)
                strength=np.median(edge,axis=1)
                i=int(np.argmax(strength))
                starts.append((strength[i],(xx,yy,radii[i])))
        best,guess=max(starts)
        local=optimize.minimize(lambda q:-contrast(q),guess,method="Nelder-Mead", options={"maxiter":180})
        if -local.fun > -res.fun:res=local
    if -res.fun<2: raise ValueError("dish boundary has insufficient radial evidence")
    sx=image.width/w; sy=image.height/h
    x,y,r=res.x
    return x*sx,y*sy,r*(sx+sy)/2

def est_crop(source, target, key, drug, rounded):
    with PILImage.open(source) as input_image:
        rgb=ImageOps.exif_transpose(input_image).convert("RGB")
    if cv2 is not None:
        bgr=cv2.cvtColor(np.asarray(rgb),cv2.COLOR_RGB2BGR)
        circle=_label_detect_circle(bgr)
        if circle is None:raise ValueError("dish boundary not detected")
        work,circle=_label_crop_square(bgr,circle,_LABEL_GENEROUS_MARGIN)
        angle,confidence=_label_find_strip_angle(work,circle)
        if angle is not None and confidence>=_LABEL_ORIENT_MIN_CONF:
            work=_label_rotate_vertical(work,circle,angle)
        crop,circle=_label_crop_square(work,circle,_LABEL_CROP_MARGIN)
        plate=PILImage.fromarray(cv2.cvtColor(crop,cv2.COLOR_BGR2RGB))
        circular=_label_make_circular_rgba(crop,circle)
        alignment="OpenCV strip alignment" if angle is not None and confidence>=_LABEL_ORIENT_MIN_CONF else "OpenCV: strip orientation uncertain"
    else:
        cx,cy,r=plate_circle(rgb)
        m=r*1.1
        plate=rgb.crop(tuple(round(v) for v in (cx-m,cy-m,cx+m,cy+m)))
        small=np.asarray(ImageOps.grayscale(plate).resize((256,256)),dtype=float)
        y,x=np.indices(small.shape)
        inside=(x-128)**2+(y-128)**2<94**2
        thresh=np.percentile(small[inside],90)
        mask=inside & (small>=thresh) & (small>np.median(small[inside])+18)
        components,n=ndimage.label(mask)
        alignment="Pillow/SciPy: strip orientation uncertain"
        if n:
            largest=1+np.bincount(components.ravel())[1:].argmax()
            dots=np.column_stack(np.where(components==largest))
            if len(dots)>40:
                eigen,axes=np.linalg.eigh(np.cov(dots.T))
                if eigen[1]>6*max(eigen[0],1):
                    dy,dx=axes[:,-1]
                    plate=plate.rotate(math.degrees(math.atan2(dy,dx))-90,resample=PILImage.Resampling.BICUBIC)
                    alignment="Pillow/SciPy strip alignment"
        circular=plate.convert("RGBA")
        alpha=PILImage.new("L",plate.size)
        margin=plate.width*(1-1/1.1)/2
        ImageDraw.Draw(alpha).ellipse((margin,margin,plate.width-margin,plate.height-margin),fill=255)
        circular.putalpha(alpha)
    label=f"{key} • {drug} • Rounded E-strip MIC: {rounded if rounded is not None else 'missing'} µg/mL"
    band=_label_square_band(plate,label)
    circ=_label_circular_labeled(circular,label)
    records=[]
    for kind,folder,suffix,image in [
        (IMAGE_TYPE_RAW_JPG,FOLDER_RAW_ALIGNED,".jpg",band),
        (IMAGE_TYPE_CIRCULAR_WHITE_JPG,FOLDER_RAW_WHITE,"_circ.jpg",_label_rgba_to_white_rgb(circ)),
        (IMAGE_TYPE_CIRCULAR_PNG,FOLDER_RAW_TRANSPARENT,"_circ.png",circ)]:
        dest=target/folder/(safe_name(source.stem)+suffix)
        dest.parent.mkdir(parents=True,exist_ok=True)
        image.save(dest,quality=95)
        records.append(PlateRecord(dest,key,drug,image_type=kind,source_folder=target.name))
    return records,alignment
