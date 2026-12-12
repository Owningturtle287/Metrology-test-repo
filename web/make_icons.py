from PIL import Image, ImageDraw
from pathlib import Path
root = Path(__file__).parent
for size in (192, 512):
    im = Image.new("RGBA", (512,512), "#f5f7fb")
    d = ImageDraw.Draw(im)
    d.rounded_rectangle((16,16,496,496),108,fill="#2259ce")
    d.ellipse((122,122,390,390),outline="white",width=24)
    d.line((256,74,256,438),fill="white",width=22)
    d.line((74,256,438,256),fill="white",width=22)
    d.ellipse((214,214,298,298),fill="white")
    im.resize((size,size),Image.Resampling.LANCZOS).convert("RGB").save(root / f"icon-{size}.png")
