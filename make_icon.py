from PIL import Image, ImageDraw
im=Image.new("RGBA",(256,256),(0,0,0,0))
d=ImageDraw.Draw(im)
d.rounded_rectangle((8,8,248,248),radius=54,fill="#2259ce")
d.ellipse((61,61,195,195),outline="white",width=12)
d.line((128,37,128,219),fill="white",width=11)
d.line((37,128,219,128),fill="white",width=11)
d.ellipse((107,107,149,149),fill="white")
im.save("icon.ico",sizes=[(16,16),(24,24),(32,32),(48,48),(64,64),(128,128),(256,256)])
