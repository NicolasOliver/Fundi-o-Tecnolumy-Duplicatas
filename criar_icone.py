# criar_icone.py
from PIL import Image

img = Image.open("bds_assessoria_contbil_logo.jpg")
img.save("bds_icon.ico", format='ICO', sizes=[(256,256), (128,128), (64,64), (32,32), (16,16)])
print("Ícone criado!")