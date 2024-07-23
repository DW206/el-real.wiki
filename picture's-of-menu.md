from PIL import Image

# Open the images
image_paths = [
    '/mnt/data/20240721_235654.heic',
    '/mnt/data/20240721_235644.heic',
    '/mnt/data/20240721_235639.jpg'
]

# Load the images
images = [Image.open(path) for path in image_paths]
images
from PIL import Image
import piexif

# Load the JPG image
image_path = '/mnt/data/20240721_235639.jpg'

# Open the image and extract its EXIF data
image = Image.open(image_path)
exif_data = piexif.load(image.info['exif'])

# Display the image and its EXIF data
image.show(), exif_data
from PIL import Image

# Load the JPG image
image_path = '/mnt/data/20240721_235639.jpg'
image = Image.open(image_path)

# Display the image
image.show()
