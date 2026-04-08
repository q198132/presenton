from enum import Enum


class ImageProvider(Enum):
    PEXELS = "pexels"
    PIXABAY = "pixabay"
    GEMINI_FLASH = "gemini_flash"
    NANOBANANA_PRO = "nanobanana_pro"
    DALLE3 = "dall-e-3"
    GPT_IMAGE_1_5 = "gpt-image-1.5"
    COMFYUI = "comfyui"
    SEEDREAM = "seedream"  # 火山引擎 Seedream 5.0
    Z_IMAGE = "z-image-turbo"  # 阿里 z-image-turbo
