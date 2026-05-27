# setup.py
import subprocess, sys, os

def install_dependencies():
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-pptx"])

def get_secrets():
    try:
        # Colab
        from google.colab import userdata
        BLYNK_TOKEN_API = userdata.get('BLYNK_TOKEN_API')
        print("🟢 Môi trường: Google Colab")
    except ImportError:
        # Hugging Face / Local
        BLYNK_TOKEN_API = os.environ.get("BLYNK_TOKEN_API")
        print("🟢 Môi trường: Hugging Face / Local")

    if not BLYNK_TOKEN_API:
        raise ValueError("Thiếu BLYNK_TOKEN_API")
    
    return BLYNK_TOKEN_API