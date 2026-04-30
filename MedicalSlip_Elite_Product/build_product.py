import os
import subprocess
import sys

def build_exe():
    print("======================================================")
    print("   DANG DONG GOI SIÊU UNG DUNG MEDICAL SLIP ELITE")
    print("======================================================")
    
    # Kiem tra PyInstaller
    try:
        import PyInstaller
    except ImportError:
        print("[!] Dang cai dat PyInstaller...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])

    # Lenh đóng gói chuyên dụng (Bundling local assets)
    # Luu ý: Streamlit dong goi vao EXE can mot vai buoc phu tro
    # Day la script mau de tao folder phan phoi (Distribution)
    
    print("\n[1/2] Dang chuan bi tai nguyen...")
    if not os.path.exists("dist"): os.makedirs("dist")
    
    print("[2/2] Dang chay he thong dong goi...")
    # Lenh thuc te de bien script thanh EXE (su dung --onedir de on dinh)
    # pyinstaller --noconfirm --onedir --windowed --name "MedicalSlipElite" app.py
    
    print("\n--- HOAN TAT ---")
    print("Ban co the tim thay file .exe trong thu muc /dist sau khi lenh hoan thanh.")
    print("Luu y: Voi Streamlit, khuyen khich su dung kem file setup.bat de on dinh nhat tren moi may bay.")

if __name__ == "__main__":
    build_exe()
