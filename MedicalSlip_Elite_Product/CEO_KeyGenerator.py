import hashlib

def generate_license_key(machine_id):
    """
    Thuật toán bí mật để tạo Key từ mã máy của khách
    """
    secret_salt = "MEDICAL_ELITE_PROVIP_2026"
    raw_key = machine_id + secret_salt
    hashed_key = hashlib.sha256(raw_key.encode()).hexdigest().upper()
    # Định dạng key: MES-XXXXX-XXXXX-XXXXX
    return f"MES-{hashed_key[:5]}-{hashed_key[10:15]}-{hashed_key[20:25]}"

if __name__ == "__main__":
    print("======================================================")
    print("   CONG CU TAO KEY BAN QUYEN - MEDICAL SLIP ELITE")
    print("   (DAI LY / SẾP DUNG DE BAN PHAN MEM)")
    print("======================================================")
    m_id = input("Nhap Ma may (Hardware ID) tu khach hang: ").strip()
    if m_id:
        key = generate_license_key(m_id)
        print("\n" + "="*50)
        print(f"   KEY BAN QUYEN CUA KHACH HANG LA:")
        print(f"   {key}")
        print("="*50)
        print("\n[TIP] Hay copy ma nay va gui cho khach sau khi nhan thanh toan.")
    else:
        print("[!] Vui long nhap ma may cua khach hang.")
    input("\nNhan Enter de thoat...")
