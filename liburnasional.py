import requests
import pandas as pd
import time

# 1. Setup Awal
base_url = "https://apiliburnasional.vercel.app/api"
tahun = "2026"

# List untuk menampung semua data dari Jan - Des
all_holidays = []

print(f"--- Memulai Pengambilan Data Tahun {tahun} ---")

# 2. Looping dari Bulan 1 sampai 12
for bulan in range(1, 13):
    url = f"{base_url}/{tahun}/{bulan}"
    
    try:
        print(f"Mengambil data bulan {bulan}...", end=" ")
        
        response = requests.get(url)
        
        if response.status_code == 200:
            data = response.json()
            
            # Cek apakah data tidak kosong
            if data:
                # Menambahkan data bulan ini ke list utama
                # Kita tambahkan info bulan agar jelas di Excel
                for item in data:
                    item['bulan_ke'] = bulan 
                    all_holidays.append(item)
                print("OK (Data ditemukan)")
            else:
                print("Kosong (Tidak ada libur)")
        else:
            print(f"Gagal (Status: {response.status_code})")
            
    except Exception as e:
        print(f"Error: {e}")

    # Jeda 1 detik agar tidak dianggap spam oleh server API
    time.sleep(1) 

print("-" * 30)

# 3. Simpan ke Excel jika data terkumpul
if all_holidays:
    df = pd.DataFrame(all_holidays)
    
    # Mengatur urutan kolom agar lebih enak dibaca (Opsional)
    # Sesuaikan dengan key yang dikembalikan API, biasanya:
    # ['holiday_date', 'holiday_name', 'is_national_holiday', 'bulan_ke']
    
    nama_file = f"Full_Libur_Nasional_{tahun}.xlsx"
    df.to_excel(nama_file, index=False)
    
    print(f"SUKSES! Data satu tahun penuh disimpan di: {nama_file}")
    print(f"Total hari libur ditemukan: {len(df)}")
else:
    print("Tidak ada data yang berhasil dikumpulkan.")