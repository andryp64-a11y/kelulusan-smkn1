from flask import Flask, render_template, request, send_file, flash, redirect, url_for
import pandas as pd
from docxtpl import DocxTemplate
from docx2pdf import convert
import io
import os
import pythoncom

app = Flask(__name__)
# Secret key diperlukan untuk fitur flash message (pesan penolakan)
app.secret_key = 'smkn1mananggu_exclusive_key'

def cari_siswa(nisn):
    if not os.path.exists('data_siswa.csv'):
        return None
    # Membaca CSV dengan deteksi pemisah otomatis
    df = pd.read_csv('data_siswa.csv', sep=None, engine='python')
    df.columns = df.columns.str.strip()
    
    # Cari NISN yang cocok
    hasil = df[df['nisn'].astype(str).str.strip() == str(nisn).strip()]
    
    if not hasil.empty:
        return hasil.to_dict('records')[0]
    return None

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/cek_lulus', methods=['POST'])
def cek_lulus():
    nisn = request.form.get('nisn')
    siswa = cari_siswa(nisn)
    
    if siswa:
        return render_template('hasil.html', siswa=siswa)
    else:
        # Memberikan pesan penolakan yang elegan jika NISN tidak ditemukan
        flash("AKSES DITOLAK: NISN TIDAK TERDAFTAR DI DALAM SISTEM")
        return redirect(url_for('index'))

@app.route('/download/<nisn>')
def download_surat(nisn):
    siswa = cari_siswa(nisn)
    if siswa:
        # Inisialisasi COM untuk Windows agar tidak error saat konversi
        pythoncom.CoInitialize()
        
        # Inisialisasi variabel nama file agar bisa diakses di blok finally
        temp_docx = f"temp_{nisn}.docx"
        temp_pdf = f"Surat_Kelulusan_{nisn}.pdf"
        
        try:
            # 1. Buka Template Word (Pastikan template menggunakan Times New Roman 12)
            doc = DocxTemplate("template_surat.docx")
            
            # 2. Isi Data (Context)
            context = {
                'nama': siswa.get('nama', '-'),
                'ttl': siswa.get('ttl', '-'),
                'nisn': siswa.get('nisn', '-'),
                'jurusan': siswa.get('jurusan', '-'),
                'rata_raport': siswa.get('rata_raport', 0),
                'nilai_pkl': siswa.get('nilai_pkl', 0),
                'nilai_ukk': siswa.get('nilai_ukk', 0),
                'status_lulus': str(siswa.get('status', 'BELUM LULUS')).upper()
            }
            doc.render(context)
            
            # 3. Simpan Word Sementara & Konversi ke PDF
            doc.save(temp_docx)
            convert(temp_docx, temp_pdf) # Pastikan MS Word terinstal di sistem
            
            # 4. Kirim file PDF ke Siswa
            return_data = io.BytesIO()
            with open(temp_pdf, 'rb') as f:
                return_data.write(f.read())
            return_data.seek(0)
            
            return send_file(
                return_data,
                as_attachment=True,
                download_name=f"Surat_Kelulusan_{siswa['nama']}.pdf",
                mimetype='application/pdf'
            )
            
        except Exception as e:
            return f"Terjadi kesalahan teknis: {str(e)}"
        finally:
            # 5. Hapus file sampah (temp) dengan pengecekan keberadaan file
            if os.path.exists(temp_docx):
                os.remove(temp_docx)
            if os.path.exists(temp_pdf):
                os.remove(temp_pdf)
            
            # Uninitialize COM
            pythoncom.CoUninitialize()
            
    return "Data tidak ditemukan."

if __name__ == '__main__':
    # Jalankan aplikasi
    app.run(debug=False)