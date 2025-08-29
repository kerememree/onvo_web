from datetime import datetime
from flask import Flask, render_template, request, redirect, url_for, session, flash, send_file, make_response
import sqlite3
import os
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
import json
import io
import codecs
import base64
from PIL import Image
from io import BytesIO

# Openpyxl kütüphanesi importları
import openpyxl
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Alignment, Font, Border, Side, PatternFill

# Flask Uygulaması
app = Flask(__name__)
app.secret_key = 'onvo_super_secret'
DATABASE = 'database/onvo.db'

# JSONEncoder'ı Flask uygulamasına kaydetme (JSON işleme için)
app.json_encoder = json.JSONEncoder

# Jinja2 için özel bir filtre ekleme
@app.template_filter('from_json')
def from_json_filter(json_string):
    """Jinja2 şablonlarında bir JSON dizesini Python nesnesine dönüştürür."""
    if json_string:
        return json.loads(json_string)
    return {}

# Ürün Kategorileri (Artık Alt Kategoriler/Markalar yerine Modellerle)
URUN_KATEGORILERI = {
    'TV': [
        '43OV6000F', '42OV6000F', '24OV5002H', '24OV6000H', '32OV5000H', '32OV6000H',
        '43OVF9000F', '50OVF9000UQ', '55OVF9000UQ', '65OVF9000UQ', '70OVF9000UQ',
        '75OVF9000UQ', '85OVF9000UQ', '24OV5001H', '24OV6001H', '24OVF6000H',
        '24OVF6001H', '32OVF9000H', '100OVF9000UQ', '55OVF9001UQ', '65OVF9000UQ'
    ],
    'Scooter': [
        'OV-007X','OV-012 X PLUS', 'RX-04','RX-01','OV-011','OV-007','OV-012','OV-013',
        'RX-05', 'RX-07', 'ST-08', 'RX-06 PLUS', 'OV-013 X PLUS' 
    ],
    'Küçük Ev Aletleri': [
        'OVCM02', 'OVCM03', 'OVDSS01X', 'OVDSS02PLUS', 'OVDSS03',
        'OVFRY12', 'OVFRY13', 'OVKC01', 'OVKC02', 'OVTC02',
        'OVTM01', 'OVTM02', 'OVTST02', 'OVTST03'
    ]
}

# Arıza Türleri (Kategoriye ve şimdi modele özel)
ARIZA_TURU_SECENEKLERI_DICT = {
    'TV': [
        'ARZ-02-GÖRÜNTÜ BOZUK', 'ARZ-03-SİNYAL YOK', 'ARZ-04-PİKSEL', 'ARZ-05-ARKA IŞIK YOK', 'ARZ-06-YAZILIM HATASI',
        'ARZ-07-PANEL KIRIK', 'ARZ-08-GÖLGE', 'ARZ-09-SİNYAL YOK', 'ARZ-10-SES YOK', 'ARZ-11-MALZEME SORUNU', 'ARZ-12-IR ARIZASI',
        'ARZ-13-İNTERNET YOK', 'ARZ-14-PANEL ARIZASI', 'ARZ-15-ANA KART ARIZASI', 'ARZ-16-BURNING MODE',
        'ARZ-17-KANAL YÜKLEMİYOR', 'ARZ-18-AÇILMIYOR', 'ARZ-19-YATAY ÇİZGİ', 'ARZ-20-DİKEY ÇİZGİ',
        'ARZ-21-E.D.I.D HATASI', 'ARZ-22-WHITE BALANCE HATASI', 'ARZ-23-HDMI HATASI', 'ARZ-24-ÇİZİK PANEL',
        'ARZ-25-ÇİZİK KAPAK', 'ARZ-26-H-POT HATASI', 'ARZ-27-PANELDE YABANCI MADDE', 'ARZ-28-KUMANDA ALGILAMIYOR',
        'ARZ-29-POWER TUŞU', 'ARZ-34-LEKE', 'ARZ-36-CİHAZ DONUYOR', 'ARZ-37-BRAKET HATALI', 'Diğer'
    ],
    'Scooter': {
        'ST-08': [
            '21E Kontrol Cihazı Hatası',
            '22E Hızlandırıcı Hatası',
            '23E Motor Sensörü Hatası',
            '25E Fren Hatası',
            '30E Gösterge veya Kontrolcü İletişim Hatası',
            'Diğer'
        ],
        'RX-06': [
            '3E-Arka Motor Hatası',
            '4E- Düşük Voltaj Hatası.(Düşük akü voltaj koruması)',
            '5E- Fren Seviyesi Hatası',
            '6E- Arka Motor Salonu Hatası(bağlı değil veya hasarlı)',
            '16E- Ön motor salonu hatası.',
            '7E- Hızlandırıcı hatası.',
            '8E- Arka denetleyici hatası.',
            '18E- Ön denetleyici hatası.',
            '10E- Cihaz ve kontroller iletişim hatası, cihazdan sinyal alınamadı.(Sarı kablo bağlanmıyor)',
            '15E- Cihaz ve kontroller iletişim hatası, cihazdan sinyal alınamadı.(Yeşil kablo bağlanmıyor)',
            'Diğer'
        ],
        'RX-05': [
            '3E- Kontrolör ve motor bağlantı sorunu',
            '4E- Alçak gerilim koruması',
            '5E- Fren sorunu',
            '6E- Motor salonu bağlantı sorunu',
            '7E- Hızlandırıcı sorunu',
            '8E- Kontrolör sorunu',
            'Diğer'
        ],
        'RX-04': [
            'E1- Gaz sorunu, Ekran bağlantısı',
            'E2- Fren hatası, Fren kolları bağlantısı',
            'E3- Motor hatası, Motor salonunun bağlantısı',
            'E4- Ana kablo hatası, bağlantısı',
            'E5- Aşırı sıcaklık hatası, Denetleyici sıcaklığı çok yüksek',
            'E6- Denetleyici hatası, kontrol bağlantısı',
            'E8- Akü gerilim hatası, pili kontrol ediniz',
            'Diğer'
        ],
        'OV-013 X PLUS': [
            '3E- Arka Motor Hatası',
            '4E- Düşük Voltaj Hatası (düşük akü voltaj koruması)',
            '5E- Fren Seviyesi hatası',
            '6E- Arka Motor hatası (bağlanmıyor veya hasarlı)',
            '18E- Ön Kontrolör hatası',
            '10E- Enstrüman ve kontrolör iletişim hatası, kontrolör cihazdan sinyal alamadı (sarı kablo bağlanmıyor).',
            '15E- Cihaz ve kontrolör iletişim hatası, cihaz kontrolörden sinyal alamadı (yeşil kablo bağlanmıyor).',
            'Diğer'
        ],
        # Diğer scooter modelleri için henüz arıza türleri tanımlanmadı, boş kalacak
        'OV-007X': [],
        'OV-012 X PLUS': [
            '3E – Arka motor kabloları doğru bağlanmıyor',
             '4E – Düşük voltaj koruması',
             '5E – Fren sorunu',
             '6E – Arka motor hall bağlantı sorunu',
             '7E – Hızlandırıcı sorunu',
             '8E – Arka kontrolör sorunu',
             '15E – Ekran bilgi alamıyor. Ekran ve kontrolör arasındaki bağlantıyı kontrol edin, yeşil kablo bağlanmadı',
             '10E – Kontrolör bilgi alamıyor. Ekran ve kontrolör arasındaki bağlantıyı kontrol edin, sarı kablo bağlanmadı',
             '16E – Ön motor hall bağlantı sorunu',
             '13E – Arka motor kabloları doğru bağlanmıyor',
             '18E – Ön kontrolör sorunu',
             'Diğer'

            
            ],
        'RX-07': [],
        'RX-01': [ 
            'E1- Gaz kelebegi hatası',
            'E2- Kontrolör/Iletişim hatası',
            'E3- Pil koruması/Aşırı voltaj',
            'E4- Fren Arızası',
            'Diğer'


        ],
        'OV-007': [],
        'OV-011': [],
        'OV-012': [],
        'OV-013': []
    },
    'Küçük Ev Aletleri': [] # Henüz tanımlanmadı
}

# Yönetici Kayıt Anahtarları
ADMIN_REGISTRATION_KEYS = [
    'A9F4G7D2L3K8W1P', 'Q2W3E4R5T6Y7U8I', 'Z8X7C6V5B4N3M2A',
    'M1N2B3V4C5X6Z7L', 'R6T7Y8U9I0O1P2A', 'T5Y6U7I8O9P0A1S',
    'E4R5T6Y7U8I9O0P', 'C3V4B5N6M7A8S9D', 'B2N3M4A5S6D7F8G',
    'L1K2J3H4G5F6D7S', 'H0G9F8D7S6A5P4O', 'U1I2O3P4A5S6D7F',
    'W9E8R7T6Y5U4I3O', 'A0S1D2F3G4H5J6K', 'Q1W2E3R4T5Y6U7I',
    'V9C8X7Z6L5K4J3H', 'K4L5Z6X7C8V9B0N', 'N3M4A5S6D7F8G9H',
    'O2P3A4S5D6F7G8H', 'J1K2L3Z4X5C6V7B'
]

# Bant Şefi Kayıt Anahtarları (YENİ)
BAND_SEFI_REGISTRATION_KEYS = [
    'Z8K3W1Q9T6L2V7C', 'R5E7Y9U2O3P1A8S', 'M4N2B6V1C9X7Z0L',
    'J3H5G8F2D4S6A1P', 'Q9W2E5R8T3Y6U0I', 'B7N4M1A5S9D2F3G',
    'L8K1J4H9G2F5D6S', 'C6V3X2Z5L0K7J1H', 'U2I4O7P9A1S3D6F',
    'T5R9E6W1Q3Y8U0O'
]

# Veritabanını Başlatma
def init_db():
    """
    Veritabanı dosyalarını ve tablolarını başlatır.
    users: Kullanıcı giriş bilgileri.
    admin_users: Yönetici giriş bilgileri.
    band_sefi_users: Bant Şefi giriş bilgileri (YENİ).
    barkodlar: Ürün barkod kayıtları.
    kategori_barkod_ayarlari: Kategoriye özel barkod alanı tanımlamaları.
    """
    os.makedirs("database", exist_ok=True)
    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()

    # Kullanıcılar tablosu
    c.execute('''
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            assigned_category TEXT DEFAULT 'Hepsi'
        )
    ''')

    # assigned_category sütunu yoksa ekle
    try:
        c.execute("ALTER TABLE users ADD COLUMN assigned_category TEXT DEFAULT 'Hepsi'")
    except sqlite3.OperationalError as e:
        if "duplicate column name: assigned_category" not in str(e):
            print(f"Kullanıcılara sütun eklerken hata: {e}")


    # Yönetici kullanıcılar tablosu
    c.execute('''
        CREATE TABLE IF NOT EXISTS admin_users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL
        )
    ''')

    # YENİ: Bant Şefi kullanıcılar tablosu
    c.execute('''
        CREATE TABLE IF NOT EXISTS band_sefi_users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            assigned_category TEXT NOT NULL
        )
    ''')
    # band_sefi_users için assigned_category sütunu yoksa ekle
    try:
        c.execute("ALTER TABLE band_sefi_users ADD COLUMN assigned_category TEXT")
    except sqlite3.OperationalError as e:
        if "duplicate column name: assigned_category" not in str(e):
            print(f"Bant şeflerine sütun eklerken hata: {e}")


    # Barkodlar tablosu
    c.execute('''
        CREATE TABLE IF NOT EXISTS barkodlar (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tarih TEXT,
            mamul TEXT,
            goruntu TEXT,
            anakart TEXT,
            ariza_aciklama TEXT,
            gorsel_path TEXT,
            kategori TEXT,
            alt_kategori TEXT,
            ek_barkodlar TEXT,
            kaydeden_kullanici TEXT DEFAULT 'Bilinmiyor',
            ariza_turu TEXT,
            diger_ariza_aciklama TEXT,
            last_changed_barcode_fields TEXT DEFAULT '[]',
            barcode_change_history TEXT DEFAULT '[]'
        )
    ''')

    # kaydeden_kullanici sütunu yoksa ekle
    try:
        c.execute("ALTER TABLE barkodlar ADD COLUMN kaydeden_kullanici TEXT DEFAULT 'Bilinmiyor'")
    except sqlite3.OperationalError as e:
        if "duplicate column name: kaydeden_kullanici" not in str(e):
            print(f"Sütun eklerken hata: {e}")

    # ariza_turu sütunu yoksa ekle
    try:
        c.execute("ALTER TABLE barkodlar ADD COLUMN ariza_turu TEXT")
    except sqlite3.OperationalError as e:
        if "duplicate column name: ariza_turu" not in str(e):
            print(f"Sütun eklerken hata: {e}")

    # diger_ariza_aciklama sütunu yoksa ekle
    try:
        c.execute("ALTER TABLE barkodlar ADD COLUMN diger_ariza_aciklama TEXT")
    except sqlite3.OperationalError as e:
        if "duplicate column name: diger_ariza_aciklama" not in str(e):
            print(f"Sütun eklerken hata: {e}")
    
    # last_changed_barcode_fields sütunu yoksa ekle (geriye dönük uyumluluk için)
    try:
        c.execute("ALTER TABLE barkodlar ADD COLUMN last_changed_barcode_fields TEXT DEFAULT '[]'")
    except sqlite3.OperationalError as e:
        if "duplicate column name: last_changed_barcode_fields" not in str(e):
            print(f"Sütun eklerken hata: {e}")

    # barcode_change_history sütunu yoksa ekle
    try:
        c.execute("ALTER TABLE barkodlar ADD COLUMN barcode_change_history TEXT DEFAULT '[]'")
    except sqlite3.OperationalError as e:
        if "duplicate column name: barcode_change_history" not in str(e):
            print(f"Sütun eklerken hata: {e}")

    # Kategori Barkod Ayarları tablosu
    c.execute('''
        CREATE TABLE IF NOT EXISTS kategori_barkod_ayarlari (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kategori_adi TEXT NOT NULL,
            alt_kategori_adi TEXT,
            barkod_alanlari TEXT NOT NULL,
            UNIQUE(kategori_adi, alt_kategori_adi)
        )
    ''')

    conn.commit()
    conn.close()
    print("Veritabanı başarıyla başlatıldı, tüm tablolar kontrol edildi/oluşturuldu.")


# ---------------------------------
# Ana Sayfa Yönlendirmesi
# ---------------------------------
@app.route('/')
def index():
    """Kullanıcı veya yönetici giriş seçim ekranına yönlendirir."""
    return render_template('index.html')

# ---------------------------------
# Kullanıcı Girişi
# ---------------------------------
@app.route('/login', methods=['GET', 'POST'])
def login():
    """Kullanıcı girişini yönetir."""
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']

        conn = sqlite3.connect(DATABASE)
        c = conn.cursor()
        c.execute('SELECT * FROM users WHERE username = ?', (username,))
        user = c.fetchone()
        conn.close()

        if user and check_password_hash(user[2], password):
            session['user'] = user[1]
            # Kullanıcının atanan kategorisini oturuma kaydet
            session['user_assigned_category'] = user[4]
            flash('Giriş başarılı!', 'success')
            return redirect(url_for('dashboard'))
        else:
            flash('Geçersiz giriş bilgileri.', 'danger')

    return render_template('login.html')

# ---------------------------------
# Kullanıcı Kayıt
# ---------------------------------
@app.route('/register', methods=['GET', 'POST'])
def register():
    """Yeni kullanıcı kaydını yönetir."""
    if request.method == 'POST':
        username = request.form['username']
        email = request.form['email']
        password = generate_password_hash(request.form['password'])
        assigned_category = request.form.get('assigned_category') # "Hepsi" seçeneği kaldırıldığı için varsayılan yok

        if not assigned_category:
            flash('Lütfen bir kategori seçin.', 'danger')
            return render_template('register.html', urun_kategorileri=URUN_KATEGORILERI)

        try:
            conn = sqlite3.connect(DATABASE)
            c = conn.cursor()
            c.execute('INSERT INTO users (username, password, email, assigned_category) VALUES (?, ?, ?, ?)',
                      (username, password, email, assigned_category))
            conn.commit()
            conn.close()
            flash('Kayıt başarılı. Şimdi giriş yapabilirsiniz.', 'success')
            return redirect(url_for('login'))
        except sqlite3.IntegrityError:
            flash('Kullanıcı adı veya e-posta zaten kullanımda.', 'danger')

    return render_template('register.html', urun_kategorileri=URUN_KATEGORILERI)

# ---------------------------------
# Kullanıcı Çıkış
# ---------------------------------
@app.route('/logout')
def logout():
    """Kullanıcı oturumunu kapatır."""
    session.clear()
    flash('Çıkış yapıldı.', 'info')
    return redirect(url_for('login'))

# ---------------------------------
# Yönetici Girişi
# ---------------------------------
@app.route('/admin_login', methods=['GET', 'POST'])
def admin_login():
    """Yönetici girişini yönetir."""
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']

        conn = sqlite3.connect(DATABASE)
        c = conn.cursor()
        c.execute('SELECT * FROM admin_users WHERE username = ?', (username,))
        admin_user = c.fetchone()
        conn.close()

        if admin_user and check_password_hash(admin_user[2], password):
            session['admin_user'] = admin_user[1]
            flash('Yönetici girişi başarılı!', 'success')
            return redirect(url_for('admin_dashboard'))
        else:
            flash('Geçersiz yönetici giriş bilgileri.', 'danger')

    return render_template('admin_login.html')

# ---------------------------------
# Yönetici Kayıt (Sadece ilk kurulum için)
# ---------------------------------
@app.route('/admin_register', methods=['GET', 'POST'])
def admin_register():
    """Yeni yönetici hesabı kaydını yönetir."""
    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM admin_users")
    admin_count = c.fetchone()[0]
    conn.close()

    if request.method == 'POST':
        username = request.form['username']
        password = generate_password_hash(request.form['password'])
        email = request.form['email'] # Yönetici kayıt formuna e-posta alanı eklendi

        if admin_count > 0: # Zaten yöneticiler varsa, anahtarı kontrol et
            secret_key = request.form.get('secret_key')
            if secret_key not in ADMIN_REGISTRATION_KEYS:
                flash('Geçersiz kayıt anahtarı.', 'danger')
                # Anahtar geçersizse, admin_count'ı tekrar gönder
                return render_template('admin_register.html', admin_count=admin_count)
    
        conn = sqlite3.connect(DATABASE)
        c = conn.cursor()
        try:
            c.execute('INSERT INTO admin_users (username, password) VALUES (?, ?)',
                      (username, password))
            conn.commit()
            flash('Yönetici hesabı başarıyla oluşturuldu.', 'success')
            return redirect(url_for('admin_login'))
        except sqlite3.IntegrityError:
            flash('Bu kullanıcı adı zaten mevcut.', 'danger')
        finally:
            conn.close()
    
    # GET isteği veya POST hatası için, admin_count'ı şablona gönder
    return render_template('admin_register.html', admin_count=admin_count)

# ---------------------------------
# Yönetici Çıkış
# ---------------------------------
@app.route('/admin_logout')
def admin_logout():
    """Yönetici oturumunu kapatır."""
    session.pop('admin_user', None)
    flash('Yönetici oturumu kapatıldı.', 'info')
    return redirect(url_for('admin_login'))

# ---------------------------------
# Yönetici Paneli
# ---------------------------------
@app.route('/admin_dashboard')
def admin_dashboard():
    """Yönetici paneli ana sayfasını ve istatistikleri görüntüler."""
    if 'admin_user' not in session:
        return redirect(url_for('admin_login'))

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()

    # Toplam kullanıcı sayısı
    c.execute("SELECT COUNT(*) FROM users")
    total_users = c.fetchone()[0]

    # Toplam barkod kayıt sayısı
    c.execute("SELECT COUNT(*) FROM barkodlar")
    total_barkods = c.fetchone()[0]

    # Tarih formatı GG.AA.YYYY SS:DD, bu yüzden SQL karşılaştırması için dönüştürüyoruz.
    date_format_sql = "SUBSTR(tarih, 7, 4) || '-' || SUBSTR(tarih, 4, 2) || '-' || SUBSTR(tarih, 1, 2) || SUBSTR(tarih, 11, 6)"

    # Haftalık kaydedilen barkod sayısı
    c.execute(f"SELECT COUNT(*) FROM barkodlar WHERE {date_format_sql} >= STRFTIME('%Y-%m-%d %H:%M', 'now', '-7 days')")
    registered_weekly = c.fetchone()[0]

    # Aylık kaydedilen barkod sayısı
    c.execute(f"SELECT COUNT(*) FROM barkodlar WHERE {date_format_sql} >= STRFTIME('%Y-%m-%d %H:%M', 'now', 'start of month')")
    registered_monthly = c.fetchone()[0]

    # Yıllık kaydedilen barkod sayısı
    c.execute(f"SELECT COUNT(*) FROM barkodlar WHERE {date_format_sql} >= STRFTIME('%Y-%m-%d %H:%M', 'now', 'start of year')")
    registered_yearly = c.fetchone()[0]

    # Kategoriye göre ürün sayıları
    c.execute("SELECT kategori, COUNT(*) FROM barkodlar GROUP BY kategori")
    category_counts = c.fetchall()

    # Son 5 barkod kaydı
    # Ayrıca barcode_change_history sütununu da getiriyoruz (index 14)
    c.execute("SELECT id, tarih, kategori, alt_kategori, mamul, goruntu, anakart, barcode_change_history FROM barkodlar ORDER BY id DESC LIMIT 5")
    latest_barkods_raw = c.fetchall()

    latest_barkods = []
    for barkod_row in latest_barkods_raw:
        barkod_dict = {
            'id': barkod_row[0],
            'tarih': barkod_row[1],
            'kategori': barkod_row[2],
            'alt_kategori': barkod_row[3],
            'mamul': barkod_row[4],
            'goruntu': barkod_row[5],
            'anakart': barkod_row[6],
            'barcode_change_history': json.dumps(json.loads(barkod_row[7])) if barkod_row[7] else json.dumps([]) # JSON dizesi olarak gönder
        }
        latest_barkods.append(barkod_dict)

    # Bant şefi kullanıcılarını al (YENİ EKLENDİ)
    c.execute("SELECT username, assigned_category FROM band_sefi_users ORDER BY username ASC")
    band_sefi_users = c.fetchall()


    conn.close()

    return render_template('admin_dashboard.html',
                           admin_user=session['admin_user'],
                           total_users=total_users,
                           total_barkods=total_barkods,
                           registered_weekly=registered_weekly,
                           registered_monthly=registered_monthly,
                           registered_yearly=registered_yearly,
                           category_counts=category_counts,
                           latest_barkods=latest_barkods,
                           band_sefi_users=band_sefi_users) # Bant şefi kullanıcılarını şablona gönder

# ---------------------------------
# Yönetici - Tüm Kullanıcıları Listele
# ---------------------------------
@app.route('/admin_users_list')
def admin_users_list():
    """Yönetici panelindeki tüm kullanıcıları listeler."""
    if 'admin_user' not in session:
        return redirect(url_for('admin_login'))

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()
    # assigned_category sütununu da getiriyoruz
    c.execute("SELECT id, username, email, assigned_category FROM users ORDER BY id ASC") # ID'ye göre artan sırada sırala
    users = c.fetchall()
    conn.close()
    return render_template('admin_users_list.html', users=users, admin_user=session['admin_user'], urun_kategorileri=URUN_KATEGORILERI)

# ---------------------------------
# Yönetici - Kullanıcı Düzenle
# ---------------------------------
@app.route('/admin_edit_user/<int:user_id>', methods=['GET', 'POST'])
def admin_edit_user(user_id):
    """Yöneticinin kullanıcı detaylarını düzenlemesine izin verir."""
    if 'admin_user' not in session:
        return redirect(url_for('admin_login'))

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()

    if request.method == 'POST':
        username = request.form['username']
        email = request.form['email']
        password = request.form.get('password') # Şifre boş bırakılabilir
        assigned_category = request.form.get('assigned_category', 'Hepsi')

        try:
            if password:
                hashed_password = generate_password_hash(password)
                c.execute('UPDATE users SET username=?, email=?, password=?, assigned_category=? WHERE id=?',
                          (username, email, hashed_password, assigned_category, user_id))
            else:
                c.execute('UPDATE users SET username=?, email=?, assigned_category=? WHERE id=?',
                          (username, email, assigned_category, user_id))
            conn.commit()
            flash('Kullanıcı bilgileri başarıyla güncellendi.', 'success')
            return redirect(url_for('admin_users_list'))
        except sqlite3.IntegrityError:
            flash('Kullanıcı adı veya e-posta zaten kullanımda.', 'danger')
        except Exception as e:
            flash(f'Kullanıcı güncellenirken bir hata oluştu: {e}', 'danger')
        finally:
            conn.close()
    
    # GET isteği
    c.execute('SELECT id, username, email, assigned_category FROM users WHERE id = ?', (user_id,))
    user = c.fetchone()
    conn.close()

    if not user:
        flash('Kullanıcı bulunamadı.', 'danger')
        return redirect(url_for('admin_users_list'))
    
    return render_template('admin_edit_user.html', user=user, admin_user=session['admin_user'], urun_kategorileri=URUN_KATEGORILERI)

# ---------------------------------
# Yönetici - Kullanıcı Sil
# ---------------------------------
@app.route('/admin_delete_user/<int:user_id>')
def admin_delete_user(user_id):
    """Yöneticinin bir kullanıcıyı silmesine ve kullanıcı kimliklerini yeniden sıralamasına izin verir."""
    if 'admin_user' not in session:
        return redirect(url_for('admin_login'))

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()
    try:
        # Kullanıcıyı sil
        c.execute('DELETE FROM users WHERE id = ?', (user_id,))
        conn.commit()

        # Kimlikleri yeniden sırala
        c.execute('''
            CREATE TEMPORARY TABLE users_temp AS
            SELECT username, password, email, assigned_category
            FROM users ORDER BY id ASC
        ''')
        c.execute('DROP TABLE users')
        c.execute('''
            CREATE TABLE users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                password TEXT NOT NULL,
                email TEXT UNIQUE NOT NULL,
                assigned_category TEXT DEFAULT 'Hepsi'
            )
        ''')
        c.execute('''
            INSERT INTO users (username, password, email, assigned_category)
            SELECT username, password, email, assigned_category
            FROM users_temp
        ''')
        c.execute('DROP TABLE users_temp')
        conn.commit()
        flash('Kullanıcı silindi ve kimlikler başarıyla güncellendi.', 'success')
    except Exception as e:
        flash(f'Kullanıcı silinirken bir hata oluştu: {e}', 'danger')
    finally:
        conn.close()
    
    return redirect(url_for('admin_users_list'))


# ---------------------------------
# Yönetici - Tüm Barkodları Listele
# ---------------------------------
@app.route('/admin_all_barkods', methods=['GET'])
def admin_all_barkods():
    """Yönetici panelindeki tüm barkod kayıtlarını listeler ve filtreleme sağlar."""
    if 'admin_user' not in session:
        return redirect(url_for('admin_login'))

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()

    selected_kategori = request.args.get('filter_kategori')
    selected_alt_kategori = request.args.get('filter_alt_kategori')
    selected_time_period = request.args.get('filter_time_period')
    selected_user = request.args.get('filter_user') # Yeni kullanıcı filtresi

    # barcode_change_history sütununu da getiriyoruz (index 14)
    query = '''
        SELECT id, tarih, mamul, goruntu, anakart, ariza_aciklama, gorsel_path, kategori, alt_kategori, ek_barkodlar, kaydeden_kullanici, ariza_turu, diger_ariza_aciklama, last_changed_barcode_fields, barcode_change_history
        FROM barkodlar
    '''
    params = []
    conditions = []

    date_format_sql = "SUBSTR(tarih, 7, 4) || '-' || SUBSTR(tarih, 4, 2) || '-' || SUBSTR(tarih, 1, 2) || SUBSTR(tarih, 11, 6)"


    if selected_kategori and selected_kategori != 'Hepsi':
        conditions.append('kategori = ?')
        params.append(selected_kategori)
    if selected_alt_kategori and selected_alt_kategori not in ('Hepsi', ''):
        conditions.append('alt_kategori = ?')
        params.append(selected_alt_kategori)
    
    # Zaman aralığına göre filtrele
    if selected_time_period:
        if selected_time_period == 'last_7_days':
            conditions.append(f"{date_format_sql} >= STRFTIME('%Y-%m-%d %H:%M', 'now', '-7 days')")
        elif selected_time_period == 'this_month':
            conditions.append(f"{date_format_sql} >= STRFTIME('%Y-%m-%d %H:%M', 'now', 'start of month')")
        elif selected_time_period == 'this_year':
            conditions.append(f"{date_format_sql} >= STRFTIME('%Y-%m-%d %H:%M', 'now', 'start of year')")
    
    # Kullanıcıya göre filtrele
    if selected_user and selected_user != 'Hepsi':
        conditions.append('kaydeden_kullanici = ?')
        params.append(selected_user)

    if conditions:
        query += ' WHERE ' + ' AND '.join(conditions)

    query += ' ORDER BY id DESC'

    c.execute(query, tuple(params))
    barkodlar_db = c.fetchall()

    # Kategori/alt kategori (model) özel barkod ayarlarını al
    c.execute("SELECT kategori_adi, alt_kategori_adi, barkod_alanlari FROM kategori_barkod_ayarlari")
    kategori_barkod_ayarlari = {}
    for row in c.fetchall():
        kategori_adi = row[0]
        alt_kategori_adi = row[1]
        barkod_alanlari = json.loads(row[2])
        if kategori_adi not in kategori_barkod_ayarlari:
            kategori_barkod_ayarlari[kategori_adi] = {}
        kategori_barkod_ayarlari[kategori_adi][alt_kategori_adi if alt_kategori_adi else 'default'] = barkod_alanlari

    # Filtreleme için tüm benzersiz kullanıcıları al
    c.execute("SELECT DISTINCT kaydeden_kullanici FROM barkodlar WHERE kaydeden_kullanici IS NOT NULL AND kaydeden_kullanici != ''")
    all_users = [row[0] for row in c.fetchall()]


    barkodlar_for_template = []
    
    # Filtrelere göre hangi dinamik barkod alanlarının gösterileceğini belirle
    dynamic_barcode_headers_set = set()
    default_barcode_names = ["Mamul", "Görüntü Aktarıcı", "Anakart"]

    # Filtreleme yoksa veya "Hepsi" seçiliyse, tüm kategorilerden olası tüm barkod alanlarını topla
    if (selected_kategori is None or selected_kategori == 'Hepsi') and \
       (selected_alt_kategori is None or selected_alt_kategori == 'Hepsi'):
        dynamic_barcode_headers_set.update(default_barcode_names)
        for kategori_ayari in kategori_barkod_ayarlari.values():
            for alt_kategori_ayari_val in kategori_ayari.values():
                for alan in alt_kategori_ayari_val:
                    dynamic_barcode_headers_set.add(alan['name'])
    else:
        # Filtreleme uygulanmışsa, yalnızca ilgili kategori/modelin barkod alanlarını topla
        effective_kategori_for_headers = selected_kategori if selected_kategori and selected_kategori != 'Hepsi' else None
        effective_alt_kategori_for_headers = selected_alt_kategori if selected_alt_kategori and selected_alt_kategori != 'Hepsi' else None

        if effective_kategori_for_headers and effective_kategori_for_headers in kategori_barkod_ayarlari:
            current_header_settings = None
            if effective_alt_kategori_for_headers and effective_alt_kategori_for_headers in kategori_barkod_ayarlari[effective_kategori_for_headers]:
                current_header_settings = kategori_barkod_ayarlari[effective_kategori_for_headers][effective_alt_kategori_for_headers]
            elif 'default' in kategori_barkod_ayarlari[effective_kategori_for_headers]:
                current_header_settings = kategori_barkod_ayarlari[effective_kategori_for_headers]['default']
            
            if current_header_settings:
                for alan in current_header_settings:
                    dynamic_barcode_headers_set.add(alan['name'])
            else: # Seçilen kategori/model için özel ayar bulunamazsa varsayılanlara dön
                dynamic_barcode_headers_set.update(default_barcode_names)
        else:
            dynamic_barcode_headers_set.update(default_barcode_names) # Kategori seçilmezse varsayılanları göster


    # Sıralı bir liste oluştur (Mamul, Görüntü, Anakart ilk önce)
    def custom_sort(name):
        if name == "Mamul": return 0
        if name == "Görüntü Aktarıcı": return 1
        if name == "Anakart": return 2
        return 3 # Diğerleri alfabetik olarak sıralanır
    
    sorted_dynamic_barcode_names = sorted(list(dynamic_barcode_headers_set), key=custom_sort)


    # Her kayıt için dinamik barkod alanlarını ayrıştır
    # Kullanıcı paneli için ID'leri yeniden sırala
    for i, row in enumerate(barkodlar_db):
        # row[0]: id, row[1]: tarih, row[2]: mamul, row[3]: goruntu, row[4]: anakart
        # row[5]: ariza_aciklama, row[6]: gorsel_path, row[7]: kategori, row[8]: alt_kategori, row[9]: ek_barkodlar
        # row[10]: kaydeden_kullanici, row[11]: ariza_turu, row[12]: diger_ariza_aciklama
        # row[13]: last_changed_barcode_fields, row[14]: barcode_change_history (Yeni)
        current_kategori = row[7]
        current_alt_kategori = row[8]

        ayarlar = None
        if current_kategori in kategori_barkod_ayarlari:
            if current_alt_kategori and current_alt_kategori in kategori_barkod_ayarlari[current_kategori]:
                ayarlar = kategori_barkod_ayarlari[current_kategori][current_alt_kategori]
            elif 'default' in kategori_barkod_ayarlari[current_kategori]:
                ayarlar = kategori_barkod_ayarlari[current_kategori]['default']
        
        barcode_data_for_row = {}
        ek_barkodlar = json.loads(row[9]) if row[9] else {} # ek_barkodlar

        if ayarlar:
            # Ayarlar varsa, her alanı ayarlardaki isme göre doldur
            # Veritabanı sütunları (mamul, goruntu, anakart) ayarlardaki ilk 3 öğeyle eşleşmeli
            # ve diğer dinamik alanlar için ek_barkodlar JSON kullanılmalı.
            db_values = [row[2], row[3], row[4]] # mamul, goruntu, anakart
            
            for idx, field_info in enumerate(ayarlar):
                if idx < len(db_values):
                    barcode_data_for_row[field_info['name']] = db_values[idx]
                else:
                    # Diğer dinamik alanlar ek_barkodlar JSON'dan alınır
                    barcode_data_for_row[field_info["name"]] = ek_barkodlar.get(field_info["name"], '-')
        else:
            # Özel ayar yoksa, varsayılan isimleri ve DB'den gelen değerleri kullan
            barcode_data_for_row["Mamul"] = row[4] # mamul
            barcode_data_for_row["Görüntü Aktarıcı"] = row[5] # goruntu
            barcode_data_for_row["Anakart"] = row[6] # anakart
            # Ek barkodları ekle, ancak çakışan alanlar için değil
            for key, value in ek_barkodlar.items():
                if key not in barcode_data_for_row:
                    barcode_data_for_row[key] = value


        # Tüm sıralı dinamik başlıkların barcode_data_for_row'da mevcut olduğundan emin ol, boş olsa bile
        for header_name in sorted_dynamic_barcode_names:
            if header_name not in barcode_data_for_row:
                barcode_data_for_row[header_name] = '-'


        current_barkod = {
            'id': row[0], # Gerçek veritabanı ID'si
            'display_id': i + 1, # Kullanıcıya gösterilecek sıralı ID
            'tarih': row[1],
            'kategori': row[7],
            'alt_kategori': row[8],
            'ariza_aciklama': row[5], # ariza_aciklama
            'gorsel_path': row[6], # gorsel_path
            'ek_barkodlar_raw': row[9], # Ek barkodların ham JSON'u
            'kaydeden_kullanici': row[10], # Kaydı yapan kullanıcı
            'ariza_turu': row[11], # Arıza türü
            'diger_ariza_aciklama': row[12], # Diğer arıza açıklaması
            'last_changed_barcode_fields': json.dumps(json.loads(row[13])) if row[13] else json.dumps([]), # last_changed_barcode_fields
            'barcode_change_history': json.dumps(json.loads(row[14])) if row[14] else json.dumps([]), # Yeni: Değişiklik Geçmişi
            'barcode_data': barcode_data_for_row # BURADA EKLENDİ
        }
        barkodlar_for_template.append(current_barkod)


    conn.close()

    # Tablo başlıklarını oluştur
    table_headers = ["ID", "Tarih", "Kategori", "Model"]
    table_headers.extend(sorted_dynamic_barcode_names) # Tüm dinamik barkod başlıklarını ekle
    table_headers.extend(["Arıza Türü", "Görsel", "Kaydeden Kullanıcı", "Değişiklik Geçmişi", "İşlem"]) # "Değişiklik Geçmişi" yerine "Değişen Barkodlar"

    return render_template('admin_all_barkods.html',
                           barkodlar=barkodlar_for_template,
                           admin_user=session['admin_user'],
                           urun_kategorileri=URUN_KATEGORILERI,
                           secilen_kategori=selected_kategori,
                           secilen_alt_kategori=selected_alt_kategori,
                           secilen_time_period=selected_time_period,
                           secilen_user=selected_user, # Yeni filtre değişkeni
                           all_users=all_users, # Tüm kullanıcılar
                           table_headers=table_headers,
                           sorted_dynamic_barcode_names=sorted_dynamic_barcode_names) # Yeni: HTML'e gönder

# ---------------------------------
# Yönetici - Tüm Barkodları Excel'e Aktar
# ---------------------------------
@app.route('/export_excel_admin_all_barkods', methods=['GET'])
def export_excel_admin_all_barkods():
    """Filtrelenmiş tüm barkod kayıtlarını yönetici için bir Excel dosyasına aktarır."""
    if 'admin_user' not in session and 'band_sefi_user' not in session:
        flash('Bu işlemi yapmak için giriş yapmalısınız.', 'danger')
        return redirect(url_for('admin_login')) # Veya band_sefi_login

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()

    # İstekten filtre parametrelerini al
    selected_kategori = request.args.get('filter_kategori')
    selected_alt_kategori = request.args.get('filter_alt_kategori')
    selected_time_period = request.args.get('filter_time_period')
    selected_user = request.args.get('filter_user')

    query = '''
        SELECT
            id, tarih, kategori, alt_kategori, mamul, goruntu, anakart, ariza_aciklama, gorsel_path,
            ek_barkodlar, kaydeden_kullanici, ariza_turu, diger_ariza_aciklama, last_changed_barcode_fields,
            barcode_change_history
        FROM barkodlar
    '''
    params = []
    conditions = []
    date_format_sql = "SUBSTR(tarih, 7, 4) || '-' || SUBSTR(tarih, 4, 2) || '-' || SUBSTR(tarih, 1, 2) || SUBSTR(tarih, 11, 6)"

    # Eğer istek bant şefinden geliyorsa, sadece atanan kategorisini filtrele
    if 'band_sefi_user' in session:
        band_sefi_assigned_category = session.get('band_sefi_assigned_category')
        conditions.append('kategori = ?')
        params.append(band_sefi_assigned_category)
        # Bant şefi için URL'den gelen kategori filtresini geçersiz kıl
        selected_kategori = band_sefi_assigned_category
    elif selected_kategori and selected_kategori != 'Hepsi': # Yönetici ise veya kullanıcı ise
        conditions.append('kategori = ?')
        params.append(selected_kategori)
    
    if selected_alt_kategori and selected_alt_kategori not in ('Hepsi', ''):
        conditions.append('alt_kategori = ?')
        params.append(selected_alt_kategori)
    
    if selected_time_period:
        if selected_time_period == 'last_7_days':
            conditions.append(f"{date_format_sql} >= STRFTIME('%Y-%m-%d %H:%M', 'now', '-7 days')")
        elif selected_time_period == 'this_month':
            conditions.append(f"{date_format_sql} >= STRFTIME('%Y-%m-%d %H:%M', 'now', 'start of month')")
        elif selected_time_period == 'this_year':
            conditions.append(f"{date_format_sql} >= STRFTIME('%Y-%m-%d %H:%M', 'now', 'start of year')")

    if selected_user and selected_user != 'Hepsi':
        conditions.append('kaydeden_kullanici = ?')
        params.append(selected_user)

    if conditions:
        query += ' WHERE ' + ' AND '.join(conditions)
    query += ' ORDER BY id DESC' # Tutarlı dışa aktarım için ID'ye göre sırala

    c.execute(query, tuple(params))
    records = c.fetchall()
    conn.close()

    # Dinamik başlıklar için kategori/alt kategori (model) özel barkod ayarlarını al
    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()
    c.execute("SELECT kategori_adi, alt_kategori_adi, barkod_alanlari FROM kategori_barkod_ayarlari")
    kategori_barkod_ayarlari = {}
    for row in c.fetchall():
        kategori_adi = row[0]
        alt_kategori_adi = row[1]
        barkod_alanlari = json.loads(row[2])
        if kategori_adi not in kategori_barkod_ayarlari:
            kategori_barkod_ayarlari[kategori_adi] = {}
        kategori_barkod_ayarlari[kategori_adi][alt_kategori_adi if alt_kategori_adi else 'default'] = barkod_alanlari
    conn.close()

    dynamic_barcode_headers_set = set()
    default_barcode_names = ["Mamul", "Görüntü Aktarıcı", "Anakart"]
    
    # Başlıkları belirleme mantığı: Filtreye göre veya tüm kategorilerden
    current_filter_kategori_for_headers = selected_kategori # Bu, Excel dışa aktarımı için kullanılan filtre kategorisidir
    
    if current_filter_kategori_for_headers and current_filter_kategori_for_headers != 'Hepsi':
        if selected_alt_kategori and selected_alt_kategori != 'Hepsi' and \
           current_filter_kategori_for_headers in kategori_barkod_ayarlari and \
           selected_alt_kategori in kategori_barkod_ayarlari[current_filter_kategori_for_headers]:
            
            for alan in kategori_barkod_ayarlari[current_filter_kategori_for_headers][selected_alt_kategori]:
                dynamic_barcode_headers_set.add(alan['name'])
        
        elif current_filter_kategori_for_headers in kategori_barkod_ayarlari:
            category_has_custom_fields = False
            for model_key, model_settings in kategori_barkod_ayarlari[current_filter_kategori_for_headers].items():
                if model_settings:
                    category_has_custom_fields = True
                    for alan in model_settings:
                        dynamic_barcode_headers_set.add(alan['name'])
            
            if not category_has_custom_fields:
                if 'default' in kategori_barkod_ayarlari[current_filter_kategori_for_headers] and kategori_barkod_ayarlari[current_filter_kategori_for_headers]['default']:
                    for alan in kategori_barkod_ayarlari[current_filter_kategori_for_headers]['default']:
                        dynamic_barcode_headers_set.add(alan['name'])
                else:
                    dynamic_barcode_headers_set.update(default_barcode_names)
        else:
            dynamic_barcode_headers_set.update(default_barcode_names)
    
    else: # "Hepsi" kategorisi seçiliyse veya filtreleme uygulanmamışsa
        dynamic_barcode_headers_set.update(default_barcode_names)
        for kategori_ayari in kategori_barkod_ayarlari.values():
            for alt_kategori_ayari_val in kategori_ayari.values():
                for alan in alt_kategori_ayari_val:
                    dynamic_barcode_headers_set.add(alan['name'])
    
    def custom_sort(name):
        if name == "Mamul": return 0
        if name == "Görüntü Aktarıcı": return 1
        if name == "Anakart": return 2
        return 3
    
    sorted_dynamic_barcode_names = sorted(list(dynamic_barcode_headers_set), key=custom_sort)

    # Excel için sabit başlıkları tanımla
    excel_headers = ["ID", "Tarih", "Kategori", "Model"]
    excel_headers.extend(sorted_dynamic_barcode_names)
    excel_headers.extend(["Arıza Türü", "Görsel", "Kaydeden Kullanıcı", "Değişiklik Geçmişi"])

    # Yeni bir Excel çalışma kitabı oluştur ve aktif sayfayı seç
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Barkod Kayıtları"

    # Başlık stillerini uygula
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    header_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    header_alignment = Alignment(horizontal="center", vertical="center")

    # Başlıkları ilk satıra yaz
    for col_num, header_text in enumerate(excel_headers, 1):
        cell = sheet.cell(row=1, column=col_num, value=header_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = header_border
        cell.alignment = header_alignment
    
    # Varsayılan sütun genişliklerini ayarla
    sheet.column_dimensions['A'].width = 5
    sheet.column_dimensions['B'].width = 20
    sheet.column_dimensions['C'].width = 15
    sheet.column_dimensions['D'].width = 20

    # Dinamik barkod sütunları
    start_col_dynamic = 5
    for i, header_name in enumerate(sorted_dynamic_barcode_names):
        sheet.column_dimensions[openpyxl.utils.get_column_letter(start_col_dynamic + i)].width = 25

    # Arıza Türü, Görsel, Kaydeden Kullanıcı, Değişiklik Geçmişi sütunları
    sheet.column_dimensions[openpyxl.utils.get_column_letter(start_col_dynamic + len(sorted_dynamic_barcode_names))].width = 40 # Arıza Türü
    sheet.column_dimensions[openpyxl.utils.get_column_letter(start_col_dynamic + len(sorted_dynamic_barcode_names) + 1)].width = 15 # Görsel
    sheet.column_dimensions[openpyxl.utils.get_column_letter(start_col_dynamic + len(sorted_dynamic_barcode_names) + 2)].width = 20 # Kaydeden Kullanıcı sütunu
    sheet.column_dimensions[openpyxl.utils.get_column_letter(start_col_dynamic + len(sorted_dynamic_barcode_names) + 3)].width = 50 # Değişiklik Geçmişi sütunu


    # Veri satırlarını yaz
    row_num = 2
    for record in records:
        # record tuple'ının içeriği:
        # 0: id, 1: tarih, 2: kategori, 3: alt_kategori, 4: mamul, 5: goruntu, 6: anakart, 7: ariza_aciklama, 8: gorsel_path,
        # 9: ek_barkodlar, 10: kaydeden_kullanici, 11: ariza_turu, 12: diger_ariza_aciklama, 13: last_changed_barcode_fields, 14: barcode_change_history

        current_kategori = record[2]
        current_alt_kategori = record[3]

        ayarlar = None
        if current_kategori in kategori_barkod_ayarlari:
            if current_alt_kategori and current_alt_kategori in kategori_barkod_ayarlari[current_kategori]:
                ayarlar = kategori_barkod_ayarlari[current_kategori][current_alt_kategori]
            elif 'default' in kategori_barkod_ayarlari[current_kategori]:
                ayarlar = kategori_barkod_ayarlari[current_kategori]['default']
        
        barcode_data_for_row = {}
        ek_barkodlar = json.loads(record[9]) if record[9] else {}

        if ayarlar:
            db_values = [record[4], record[5], record[6]] # mamul, goruntu, anakart
            for idx, field_info in enumerate(ayarlar):
                if idx < len(db_values):
                    barcode_data_for_row[field_info['name']] = db_values[idx]
                else:
                    barcode_data_for_row[field_info['name']] = ek_barkodlar.get(field_info["name"], '-')
        else:
            barcode_data_for_row["Mamul"] = record[4]
            barcode_data_for_row["Görüntü Aktarıcı"] = record[5]
            barcode_data_for_row["Anakart"] = record[6]
            for key, value in ek_barkodlar.items():
                if key not in barcode_data_for_row:
                    barcode_data_for_row[key] = value


        # Mevcut satır için hücre değerlerini hazırla
        cell_values = [
            record[0], # ID
            record[1], # Tarih
            record[2] or '-', # Kategori
            record[3] or '-' # Alt Kategori (Model)
        ]
        
        for header_name in sorted_dynamic_barcode_names:
            cell_values.append(barcode_data_for_row.get(header_name, '-'))
        
        # Arıza Türü: "Diğer" ise, diğer açıklamayı parantez içinde ekle
        ariza_turu_display = record[11] or '-'
        if record[11] == 'Diğer':
            ariza_turu_display += f" ({record[12] or '-'})"
        cell_values.append(ariza_turu_display)
        
        # Görsel sütunu için yer tutucu veya boş bırak, görseli ayrı olarak gömeceğiz
        cell_values.append("") 
        cell_values.append(record[10] or '-') # Kaydeden Kullanıcı
        
        # Değişiklik Geçmişi sütunu
        change_history_list = json.loads(record[14]) if record[14] else []
        history_text = []
        for entry in change_history_list:
            # Geçmiş girdisini okunabilir bir dizeye dönüştür
            history_text.append(f"{entry.get('field_name', 'Bilinmeyen Alan')}: {entry.get('old_value', '-')} -> {entry.get('new_value', '-')} ({entry.get('timestamp', '-')}) tarafından {entry.get('changed_by', '-')}")
        cell_values.append("\n".join(history_text) if history_text else "-")


        # Değerleri sayfaya yaz
        sheet.append(cell_values)

        # gorsel_path varsa görseli göm
        gorsel_path = record[8]
        if gorsel_path:
            full_image_path = os.path.join(app.root_path, 'static', 'uploads', gorsel_path)
            if os.path.exists(full_image_path):
                try:
                    img = Image.open(full_image_path)
                    
                    # Görseli belirli bir boyuta (örn. 100x100) yeniden boyutlandır
                    # en boy oranını koruyarak
                    max_size = (100, 100)
                    img.thumbnail(max_size, Image.Resampling.LANCZOS)

                    img_byte_arr = BytesIO()
                    img.save(img_byte_arr, format='PNG')
                    img_byte_arr.seek(0)

                    excel_img = ExcelImage(img_byte_arr)
                    
                    # Hücre boyutuna göre görseli konumlandır
                    image_col_index = excel_headers.index("Görsel") + 1
                    
                    cell_address = f"{openpyxl.utils.get_column_letter(image_col_index)}{row_num}"
                    
                    excel_img.anchor = cell_address
                    sheet.add_image(excel_img)

                    # Satır yüksekliğini görseli sığdırmak için ayarla
                    sheet.row_dimensions[row_num].height = max_size[1] * 0.75 + 5
                except Exception as e:
                    print(f"Görsel eklenirken hata ({full_image_path}): {e}")
                    sheet.cell(row=row_num, column=image_col_index, value="Görsel Yüklenemedi")
        
        row_num += 1

    # Çalışma kitabını bir BytesIO nesnesine kaydet
    excel_file_stream = BytesIO()
    workbook.save(excel_file_stream)
    excel_file_stream.seek(0)

    # Dosya indirme için yanıt oluştur
    response = make_response(excel_file_stream.getvalue())
    response.headers["Content-Disposition"] = "attachment; filename=barcode_records.xlsx"
    response.headers["Content-type"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return response

# ---------------------------------
# Yönetici Barkod Ayarları (Kategori/Alt Kategoriye Özel)
# ---------------------------------
@app.route('/admin_barkod_ayarlari', methods=['GET', 'POST'])
def admin_barkod_ayarlari():
    """Yönetici panelinde kategori/alt kategoriye özel barkod alanı ayarlarını yönetir."""
    if 'admin_user' not in session:
        return redirect(url_for('admin_login'))

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()

    if request.method == 'POST':
        kategori_adi = request.form['kategori_adi']
        alt_kategori_adi = request.form.get('alt_kategori_adi')
        
        # alt_kategori_adi boş gelirse, None olarak kaydet
        if alt_kategori_adi == '':
            alt_kategori_adi = None

        barcode_field_names = []
        i = 1
        while True:
            field_name = request.form.get(f'alan_{i}')
            if field_name:
                barcode_field_names.append({'id': i, 'name': field_name})
                i += 1
            else:
                break
        
        barcode_fields_json = json.dumps(barcode_field_names)

        try:
            c.execute("INSERT INTO kategori_barkod_ayarlari (kategori_adi, alt_kategori_adi, barkod_alanlari) VALUES (?, ?, ?) "
                      "ON CONFLICT(kategori_adi, alt_kategori_adi) DO UPDATE SET barkod_alanlari=?",
                      (kategori_adi, alt_kategori_adi, barcode_fields_json, barcode_fields_json))
            conn.commit()
            flash(f"'{kategori_adi}' kategorisi barkod ayarları güncellendi.", "success")
        except Exception as e:
            flash(f"Bir hata oluştu: {e}", "danger")
        finally:
            conn.close()
            return redirect(url_for('admin_barkod_ayarlari'))

    # GET isteği: Mevcut ayarları göster
    c.execute("SELECT kategori_adi, alt_kategori_adi, barkod_alanlari FROM kategori_barkod_ayarlari ORDER BY kategori_adi, alt_kategori_adi")
    settings = c.fetchall()
    conn.close()

    return render_template('admin_barcode_settings.html',
                           admin_user=session['admin_user'],
                           ayarlar=settings,
                           urun_kategorileri=URUN_KATEGORILERI)

# ---------------------------------
# Kategori/Alt Kategori Barkod Ayarını Sil
# ---------------------------------
@app.route('/admin_barkod_ayarlari/sil/<string:kategori_adi>/<alt_kategori_adi>')
def sil_barkod_ayari(kategori_adi, alt_kategori_adi):
    """Yönetici panelinden kategori/alt kategoriye özel bir barkod ayarını siler."""
    if 'admin_user' not in session:
        return redirect(url_for('admin_login'))

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()
    
    # alt_kategori_adi '_' dizesi olarak gelirse, None'a dönüştür
    # Bu, HTML'den gönderilen boş bir alt_kategori_adi'yi temsil eden yer tutucuyu yakalar.
    if alt_kategori_adi == '_':
        alt_kategori_adi_for_db = None
    else:
        alt_kategori_adi_for_db = alt_kategori_adi

    try:
        if alt_kategori_adi_for_db is not None:
            # Belirli bir alt kategoriye sahip ayarı sil
            c.execute("DELETE FROM kategori_barkod_ayarlari WHERE kategori_adi = ? AND alt_kategori_adi = ?", (kategori_adi, alt_kategori_adi_for_db))
            flash_message = f"'{kategori_adi} - {alt_kategori_adi_for_db}' barkod ayarları silindi."
        else:
            # alt_kategori_adi NULL olan genel ayarı sil
            c.execute("DELETE FROM kategori_barkod_ayarlari WHERE kategori_adi = ? AND alt_kategori_adi IS NULL", (kategori_adi,))
            flash_message = f"'{kategori_adi}' genel barkod ayarı silindi."

        conn.commit()
        # Silme başarılı olursa, etkilenen satır sayısını kontrol edebiliriz.
        if c.rowcount == 0:
            flash(f"Silinecek ayar bulunamadı: Kategori '{kategori_adi}', Model '{alt_kategori_adi_for_db if alt_kategori_adi_for_db else 'Genel'}'", "warning")
        else:
            flash(flash_message, "success")
    except Exception as e:
        flash(f"Bir hata oluştu: {e}", "danger")
    finally:
        conn.close()
    
    return redirect(url_for('admin_barkod_ayarlari'))

# ---------------------------------
# Bant Şefi Girişi (YENİ)
# ---------------------------------
@app.route('/band_sefi_login', methods=['GET', 'POST'])
def band_sefi_login():
    """Bant şefi girişini yönetir."""
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']

        conn = sqlite3.connect(DATABASE)
        c = conn.cursor()
        c.execute('SELECT * FROM band_sefi_users WHERE username = ?', (username,))
        band_sefi_user = c.fetchone()
        conn.close()

        if band_sefi_user and check_password_hash(band_sefi_user[2], password):
            session['band_sefi_user'] = band_sefi_user[1]
            session['band_sefi_assigned_category'] = band_sefi_user[4] # Kategori bilgisini kaydet
            flash('Bant Şefi girişi başarılı!', 'success')
            return redirect(url_for('band_sefi_dashboard'))
        else:
            flash('Geçersiz giriş bilgileri.', 'danger')

    return render_template('band_sefi_login.html')

# ---------------------------------
# Bant Şefi Kayıt (YENİ)
# ---------------------------------
@app.route('/band_sefi_register', methods=['GET', 'POST'])
def band_sefi_register():
    """Yeni bant şefi kaydını yönetir."""
    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM band_sefi_users")
    band_sefi_count = c.fetchone()[0]
    conn.close()

    if request.method == 'POST':
        username = request.form['username']
        email = request.form['email']
        password = generate_password_hash(request.form['password'])
        assigned_category = request.form.get('assigned_category')

        if band_sefi_count > 0: # Zaten bant şefleri varsa, anahtarı kontrol et
            secret_key = request.form.get('secret_key')
            if secret_key not in BAND_SEFI_REGISTRATION_KEYS:
                flash('Geçersiz kayıt anahtarı.', 'danger')
                return render_template('band_sefi_register.html', urun_kategorileri=URUN_KATEGORILERI, band_sefi_count=band_sefi_count)

        if not assigned_category:
            flash('Lütfen bir kategori seçin.', 'danger')
            return render_template('band_sefi_register.html', urun_kategorileri=URUN_KATEGORILERI, band_sefi_count=band_sefi_count)

        try:
            conn = sqlite3.connect(DATABASE)
            c = conn.cursor()
            c.execute('INSERT INTO band_sefi_users (username, password, email, assigned_category) VALUES (?, ?, ?, ?)',
                      (username, password, email, assigned_category))
            conn.commit()
            conn.close()
            flash('Bant Şefi hesabı başarıyla oluşturuldu. Şimdi giriş yapabilirsiniz.', 'success')
            return redirect(url_for('band_sefi_login'))
        except sqlite3.IntegrityError:
            flash('Kullanıcı adı veya e-posta zaten kullanımda.', 'danger')
        finally:
            conn.close()

    return render_template('band_sefi_register.html', urun_kategorileri=URUN_KATEGORILERI, band_sefi_count=band_sefi_count)

# ---------------------------------
# Bant Şefi Çıkış (YENİ)
# ---------------------------------
@app.route('/band_sefi_logout')
def band_sefi_logout():
    """Bant şefi oturumunu kapatır."""
    session.pop('band_sefi_user', None)
    session.pop('band_sefi_assigned_category', None)
    flash('Bant Şefi oturumu kapatıldı.', 'info')
    return redirect(url_for('band_sefi_login'))

# ---------------------------------
# Bant Şefi Paneli (YENİ)
# ---------------------------------
@app.route('/band_sefi_dashboard', methods=['GET', 'POST'])
def band_sefi_dashboard():
    """Bant şefi paneli sayfasını, barkod kayıtlarını ve filtrelemeyi görüntüler."""
    if 'band_sefi_user' not in session:
        return redirect(url_for('band_sefi_login'))

    band_sefi_assigned_category = session.get('band_sefi_assigned_category')

    # Kategori filtresi bant şefi için sabittir, çünkü yalnızca atandıkları kategorideki kayıtları görebilirler
    selected_kategori = band_sefi_assigned_category
    selected_alt_kategori = request.args.get('filter_alt_kategori') # Model filtrelemesi eklendi

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()

    if request.method == 'POST': # Yeni kayıt ekleme işlemi
        kategori = request.form.get('kategori')
        alt_kategori = request.form.get('alt_kategori')
        tarih = datetime.now().strftime('%d.%m.%Y %H:%M')
        kaydeden_kullanici = session.get('band_sefi_user', 'Bilinmiyor') # Kaydı yapan kullanıcıyı al

        ariza_turu = request.form.get('ariza_turu')
        diger_ariza_aciklama = request.form.get('diger_ariza_aciklama') if ariza_turu == 'Diğer' else None
        ariza_aciklama = None # Eski arıza açıklaması artık kullanılmıyor

        # Yetkilendirme kontrolü: Bant şefi yalnızca kendi kategorisindeki kayıtları ekleyebilir
        if kategori != band_sefi_assigned_category:
            flash(f"Yalnızca '{band_sefi_assigned_category}' kategorisine kayıt ekleyebilirsiniz.", 'danger')
            return redirect(url_for('band_sefi_dashboard'))

        mamul = '-'
        goruntu = '-'
        anakart = '-'
        ek_barkodlar_dict = {}

        # Bu kategori/model için barkod ayarlarını al
        barcode_settings_json_db = None
        if alt_kategori:
            c.execute("SELECT barkod_alanlari FROM kategori_barkod_ayarlari WHERE kategori_adi = ? AND alt_kategori_adi = ?", (kategori, alt_kategori))
            barcode_settings_json_db = c.fetchone()
        
        if not barcode_settings_json_db:
            c.execute("SELECT barkod_alanlari FROM kategori_barkod_ayarlari WHERE kategori_adi = ? AND alt_kategori_adi IS NULL", (kategori,))
            barcode_settings_json_db = c.fetchone()

        if barcode_settings_json_db:
            barcode_fields = json.loads(barcode_settings_json_db[0])
            for i, field_info in enumerate(barcode_fields):
                field_name_from_form = f'dynamic_barkod_{field_info["id"]}'
                field_value = request.form.get(field_name_from_form) or '-'
                if i == 0:
                    mamul = field_value
                elif i == 1:
                    goruntu = field_value
                elif i == 2:
                    anakart = field_value
                else:
                    ek_barkodlar_dict[field_info["name"]] = field_value
        else:
            # Özel ayar yoksa varsayılan form alanlarına geri dön
            mamul = request.form.get('dynamic_barkod_1') or '-'
            goruntu = request.form.get('dynamic_barkod_2') or '-'
            anakart = request.form.get('dynamic_barkod_3') or '-'
        
        ek_barkodlar_json = json.dumps(ek_barkodlar_dict)

        gorsel_path = None
        # Yeni bir görsel dosyası sağlanmışsa kontrol et (normal dosya yükleme)
        if 'gorsel' in request.files and request.files['gorsel'].filename != '':
            gorsel = request.files['gorsel']
            upload_folder = os.path.join(app.root_path, 'static', 'uploads')
            os.makedirs(upload_folder, exist_ok=True)
            gorsel_adi = f"{datetime.now().strftime('%Y%m%d%H%M%S')}_{secure_filename(gorsel.filename)}"
            gorsel.save(os.path.join(upload_folder, gorsel_adi))
            gorsel_path = gorsel_adi

        # Kameradan gelen base64 görselini işle
        elif request.form.get('gorsel_base64') and request.form.get('gorsel_base64') != '':
            try:
                gorsel_base64_data = request.form.get('gorsel_base64')
                header, encoded = gorsel_base64_data.split(',', 1)
                binary_data = base64.b64decode(encoded)
                
                upload_folder = os.path.join(app.root_path, 'static', 'uploads')
                os.makedirs(upload_folder, exist_ok=True)
                
                gorsel_adi = f"{datetime.now().strftime('%Y%m%d%H%M%S')}_camera.jpeg"
                file_path = os.path.join(upload_folder, gorsel_adi)
                
                with open(file_path, 'wb') as f:
                    f.write(binary_data)
                gorsel_path = gorsel_adi
            except Exception as e:
                flash(f"Kamera görseli kaydedilirken hata: {e}", "danger")
                print(f"Kamera görseli kaydedilirken hata: {e}")

        c.execute('''
            INSERT INTO barkodlar (tarih, mamul, goruntu, anakart, ariza_aciklama, gorsel_path, kategori, alt_kategori, ek_barkodlar, kaydeden_kullanici, ariza_turu, diger_ariza_aciklama, last_changed_barcode_fields, barcode_change_history)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (tarih, mamul, goruntu, anakart, ariza_aciklama, gorsel_path, kategori, alt_kategori, ek_barkodlar_json, kaydeden_kullanici, ariza_turu, diger_ariza_aciklama, json.dumps([]), json.dumps([])))
        conn.commit()
        flash("Kayıt başarıyla eklendi.", "success")
        return redirect(url_for('band_sefi_dashboard'))


    # GET isteği: Barkodları ve ayarları al
    query = '''
        SELECT id, tarih, mamul, goruntu, anakart, ariza_aciklama, gorsel_path, kategori, alt_kategori, ek_barkodlar, kaydeden_kullanici, ariza_turu, diger_ariza_aciklama, last_changed_barcode_fields, barcode_change_history
        FROM barkodlar
    '''
    params = []
    conditions = []

    # Kategori her zaman bant şefine atanan kategori olacaktır
    conditions.append('kategori = ?')
    params.append(selected_kategori)
    
    # Model filtrelemesi (alt_kategori)
    if selected_alt_kategori and selected_alt_kategori != 'Hepsi':
        conditions.append('alt_kategori = ?')
        params.append(selected_alt_kategori)

    if conditions:
        query += ' WHERE ' + ' AND '.join(conditions)

    query += ' ORDER BY id DESC' # Yeni kayıtlar en üstte görünür

    c.execute(query, tuple(params))
    barkodlar_db = c.fetchall()

    # Kategori/alt kategori (model) özel barkod ayarlarını al
    c.execute("SELECT kategori_adi, alt_kategori_adi, barkod_alanlari FROM kategori_barkod_ayarlari")
    kategori_barkod_ayarlari = {}
    for row in c.fetchall():
        kategori_adi = row[0]
        alt_kategori_adi = row[1]
        barcode_fields = json.loads(row[2])
        if kategori_adi not in kategori_barkod_ayarlari:
            kategori_barkod_ayarlari[kategori_adi] = {}
        kategori_barkod_ayarlari[kategori_adi][alt_kategori_adi if alt_kategori_adi else 'default'] = barcode_fields

    barkodlar_for_template = []
    dynamic_barcode_headers_set = set()
    default_barcode_names = ["Mamul", "Görüntü Aktarıcı", "Anakart"]

    # Tablo başlıklarını belirleme mantığı (yalnızca bant şefinin kategorisi için)
    current_filter_kategori = band_sefi_assigned_category
    current_filter_alt_kategori = selected_alt_kategori

    if current_filter_kategori in kategori_barkod_ayarlari:
        if current_filter_alt_kategori and current_filter_alt_kategori in kategori_barkod_ayarlari[current_filter_kategori]:
            for alan in kategori_barkod_ayarlari[current_filter_kategori][current_filter_alt_kategori]:
                dynamic_barcode_headers_set.add(alan['name'])
        else: # Model seçilmezse veya bulunamazsa, tüm modellerin arıza türlerini birleştir
            category_has_custom_fields = False
            for model_key, model_settings in kategori_barkod_ayarlari[current_filter_kategori].items():
                if model_settings:
                    category_has_custom_fields = True
                    for alan in model_settings:
                        dynamic_barcode_headers_set.add(alan['name'])
            if not category_has_custom_fields:
                if 'default' in kategori_barkod_ayarlari[current_filter_kategori] and kategori_barkod_ayarlari[current_filter_kategori]['default']:
                    for alan in kategori_barkod_ayarlari[current_filter_kategori]['default']:
                        dynamic_barcode_headers_set.add(alan['name'])
                else:
                    dynamic_barcode_headers_set.update(default_barcode_names)
    else:
        dynamic_barcode_headers_set.update(default_barcode_names)
    
    def custom_sort(name):
        if name == "Mamul": return 0
        if name == "Görüntü Aktarıcı": return 1
        if name == "Anakart": return 2
        return 3
    
    sorted_dynamic_barcode_names = sorted(list(dynamic_barcode_headers_set), key=custom_sort)

    for i, row in enumerate(barkodlar_db):
        current_kategori = row[7] # kategori
        current_alt_kategori = row[8] # alt_kategori

        ayarlar = None
        if current_kategori in kategori_barkod_ayarlari:
            if current_alt_kategori and current_alt_kategori in kategori_barkod_ayarlari[current_kategori]:
                ayarlar = kategori_barkod_ayarlari[current_kategori][current_alt_kategori]
            elif 'default' in kategori_barkod_ayarlari[current_kategori]:
                ayarlar = kategori_barkod_ayarlari[current_kategori]['default']
        
        barcode_data_for_row = {}
        ek_barkodlar = json.loads(row[9]) if row[9] else {}

        if ayarlar:
            db_values = [row[2], row[3], row[4]]
            for idx, field_info in enumerate(ayarlar):
                if idx < len(db_values):
                    field_value = db_values[idx]
                else:
                    field_value = ek_barkodlar.get(field_info["name"], '-')
                barcode_data_for_row[field_info['name']] = field_value
        else:
            barcode_data_for_row["Mamul"] = row[2]
            barcode_data_for_row["Görüntü Aktarıcı"] = row[3]
            barcode_data_for_row["Anakart"] = row[4]
            for key, value in ek_barkodlar.items():
                if key not in barcode_data_for_row:
                    barcode_data_for_row[key] = value

        for header_name in sorted_dynamic_barcode_names:
            if header_name not in barcode_data_for_row:
                barcode_data_for_row[header_name] = '-'

        current_barkod = {
            'id': row[0],
            'display_id': i + 1, # Kullanıcıya gösterilecek sıralı ID
            'tarih': row[1],
            'kategori': row[7],
            'alt_kategori': row[8],
            'ariza_aciklama': row[5],
            'gorsel_path': row[6],
            'kaydeden_kullanici': row[10], # Kaydeden kullanıcı verisini doğrudan al
            'ariza_turu': row[11],
            'diger_ariza_aciklama': row[12],
            'last_changed_barcode_fields': json.dumps(json.loads(row[13])) if row[13] else json.dumps([]),
            'barcode_change_history': json.dumps(json.loads(row[14])) if row[14] else json.dumps([]),
            'barcode_data': barcode_data_for_row
        }
        barkodlar_for_template.append(current_barkod)

    conn.close()

    table_headers = ["ID", "Tarih", "Kategori", "Model"]
    table_headers.extend(sorted_dynamic_barcode_names)
    table_headers.extend(["Arıza Türü", "Görsel", "Kaydeden Kullanıcı", "Değişiklik Geçmişi", "İşlem"]) # Kaydeden Kullanıcı eklendi

    ariza_turu_secenekleri_for_template = []
    if selected_kategori and selected_kategori in ARIZA_TURU_SECENEKLERI_DICT:
        category_ariza_settings = ARIZA_TURU_SECENEKLERI_DICT[selected_kategori]
        if isinstance(category_ariza_settings, dict):
            if selected_alt_kategori and selected_alt_kategori in category_ariza_settings:
                ariza_turu_secenekleri_for_template = category_ariza_settings[selected_alt_kategori]
            else:
                if not (selected_alt_kategori and selected_alt_kategori in category_ariza_settings and category_ariza_settings[selected_alt_kategori]):
                    ariza_turu_secenekleri_for_template = ['Diğer']
                else:
                    unique_ariza_types = set()
                    for model_ariza_list in category_ariza_settings.values():
                        unique_ariza_types.update(model_ariza_list)
                    ariza_turu_secenekleri_for_template = sorted(list(unique_ariza_types))
        else:
            ariza_turu_secenekleri_for_template = category_ariza_settings

    return render_template('band_sefi_dashboard.html',
                           band_sefi_user=session['band_sefi_user'],
                           band_sefi_assigned_category=band_sefi_assigned_category,
                           barkodlar=barkodlar_for_template,
                           urun_kategorileri=URUN_KATEGORILERI,
                           secilen_kategori=selected_kategori,
                           secilen_alt_kategori=selected_alt_kategori,
                           kategori_barkod_ayarlari=kategori_barkod_ayarlari,
                           ariza_turu_secenekleri=ariza_turu_secenekleri_for_template,
                           ARIZA_TURU_SECENEKLERI_DICT=ARIZA_TURU_SECENEKLERI_DICT,
                           table_headers=table_headers,
                           sorted_dynamic_barcode_names=sorted_dynamic_barcode_names)

# ---------------------------------
# Kontrol Paneli Sayfası (Kullanıcı Paneli) - DEĞİŞTİRİLDİ
# ---------------------------------
@app.route('/dashboard', methods=['GET', 'POST'])
def dashboard():
    """Kullanıcı kontrol paneli sayfasını, barkod kayıtlarını ve filtrelemeyi yönetir."""
    if 'user' not in session:
        return redirect(url_for('login'))

    user_assigned_category = session.get('user_assigned_category', 'Hepsi')

    # Kullanıcı panelinde filtreleme kaldırıldı
    selected_kategori = None
    selected_alt_kategori = None

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()

    if request.method == 'POST':
        kategori = request.form.get('kategori')
        alt_kategori = request.form.get('alt_kategori')
        tarih = datetime.now().strftime('%d.%m.%Y %H:%M')
        kaydeden_kullanici = session.get('user', 'Bilinmiyor') # Kaydı yapan kullanıcıyı al

        ariza_turu = request.form.get('ariza_turu') # Yeni arıza türü
        diger_ariza_aciklama = request.form.get('diger_ariza_aciklama') if ariza_turu == 'Diğer' else None
        ariza_aciklama = None # Eski arıza açıklaması artık kullanılmıyor, None olarak kaydedilecek

        # Yetkilendirme kontrolü: Kullanıcı yalnızca kendi kategorisindeki kayıtları ekleyebilir
        if user_assigned_category != 'Hepsi' and kategori != user_assigned_category:
            flash(f"Yalnızca '{user_assigned_category}' kategorisine kayıt ekleyebilirsiniz.", 'danger')
            return redirect(url_for('dashboard'))

        mamul = '-'
        goruntu = '-'
        anakart = '-'
        ek_barkodlar_dict = {}

        # Bu kategori/model için barkod ayarlarını al
        barcode_settings_json_db = None
        if alt_kategori:
            c.execute("SELECT barkod_alanlari FROM kategori_barkod_ayarlari WHERE kategori_adi = ? AND alt_kategori_adi = ?", (kategori, alt_kategori))
            barcode_settings_json_db = c.fetchone()
        
        if not barcode_settings_json_db:
            c.execute("SELECT barkod_alanlari FROM kategori_barkod_ayarlari WHERE kategori_adi = ? AND alt_kategori_adi IS NULL", (kategori,))
            barcode_settings_json_db = c.fetchone()

        if barcode_settings_json_db:
            barcode_fields = json.loads(barcode_settings_json_db[0])
            for i, field_info in enumerate(barcode_fields):
                field_name_from_form = f'dynamic_barkod_{field_info["id"]}'
                field_value = request.form.get(field_name_from_form) or '-'
                if i == 0:
                    mamul = field_value
                elif i == 1:
                    goruntu = field_value
                elif i == 2:
                    anakart = field_value
                else:
                    ek_barkodlar_dict[field_info["name"]] = field_value
        else:
            # Özel ayar yoksa varsayılan form alanlarına geri dön
            mamul = request.form.get('dynamic_barkod_1') or '-'
            goruntu = request.form.get('dynamic_barkod_2') or '-'
            anakart = request.form.get('dynamic_barkod_3') or '-'
        
        ek_barkodlar_json = json.dumps(ek_barkodlar_dict)

        # Yeni kayıtlar için (POST to /dashboard), ekle
        # Yeni kayıtlar için last_changed_barcode_fields ve barcode_change_history boş olarak eklenecek
        c.execute('''
            INSERT INTO barkodlar (tarih, mamul, goruntu, anakart, ariza_aciklama, gorsel_path, kategori, alt_kategori, ek_barkodlar, kaydeden_kullanici, ariza_turu, diger_ariza_aciklama, last_changed_barcode_fields, barcode_change_history)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (tarih, mamul, goruntu, anakart, ariza_aciklama, None, kategori, alt_kategori, ek_barkodlar_json, kaydeden_kullanici, ariza_turu, diger_ariza_aciklama, json.dumps([]), json.dumps([])))
        conn.commit()
        flash("Kayıt başarıyla eklendi.", "success")
        return redirect(url_for('dashboard'))
        

    # GET isteği: Barkodları ve ayarları al
    # barcode_change_history sütununu da getiriyoruz (index 14)
    query = '''
        SELECT id, tarih, mamul, goruntu, anakart, ariza_aciklama, gorsel_path, kategori, alt_kategori, ek_barkodlar, kaydeden_kullanici, ariza_turu, diger_ariza_aciklama, last_changed_barcode_fields, barcode_change_history
        FROM barkodlar
    '''
    params = []
    conditions = []

    # Kullanıcının atanan kategorisine göre filtrele
    if user_assigned_category != 'Hepsi':
        conditions.append('kategori = ?')
        params.append(user_assigned_category)
    # Kullanıcı panelinde filtreleme kaldırıldığı için 'selected_kategori' kontrolü kaldırıldı
    
    if conditions:
        query += ' WHERE ' + ' AND '.join(conditions)

    query += ' ORDER BY id ASC' # Kullanıcı panelinde ID'ler 1'den başlayarak sıralanmalı

    c.execute(query, tuple(params))
    barkodlar_db = c.fetchall()

    # Kategori/alt kategori (model) özel barkod ayarlarını al
    c.execute("SELECT kategori_adi, alt_kategori_adi, barkod_alanlari FROM kategori_barkod_ayarlari")
    kategori_barkod_ayarlari = {}
    for row in c.fetchall():
        kategori_adi = row[0]
        alt_kategori_adi = row[1]
        barcode_fields = json.loads(row[2])
        if kategori_adi not in kategori_barkod_ayarlari:
            kategori_barkod_ayarlari[kategori_adi] = {}
        kategori_barkod_ayarlari[kategori_adi][alt_kategori_adi if alt_kategori_adi else 'default'] = barcode_fields

    barkodlar_for_template = []
    
    # Tablo başlıklarını belirleme mantığı
    # Kullanıcının atanan kategorisi varsa, o kategoriye göre dinamik başlıkları al
    # Yoksa, tüm kategorilerden olası tüm dinamik başlıkları topla
    dynamic_barcode_headers_set = set()
    default_barcode_names = ["Mamul", "Görüntü Aktarıcı", "Anakart"]

    effective_kategori_for_headers = user_assigned_category if user_assigned_category != 'Hepsi' else None

    if effective_kategori_for_headers and effective_kategori_for_headers in kategori_barkod_ayarlari:
        # Belirli bir kategoriye atanmışsa, o kategorinin tüm modellerindeki dinamik alanları topla
        category_has_custom_fields = False
        for model_key, model_settings in kategori_barkod_ayarlari[effective_kategori_for_headers].items():
            if model_settings: # Model ayarları boş değilse
                category_has_custom_fields = True
                for alan in model_settings:
                    dynamic_barcode_headers_set.add(alan['name'])
        
        if not category_has_custom_fields:
            if 'default' in kategori_barkod_ayarlari[effective_kategori_for_headers] and kategori_barkod_ayarlari[effective_kategori_for_headers]['default']:
                for alan in kategori_barkod_ayarlari[effective_kategori_for_headers]['default']:
                    dynamic_barcode_headers_set.add(alan['name'])
            else:
                dynamic_barcode_headers_set.update(default_barcode_names)
    else: # Kullanıcı "Hepsi" kategorisine atanmışsa veya kategori bulunamazsa, tüm olası dinamik alanları topla
        dynamic_barcode_headers_set.update(default_barcode_names)
        for kategori_ayari in kategori_barkod_ayarlari.values():
            for alt_kategori_ayari_val in kategori_ayari.values():
                for alan in alt_kategori_ayari_val:
                    dynamic_barcode_headers_set.add(alan['name'])
    
    # Sıralı bir liste oluştur (Mamul, Görüntü, Anakart ilk önce)
    def custom_sort(name):
        if name == "Mamul": return 0
        if name == "Görüntü Aktarıcı": return 1
        if name == "Anakart": return 2
        return 3 # Diğerleri alfabetik olarak sıralanır
    
    sorted_dynamic_barcode_names = sorted(list(dynamic_barcode_headers_set), key=custom_sort)


    # Her kayıt için dinamik barkod alanlarını ayrıştır
    # Kullanıcı paneli için ID'leri yeniden sırala
    for i, row in enumerate(barkodlar_db):
        # row[0]: id, row[1]: tarih, row[2]: mamul, row[3]: goruntu, row[4]: anakart
        # row[5]: ariza_aciklama, row[6]: gorsel_path, row[7]: kategori, row[8]: alt_kategori, row[9]: ek_barkodlar
        # row[10]: kaydeden_kullanici, row[11]: ariza_turu, row[12]: diger_ariza_aciklama
        # row[13]: last_changed_barcode_fields, row[14]: barcode_change_history (Yeni)
        current_kategori = row[7] # kategori
        current_alt_kategori = row[8] # alt_kategori

        ayarlar = None
        if current_kategori in kategori_barkod_ayarlari:
            if current_alt_kategori and current_alt_kategori in kategori_barkod_ayarlari[current_kategori]:
                ayarlar = kategori_barkod_ayarlari[current_kategori][current_alt_kategori]
            elif 'default' in kategori_barkod_ayarlari[current_kategori]:
                ayarlar = kategori_barkod_ayarlari[current_kategori]['default']
        
        barcode_data_for_row = {}
        ek_barkodlar = json.loads(row[9]) if row[9] else {} # ek_barkodlar

        if ayarlar:
            # Ayarlar varsa, her alanı ayarlardaki isme göre doldur
            # Veritabanı sütunları (mamul, goruntu, anakart) ayarlardaki ilk 3 öğeyle eşleşmeli
            # ve diğer dinamik alanlar için ek_barkodlar JSON kullanılmalı.
            db_values = [row[2], row[3], row[4]] # mamul, goruntu, anakart
            
            for idx, field_info in enumerate(ayarlar):
                if idx < len(db_values):
                    field_value = db_values[idx]
                else:
                    # Diğer dinamik alanlar ek_barkodlar JSON'dan alınır
                    field_value = ek_barkodlar.get(field_info["name"], '-')
                barcode_data_for_row[field_info['name']] = field_value
        else:
            # Özel ayar yoksa, mevcut Mamul, Görüntü, Anakart değerlerini kullan
            barcode_data_for_row["Mamul"] = row[2]
            barcode_data_for_row["Görüntü Aktarıcı"] = row[3]
            barcode_data_for_row["Anakart"] = row[4]
            # Ek barkodlar varsa, onları da ekle
            for key, value in ek_barkodlar.items():
                if key not in barcode_data_for_row:
                    barcode_data_for_row[key] = value

        # Tüm sıralı dinamik başlıkların barcode_data_for_row'da mevcut olduğundan emin ol, boş olsa bile
        for header_name in sorted_dynamic_barcode_names:
            if header_name not in barcode_data_for_row:
                barcode_data_for_row[header_name] = '-'


        current_barkod = {
            'id': row[0], # Gerçek veritabanı ID'si
            'display_id': i + 1, # Kullanıcıya gösterilecek sıralı ID
            'tarih': row[1],
            'kategori': row[7],
            'alt_kategori': row[8],
            'ariza_aciklama': row[5], # ariza_aciklama hala burada, ancak tabloda gösterilmiyor
            'gorsel_path': row[6],
            'ariza_turu': row[11],
            'diger_ariza_aciklama': row[12],
            'last_changed_barcode_fields': json.dumps(json.loads(row[13])) if row[13] else json.dumps([]), # last_changed_barcode_fields
            'barcode_change_history': json.dumps(json.loads(row[14])) if row[14] else json.dumps([]), # Yeni: Değişiklik Geçmişi
            'barcode_data': barcode_data_for_row
        }
        barkodlar_for_template.append(current_barkod)


    conn.close()

    # Tablo başlıklarını oluştur
    # Kullanıcı panelinde "Kaydeden Kullanıcı" sütunu kaldırıldı.
    # Dinamik barkod başlıkları buraya eklenecek.
    table_headers = ["ID", "Tarih", "Kategori", "Model"]
    table_headers.extend(sorted_dynamic_barcode_names) # Tüm dinamik barkod başlıklarını ekle
    table_headers.extend(["Arıza Türü", "Görsel", "Değişiklik Geçmişi", "İşlem"]) # "Değişiklik Geçmişi" yerine "Değişen Barkodlar"

    # Arıza türü seçeneklerini filtrele
    # Kategori ve modele göre arıza türlerini seç
    ariza_turu_secenekleri_for_template = []
    current_filter_kategori_for_ariza = user_assigned_category if user_assigned_category != 'Hepsi' else None
    
    if current_filter_kategori_for_ariza and current_filter_kategori_for_ariza in ARIZA_TURU_SECENEKLERI_DICT:
        category_ariza_settings = ARIZA_TURU_SECENEKLERI_DICT[current_filter_kategori_for_ariza]
        if isinstance(category_ariza_settings, dict): # Modele özel arıza türleri varsa (Scooter gibi)
            # Kullanıcı paneli için model filtresi kaldırıldığı için, ilgili kategorinin tüm modellerinin arıza türlerini birleştir
            unique_ariza_types = set()
            for model_ariza_list in category_ariza_settings.values():
                unique_ariza_types.update(model_ariza_list)
            # Eğer hiç arıza türü yoksa, sadece "Diğer" ekle
            if not unique_ariza_types:
                unique_ariza_types.add('Diğer')
            ariza_turu_secenekleri_for_template = sorted(list(unique_ariza_types))

        else: # Kategoriye özel genel arıza türleri varsa (TV gibi)
            ariza_turu_secenekleri_for_template = category_ariza_settings
    
    # Kullanıcı "Hepsi" kategorisine atanmışsa ve kategori filtresi uygulanmamışsa, varsayılan olarak TV arıza türlerini göster
    if user_assigned_category == 'Hepsi' and not current_filter_kategori_for_ariza:
        ariza_turu_secenekleri_for_template = ARIZA_TURU_SECENEKLERI_DICT.get('TV', [])


    return render_template('dashboard.html',
                           user=session['user'],
                           barkodlar=barkodlar_for_template,
                           urun_kategorileri=URUN_KATEGORILERI,
                           secilen_kategori=selected_kategori, # None olacak
                           secilen_alt_kategori=selected_alt_kategori, # None olacak
                           kategori_barkod_ayarlari=kategori_barkod_ayarlari, # Tüm barkod ayarlarını gönder
                           ariza_turu_secenekleri=ariza_turu_secenekleri_for_template, # Filtrelenmiş liste
                           ARIZA_TURU_SECENEKLERI_DICT=ARIZA_TURU_SECENEKLERI_DICT, # JS için tüm sözlüğü gönder
                           user_assigned_category=user_assigned_category, # Kullanıcının atanan kategorisini gönder
                           table_headers=table_headers,
                           sorted_dynamic_barcode_names=sorted_dynamic_barcode_names) # Yeni: HTML'e gönder

# ---------------------------------
# Arıza Açıklaması ve Görsel Ekle/Güncelle (Kayıt Güncelleme)
# ---------------------------------
@app.route('/ekle/<int:kayit_id>', methods=['GET', 'POST'])
def guncelle_kayit(kayit_id):
    """Mevcut bir barkod kaydının arıza açıklamasını ve görselini günceller."""
    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()

    # Yetkilendirme kontrolü: Kullanıcı yalnızca kendi kategorisindeki kayıtları güncelleyebilir
    c.execute("SELECT kategori, alt_kategori FROM barkodlar WHERE id = ?", (kayit_id,)) # alt_kategori de getirildi
    record_category_data = c.fetchone()
    
    if not record_category_data:
        flash('Kayıt bulunamadı.', 'danger')
        conn.close()
        # Kullanıcının geldiği yere göre yönlendir
        if 'admin_user' in session:
            return redirect(url_for('admin_all_barkods'))
        elif 'band_sefi_user' in session: # YENİ: Bant Şefi yönlendirmesi
            return redirect(url_for('band_sefi_dashboard'))
        else:
            return redirect(url_for('dashboard'))

    record_category = record_category_data[0]
    user_assigned_category = session.get('user_assigned_category', 'Hepsi')
    band_sefi_assigned_category = session.get('band_sefi_assigned_category') # YENİ: Bant Şefi kategorisi

    # Kullanıcı yetkilendirme kontrolü
    if 'user' in session and user_assigned_category != 'Hepsi' and user_assigned_category != record_category:
        flash(f"Bu kaydı düzenlemeye yetkiniz yok. Yalnızca '{user_assigned_category}' kategorisindeki kayıtları yönetebilirsiniz.", 'danger')
        conn.close()
        return redirect(url_for('dashboard'))
    
    # Bant Şefi yetkilendirme kontrolü (YENİ)
    if 'band_sefi_user' in session and band_sefi_assigned_category != record_category:
        flash(f"Bu kaydı düzenlemeye yetkiniz yok. Yalnızca '{band_sefi_assigned_category}' kategorisindeki kayıtları yönetebilirsiniz.", 'danger')
        conn.close()
        return redirect(url_for('band_sefi_dashboard'))

    # Yöneticiler için ek bir kontrol gerekmez, admin_user oturumu varsa tam yetkilidirler.

    if request.method == 'POST':
        # Eski arıza açıklaması artık formdan gelmiyor, None olarak ayarla
        ariza_aciklama = None 
        gorsel_base64_data = request.form.get('gorsel_base64')
        ariza_turu = request.form.get('ariza_turu')
        diger_ariza_aciklama = request.form.get('diger_ariza_aciklama') if ariza_turu == 'Diğer' else None
        
        # Mevcut kayıt verilerini getir
        # barcode_change_history sütununu da getiriyoruz (index 14)
        c.execute("SELECT mamul, goruntu, anakart, ek_barkodlar, kategori, alt_kategori, barcode_change_history FROM barkodlar WHERE id=?", (kayit_id,))
        record_data_from_db = c.fetchone()
        
        if not record_data_from_db:
            flash('Kayıt bulunamadı.', 'danger')
            conn.close()
            # Kullanıcının geldiği yere göre yönlendir
            if 'admin_user' in session:
                return redirect(url_for('admin_all_barkods'))
            elif 'band_sefi_user' in session: # YENİ: Bant Şefi yönlendirmesi
                return redirect(url_for('band_sefi_dashboard'))
            else:
                return redirect(url_for('dashboard'))

        mamul_old, goruntu_old, anakart_old, ek_barkodlar_old_json, kategori_val_from_db, alt_kategori_val_from_db, barcode_change_history_json = record_data_from_db
        ek_barkodlar_old_dict = json.loads(ek_barkodlar_old_json) if ek_barkodlar_old_json else {}
        barcode_change_history = json.loads(barcode_change_history_json) if barcode_change_history_json else []

        mamul = mamul_old # Varsayılan olarak eski değeri ata
        goruntu = goruntu_old
        anakart = anakart_old
        ek_barkodlar_dict = ek_barkodlar_old_dict.copy() # Mevcut ek barkodları kopyala

        current_user = session.get('user') or session.get('admin_user') or session.get('band_sefi_user', 'Bilinmiyor') # YENİ: Bant Şefi kullanıcısını da kontrol et
        change_timestamp = datetime.now().strftime('%d.%m.%Y %H:%M:%S')

        # Bu kategori/model için barkod ayarlarını al
        barcode_settings_json_db = None
        if alt_kategori_val_from_db:
            c.execute("SELECT barkod_alanlari FROM kategori_barkod_ayarlari WHERE kategori_adi = ? AND alt_kategori_adi = ?", (kategori_val_from_db, alt_kategori_val_from_db))
            barcode_settings_json_db = c.fetchone()
        
        if not barcode_settings_json_db:
            c.execute("SELECT barkod_alanlari FROM kategori_barkod_ayarlari WHERE kategori_adi = ? AND alt_kategori_adi IS NULL", (kategori_val_from_db,))
            barcode_settings_json_db = c.fetchone()

        if barcode_settings_json_db:
            barcode_fields = json.loads(barcode_settings_json_db[0])
            for i, field_info in enumerate(barcode_fields):
                field_name_from_form = f'dynamic_barkod_{field_info["id"]}'
                field_value = request.form.get(field_name_from_form) # Formdan gelen değer

                # Mevcut değeri belirle (mamul, goruntu, anakart veya ek_barkodlar_old_dict'ten)
                old_value = None
                if i == 0: old_value = mamul_old
                elif i == 1: old_value = goruntu_old
                elif i == 2: old_value = anakart_old
                else: old_value = ek_barkodlar_old_dict.get(field_info["name"], '')

                # None değerleri boş dizeler olarak ele al (daha kolay karşılaştırma için)
                old_value_str = str(old_value or '').strip()
                field_value_str = str(field_value or '').strip()

                if old_value_str != field_value_str: # Eski değerden farklıysa
                    change_entry = {
                        "field_name": field_info["name"],
                        "old_value": old_value_str,
                        "new_value": field_value_str,
                        "timestamp": change_timestamp,
                        "changed_by": current_user
                    }
                    barcode_change_history.append(change_entry)
                
                # Yeni değeri ilgili değişkene ata
                if i == 0: mamul = field_value_str
                elif i == 1: goruntu = field_value_str
                elif i == 2: anakart = field_value_str
                else: ek_barkodlar_dict[field_info["name"]] = field_value_str
        else: # Kategori ayarları bulunamazsa, yalnızca Mamul, Görüntü, Anakart ve ek_barkodları kontrol et
            new_mamul = (request.form.get('dynamic_barkod_1') or '').strip()
            new_goruntu = (request.form.get('dynamic_barkod_2') or '').strip()
            new_anakart = (request.form.get('dynamic_barkod_3') or '').strip()

            if (mamul_old or '').strip() != new_mamul:
                change_entry = {
                    "field_name": "Mamul Barkod",
                    "old_value": (mamul_old or '').strip(),
                    "new_value": new_mamul,
                    "timestamp": change_timestamp,
                    "changed_by": current_user
                }
                barcode_change_history.append(change_entry)
            
            if (goruntu_old or '').strip() != new_goruntu:
                change_entry = {
                    "field_name": "Görüntü Aktarıcı Barkod",
                    "old_value": (goruntu_old or '').strip(),
                    "new_value": new_goruntu,
                    "timestamp": change_timestamp,
                    "changed_by": current_user
                }
                barcode_change_history.append(change_entry)

            if (anakart_old or '').strip() != new_anakart:
                change_entry = {
                    "field_name": "Anakart Barkod",
                    "old_value": (anakart_old or '').strip(),
                    "new_value": new_anakart,
                    "timestamp": change_timestamp,
                    "changed_by": current_user
                }
                barcode_change_history.append(change_entry)
            
            mamul = new_mamul
            goruntu = new_goruntu
            anakart = new_anakart

            for key, old_value in ek_barkodlar_old_dict.items():
                pass # Ek barkodlar için detaylı geçmiş şu anda atlanıyor.

        ek_barkodlar_json = json.dumps(ek_barkodlar_dict)
        barcode_change_history_json_to_save = json.dumps(barcode_change_history)

        gorsel_path = None

        # Yeni bir görsel dosyası sağlanmışsa kontrol et (normal dosya yükleme)
        if 'gorsel' in request.files and request.files['gorsel'].filename != '':
            gorsel = request.files['gorsel']
            upload_folder = os.path.join(app.root_path, 'static', 'uploads')
            os.makedirs(upload_folder, exist_ok=True)
            gorsel_adi = f"{datetime.now().strftime('%Y%m%d%H%M%S')}_{secure_filename(gorsel.filename)}"
            gorsel.save(os.path.join(upload_folder, gorsel_adi))
            gorsel_path = gorsel_adi

        # Kameradan gelen base64 görselini işle
        elif gorsel_base64_data and gorsel_base64_data != '':
            try:
                # "data:image/jpeg;base64," önekini kaldır
                header, encoded = gorsel_base64_data.split(',', 1)
                binary_data = base64.b64decode(encoded)
                
                upload_folder = os.path.join(app.root_path, 'static', 'uploads')
                os.makedirs(upload_folder, exist_ok=True)
                
                gorsel_adi = f"{datetime.now().strftime('%Y%m%d%H%M%S')}_camera.jpeg"
                file_path = os.path.join(upload_folder, gorsel_adi)
                
                with open(file_path, 'wb') as f:
                    f.write(binary_data)
                gorsel_path = gorsel_adi
            except Exception as e:
                flash(f"Kamera görseli kaydedilirken hata: {e}", "danger")
                print(f"Kamera görseli kaydedilirken hata: {e}")
        
        # Yeni bir görsel (dosya veya base64) yüklenmediyse, mevcut olanı koru
        if not gorsel_path:
            c.execute("SELECT gorsel_path FROM barkodlar WHERE id=?", (kayit_id,))
            existing_gorsel_data = c.fetchone()
            if existing_gorsel_data:
                gorsel_path = existing_gorsel_data[0]

        # Kaydı veritabanında güncelle
        c.execute("UPDATE barkodlar SET ariza_aciklama=?, gorsel_path=?, mamul=?, goruntu=?, anakart=?, ek_barkodlar=?, ariza_turu=?, diger_ariza_aciklama=?, barcode_change_history=? WHERE id=?",
                  (ariza_aciklama, gorsel_path, mamul, goruntu, anakart, ek_barkodlar_json, ariza_turu, diger_ariza_aciklama, barcode_change_history_json_to_save, kayit_id))
        conn.commit()
        flash('Kayıt güncellendi.', 'success')
        
        print(f"Güncelleme sonrası oturum: {session.get('user') or session.get('admin_user') or session.get('band_sefi_user')}")

        # Kullanıcının geldiği yere göre yönlendir
        if 'admin_user' in session:
            return redirect(url_for('admin_all_barkods'))
        elif 'band_sefi_user' in session: # YENİ: Bant Şefi yönlendirmesi
            return redirect(url_for('band_sefi_dashboard'))
        else:
            return redirect(url_for('dashboard'))

    # GET işlemi: Formu doldurmak için kayıt verilerini al
    c.execute("SELECT mamul, goruntu, anakart, ariza_aciklama, gorsel_path, kategori, alt_kategori, ek_barkodlar, ariza_turu, diger_ariza_aciklama, last_changed_barcode_fields, barcode_change_history FROM barkodlar WHERE id=?", (kayit_id,))
    veri = c.fetchone()
    conn.close()

    if veri:
        mamul_val, goruntu_val, anakart_val, aciklama_val, gorsel_path_val, kategori_val, alt_kategori_val, ek_barkodlar_json_val, ariza_turu_val, diger_ariza_aciklama_val, last_changed_barcode_fields_val, barcode_change_history_val = veri

        conn = sqlite3.connect(DATABASE)
        c = conn.cursor()
        c.execute("SELECT kategori_adi, alt_kategori_adi, barkod_alanlari FROM kategori_barkod_ayarlari")
        kategori_barkod_ayarlari = {}
        for row in c.fetchall():
            kategori_adi = row[0]
            alt_kategori_adi = row[1]
            barcode_fields = json.loads(row[2])
            if kategori_adi not in kategori_barkod_ayarlari:
                kategori_barkod_ayarlari[kategori_adi] = {}
            kategori_barkod_ayarlari[kategori_adi][alt_kategori_adi if alt_kategori_adi else 'default'] = barcode_fields
        conn.close()

        settings = None
        if kategori_val in kategori_barkod_ayarlari:
            if alt_kategori_val and alt_kategori_val in kategori_barkod_ayarlari[kategori_val]:
                settings = kategori_barkod_ayarlari[kategori_val][alt_kategori_val]
            elif 'default' in kategori_barkod_ayarlari[kategori_val]:
                settings = kategori_barkod_ayarlari[kategori_val]['default']

        dynamic_barcode_fields = []
        if settings:
            ek_barkodlar_dict = json.loads(ek_barkodlar_json_val) if ek_barkodlar_json_val else {}
            db_values = [mamul_val, goruntu_val, anakart_val] # mamul, goruntu, anakart
            for i, field_info in enumerate(settings):
                field_value = ''
                if i < len(db_values):
                    field_value = db_values[i]
                else:
                    field_value = ek_barkodlar_dict.get(field_info['name'], '')
                
                dynamic_barcode_fields.append({
                    'id': field_info['id'],
                    'name': field_info['name'],
                    'value': field_value
                })
        else:
            # Ayar yoksa, mevcut Mamul, Görüntü, Anakart değerlerini kullan
            dynamic_barcode_fields.append({'id': 1, 'name': 'Mamul Barkod', 'value': mamul_val})
            dynamic_barcode_fields.append({'id': 2, 'name': 'Görüntü Aktarıcı Barkod', 'value': goruntu_val})
            dynamic_barcode_fields.append({'id': 3, 'name': 'Anakart Barkod', 'value': anakart_val})
            # Ek barkodlar varsa, onları da ekle
            ek_barkodlar_dict = json.loads(ek_barkodlar_json_val) if ek_barkodlar_json_val else {}
            for key, value in ek_barkodlar_dict.items():
                # Yalnızca isme göre ekle, dinamik ID olmadan
                dynamic_barcode_fields.append({'id': len(dynamic_barcode_fields) + 1, 'name': key, 'value': value})

        # Kategori ve modele göre arıza türü seçeneklerini belirle
        ariza_turu_secenekleri_for_template = []
        if kategori_val in ARIZA_TURU_SECENEKLERI_DICT:
            category_ariza_settings = ARIZA_TURU_SECENEKLERI_DICT[kategori_val]
            if isinstance(category_ariza_settings, dict): # Modele özel arıza türleri varsa (Scooter gibi)
                if alt_kategori_val and alt_kategori_val in category_ariza_settings:
                    ariza_turu_secenekleri_for_template = category_ariza_settings[alt_kategori_val]
                else: # Model seçilmezse veya bulunamazsa, tüm modellerin arıza türlerini birleştir
                    if not (alt_kategori_val and alt_kategori_val in category_ariza_settings and category_ariza_settings[alt_kategori_val]):
                        ariza_turu_secenekleri_for_template = ['Diğer']
                    else:
                        unique_ariza_types = set()
                        for model_ariza_list in category_ariza_settings.values():
                            unique_ariza_types.update(model_ariza_list)
                        ariza_turu_secenekleri_for_template = sorted(list(unique_ariza_types))
            else: # Kategoriye özel genel arıza türleri varsa (TV gibi)
                ariza_turu_secenekleri_for_template = category_ariza_settings


        return render_template('ekle.html', 
                               kayit_id=kayit_id, 
                               aciklama=aciklama_val, 
                               gorsel=gorsel_path_val,
                               dynamic_barcode_fields=dynamic_barcode_fields,
                               ariza_turu_secenekleri=ariza_turu_secenekleri_for_template,
                               secilen_ariza_turu=ariza_turu_val,
                               diger_ariza_aciklama=diger_ariza_aciklama_val,
                               kategori=kategori_val,
                               alt_kategori=alt_kategori_val, 
                               ARIZA_TURU_SECENEKLERI_DICT=ARIZA_TURU_SECENEKLERI_DICT,
                               URUN_KATEGORILERI=URUN_KATEGORILERI,
                               last_changed_barcode_fields=json.dumps(json.loads(last_changed_barcode_fields_val)) if last_changed_barcode_fields_val else json.dumps([]),
                               barcode_change_history=json.dumps(json.loads(barcode_change_history_val)) if barcode_change_history_val else json.dumps([])
                               )
    else:
        flash('Kayıt bulunamadı.', 'danger')
        if 'admin_user' in session:
            return redirect(url_for('admin_all_barkods'))
        elif 'band_sefi_user' in session: # YENİ: Bant Şefi yönlendirmesi
            return redirect(url_for('band_sefi_dashboard'))
        else:
            return redirect(url_for('dashboard'))


# ---------------------------------
# Kayıt Sil - DEĞİŞTİRİLDİ (Yönetici veya Bant Şefi silebilir)
# ---------------------------------
@app.route('/sil/<int:kayit_id>')
def sil_kayit(kayit_id):
    """Bir barkod kaydını siler ve kimlikleri yeniden sıralar. Yalnızca Yönetici veya Bant Şefi silebilir."""
    if 'admin_user' not in session and 'band_sefi_user' not in session: # YENİ: Bant Şefi de silme iznine sahip
        flash('Bu işlemi yapmaya yetkiniz yok.', 'danger')
        return redirect(url_for('login')) # Veya admin_login/band_sefi_login

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()

    # Yetkilendirme kontrolü: Kaydın kategorisini al
    c.execute("SELECT kategori FROM barkodlar WHERE id = ?", (kayit_id,))
    record_category_data = c.fetchone()
    
    if not record_category_data:
        flash('Kayıt bulunamadı.', 'danger')
        conn.close()
        referrer = request.referrer
        if referrer and 'admin_all_barkods' in referrer:
            return redirect(url_for('admin_all_barkods'))
        elif referrer and 'band_sefi_dashboard' in referrer: # YENİ: Bant Şefi yönlendirmesi
            return redirect(url_for('band_sefi_dashboard'))
        else:
            return redirect(url_for('dashboard'))

    record_category = record_category_data[0]
    
    # Bant Şefi kategori yetkilendirme kontrolü (Yönetici için gerekmez)
    if 'band_sefi_user' in session:
        band_sefi_assigned_category = session.get('band_sefi_assigned_category')
        if band_sefi_assigned_category != record_category:
            flash(f"Bu kaydı silmeye yetkiniz yok. Yalnızca '{band_sefi_assigned_category}' kategorisindeki kayıtları silebilirsiniz.", 'danger')
            conn.close()
            return redirect(url_for('band_sefi_dashboard'))


    # Silinecek kaydın görsel yolunu al (varsa)
    c.execute("SELECT gorsel_path FROM barkodlar WHERE id = ?", (kayit_id,))
    gorsel_path_to_delete = c.fetchone()
    
    # Kaydı sil
    c.execute('DELETE FROM barkodlar WHERE id = ?', (kayit_id,))
    conn.commit()

    # Görsel varsa, fiziksel dosyayı da sil
    if gorsel_path_to_delete and gorsel_path_to_delete[0]:
        file_path = os.path.join(app.root_path, 'static', 'uploads', gorsel_path_to_delete[0])
        if os.path.exists(file_path):
            os.remove(file_path)
            print(f"Görsel silindi: {file_path}")
        else:
            print(f"Görsel bulunamadı: {file_path}")

    # Kimlikleri yeniden sıralama:
    # Yeni ID sırasıyla geçici bir tablo oluştur
    c.execute('''
        CREATE TEMPORARY TABLE barkodlar_temp AS
        SELECT tarih, mamul, goruntu, anakart, ariza_aciklama, gorsel_path, kategori, alt_kategori, ek_barkodlar, kaydeden_kullanici, ariza_turu, diger_ariza_aciklama, last_changed_barcode_fields, barcode_change_history
        FROM barkodlar ORDER BY id ASC
    ''')
    c.execute('DROP TABLE barkodlar')
    c.execute('''
        CREATE TABLE barkodlar (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tarih TEXT,
            mamul TEXT,
            goruntu TEXT,
            anakart TEXT,
            ariza_aciklama TEXT,
            gorsel_path TEXT,
            kategori TEXT,
            alt_kategori TEXT,
            ek_barkodlar TEXT,
            kaydeden_kullanici TEXT DEFAULT 'Bilinmiyor',
            ariza_turu TEXT,
            diger_ariza_aciklama TEXT,
            last_changed_barcode_fields TEXT DEFAULT '[]',
            barcode_change_history TEXT DEFAULT '[]'
        )
    ''')
    c.execute('''
        INSERT INTO barkodlar (tarih, mamul, goruntu, anakart, ariza_aciklama, gorsel_path, kategori, alt_kategori, ek_barkodlar, kaydeden_kullanici, ariza_turu, diger_ariza_aciklama, last_changed_barcode_fields, barcode_change_history)
        SELECT tarih, mamul, goruntu, anakart, ariza_aciklama, gorsel_path, kategori, alt_kategori, ek_barkodlar, kaydeden_kullanici, ariza_turu, diger_ariza_aciklama, last_changed_barcode_fields, barcode_change_history
        FROM barkodlar_temp
    ''')
    c.execute('DROP TABLE barkodlar_temp')

    conn.commit()
    conn.close()

    flash('Kayıt silindi ve ID sırası güncellendi.', 'success')
    
    # Silme isteğinin geldiği yere göre yönlendir
    referrer = request.referrer
    if referrer and 'admin_all_barkods' in referrer:
        return redirect(url_for('admin_all_barkods'))
    elif referrer and 'band_sefi_dashboard' in referrer: # YENİ: Bant Şefi yönlendirmesi
        return redirect(url_for('band_sefi_dashboard'))
    else:
        return redirect(url_for('dashboard'))

# ---------------------------------
# Yönetici - Bant Şeflerini Listele (YENİ)
# ---------------------------------
@app.route('/admin_band_sefi_list')
def admin_band_sefi_list():
    """Yönetici panelindeki tüm bant şefi kullanıcılarını listeler."""
    if 'admin_user' not in session:
        return redirect(url_for('admin_login'))

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()
    c.execute("SELECT id, username, email, assigned_category FROM band_sefi_users ORDER BY id ASC")
    band_sefi_users = c.fetchall()
    conn.close()
    return render_template('admin_band_sefi_list.html', band_sefi_users=band_sefi_users, admin_user=session['admin_user'], urun_kategorileri=URUN_KATEGORILERI)

# ---------------------------------
# Yönetici - Bant Şefi Düzenle (YENİ)
# ---------------------------------
@app.route('/admin_edit_band_sefi/<int:band_sefi_id>', methods=['GET', 'POST'])
def admin_edit_band_sefi(band_sefi_id):
    """Yöneticinin bant şefi detaylarını düzenlemesine izin verir."""
    if 'admin_user' not in session:
        return redirect(url_for('admin_login'))

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()

    if request.method == 'POST':
        username = request.form['username']
        email = request.form['email']
        password = request.form.get('password')
        assigned_category = request.form.get('assigned_category')

        try:
            if password:
                hashed_password = generate_password_hash(password)
                c.execute('UPDATE band_sefi_users SET username=?, email=?, password=?, assigned_category=? WHERE id=?',
                          (username, email, hashed_password, assigned_category, band_sefi_id))
            else:
                c.execute('UPDATE band_sefi_users SET username=?, email=?, assigned_category=? WHERE id=?',
                          (username, email, assigned_category, band_sefi_id))
            conn.commit()
            flash('Bant Şefi bilgileri başarıyla güncellendi.', 'success')
            return redirect(url_for('admin_band_sefi_list'))
        except sqlite3.IntegrityError:
            flash('Kullanıcı adı veya e-posta zaten kullanımda.', 'danger')
        except Exception as e:
            flash(f'Bant Şefi güncellenirken bir hata oluştu: {e}', 'danger')
        finally:
            conn.close()
    
    # GET isteği
    c.execute('SELECT id, username, email, assigned_category FROM band_sefi_users WHERE id = ?', (band_sefi_id,))
    band_sefi_user = c.fetchone()
    conn.close()

    if not band_sefi_user:
        flash('Bant Şefi bulunamadı.', 'danger')
        return redirect(url_for('admin_band_sefi_list'))
    
    return render_template('admin_edit_band_sefi.html', band_sefi_user=band_sefi_user, admin_user=session['admin_user'], urun_kategorileri=URUN_KATEGORILERI)

# ---------------------------------
# Yönetici - Bant Şefi Sil (YENİ)
# ---------------------------------
@app.route('/admin_delete_band_sefi/<int:band_sefi_id>')
def admin_delete_band_sefi(band_sefi_id):
    """Yöneticinin bir bant şefi kullanıcısını silmesine ve kimliklerini yeniden sıralamasına izin verir."""
    if 'admin_user' not in session:
        return redirect(url_for('admin_login'))

    conn = sqlite3.connect(DATABASE)
    c = conn.cursor()
    try:
        # Bant Şefini sil
        c.execute('DELETE FROM band_sefi_users WHERE id = ?', (band_sefi_id,))
        conn.commit()

        # Kimlikleri yeniden sırala
        c.execute('''
            CREATE TEMPORARY TABLE band_sefi_users_temp AS
            SELECT username, password, email, assigned_category
            FROM band_sefi_users ORDER BY id ASC
        ''')
        c.execute('DROP TABLE band_sefi_users')
        c.execute('''
            CREATE TABLE band_sefi_users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                password TEXT NOT NULL,
                email TEXT UNIQUE NOT NULL,
                assigned_category TEXT NOT NULL
            )
        ''')
        c.execute('''
            INSERT INTO band_sefi_users (username, password, email, assigned_category)
            SELECT username, password, email, assigned_category
            FROM band_sefi_users_temp
        ''')
        c.execute('DROP TABLE band_sefi_users_temp')
        conn.commit()
        flash('Bant Şefi silindi ve kimlikler başarıyla güncellendi.', 'success')
    except Exception as e:
        flash(f'Bant Şefi silinirken bir hata oluştu: {e}', 'danger')
    finally:
        conn.close()
    
    return redirect(url_for('admin_band_sefi_list'))


# ---------------------------------
# Uygulamayı Başlat
# ---------------------------------
if __name__ == '__main__':
    init_db() # Uygulamayı başlatmadan önce veritabanını başlat
    app.run(debug=True)

