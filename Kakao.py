import streamlit as st
import cv2
import numpy as np
from PIL import Image
import pandas as pd
from datetime import datetime
import random
import plotly.graph_objects as go
import plotly.express as px
from docx import Document
from docx.shared import Inches
from io import BytesIO
import json
import hashlib
import os

# Import fuzzy logic libraries
try:
    import skfuzzy as fuzz
    from skfuzzy import control as ctrl
    FUZZY_AVAILABLE = True
except Exception as e:
    FUZZY_AVAILABLE = False
    st.warning("⚠️ Library fuzzy (scikit-fuzzy) tidak tersedia atau tidak kompatibel. Fitur analisis fuzzy akan menggunakan implementasi sederhana.")

# Konfigurasi halaman
st.set_page_config(
    page_title="Analisis Biji Kakao Desa Pansor",
    page_icon="🫘",
    layout="centered",
    initial_sidebar_state="expanded"
)

# Request notification permission on app load
st.markdown("""
<script>
if ('Notification' in window && Notification.permission === 'default') {
    Notification.requestPermission();
}
</script>
""", unsafe_allow_html=True)

# CSS Custom untuk styling
st.markdown("""
<style>
    @keyframes fadeIn {
        from { opacity: 0; transform: translateY(20px); }
        to { opacity: 1; transform: translateY(0); }
    }

    @keyframes pulse {
        0% { transform: scale(1); }
        50% { transform: scale(1.05); }
        100% { transform: scale(1); }
    }

    @keyframes slideInLeft {
        from { transform: translateX(-100%); opacity: 0; }
        to { transform: translateX(0); opacity: 1; }
    }

    @keyframes slideInRight {
        from { transform: translateX(100%); opacity: 0; }
        to { transform: translateX(0); opacity: 1; }
    }

    @keyframes bounce {
        0%, 20%, 50%, 80%, 100% { transform: translateY(0); }
        40% { transform: translateY(-10px); }
        60% { transform: translateY(-5px); }
    }

    @keyframes glow {
        0% { box-shadow: 0 0 5px rgba(146, 64, 14, 0.5); }
        50% { box-shadow: 0 0 20px rgba(146, 64, 14, 0.8), 0 0 30px rgba(146, 64, 14, 0.6); }
        100% { box-shadow: 0 0 5px rgba(146, 64, 14, 0.5); }
    }

    .main-header {
        background: linear-gradient(135deg, #92400e, #c2410c);
        padding: 1.5rem;
        border-radius: 15px;
        color: white;
        text-align: center;
        margin-bottom: 2rem;
        animation: fadeIn 1s ease-out;
        box-shadow: 0 8px 32px rgba(146, 64, 14, 0.3);
    }

    .inspection-card {
        background: linear-gradient(135deg, #ffffff, #f8fafc);
        padding: 2rem;
        border-radius: 20px;
        box-shadow: 0 10px 40px rgba(0,0,0,0.1);
        border: 2px solid #e5e7eb;
        animation: fadeIn 1.2s ease-out;
        transition: all 0.3s ease;
    }

    .inspection-card:hover {
        transform: translateY(-5px);
        box-shadow: 0 20px 60px rgba(0,0,0,0.15);
    }

    .analysis-result {
        background: linear-gradient(135deg, #10b981, #059669);
        color: white;
        padding: 2rem;
        border-radius: 20px;
        animation: slideInRight 1s ease-out;
        box-shadow: 0 10px 40px rgba(16, 185, 129, 0.3);
    }

    .upload-zone {
        border: 3px dashed #92400e;
        border-radius: 15px;
        padding: 2rem;
        text-align: center;
        background: linear-gradient(135deg, #fef7ed, #fff7ed);
        transition: all 0.3s ease;
        animation: fadeIn 1.5s ease-out;
    }

    .upload-zone:hover {
        border-color: #c2410c;
        background: linear-gradient(135deg, #fed7aa, #fdba74);
        transform: scale(1.02);
    }

    .analyze-button {
        background: linear-gradient(135deg, #92400e, #c2410c);
        color: white;
        border: none;
        padding: 1rem 2rem;
        border-radius: 50px;
        font-weight: bold;
        font-size: 1.1rem;
        cursor: pointer;
        transition: all 0.3s ease;
        box-shadow: 0 4px 15px rgba(146, 64, 14, 0.3);
        animation: bounce 2s infinite;
    }

    .analyze-button:hover {
        background: linear-gradient(135deg, #78350f, #9a3412);
        transform: translateY(-2px);
        box-shadow: 0 8px 25px rgba(146, 64, 14, 0.4);
        animation: glow 1s infinite;
    }

    .metric-card {
        background: linear-gradient(135deg, #ffffff, #f8fafc);
        padding: 1.5rem;
        border-radius: 15px;
        box-shadow: 0 4px 20px rgba(0,0,0,0.08);
        text-align: center;
        animation: fadeIn 1.8s ease-out;
        border: 1px solid #e5e7eb;
        transition: all 0.3s ease;
    }

    .metric-card:hover {
        transform: translateY(-3px);
        box-shadow: 0 8px 30px rgba(0,0,0,0.12);
    }

    .stButton>button {
        width: 100%;
        background: linear-gradient(135deg, #92400e, #c2410c);
        color: white;
        border: none;
        padding: 0.75rem 1.5rem;
        border-radius: 25px;
        font-weight: bold;
        transition: all 0.3s ease;
        box-shadow: 0 4px 15px rgba(146, 64, 14, 0.3);
    }

    .stButton>button:hover {
        background: linear-gradient(135deg, #78350f, #9a3412);
        transform: translateY(-2px);
        box-shadow: 0 6px 20px rgba(146, 64, 14, 0.4);
    }

    .progress-bar {
        width: 100%;
        height: 8px;
        background: #e5e7eb;
        border-radius: 4px;
        overflow: hidden;
        margin: 1rem 0;
    }

    .progress-fill {
        height: 100%;
        background: linear-gradient(90deg, #92400e, #c2410c);
        border-radius: 4px;
        animation: progress 2s ease-out;
    }

    @keyframes progress {
        from { width: 0%; }
        to { width: 100%; }
    }

    .floating-particles {
        position: absolute;
        width: 100%;
        height: 100%;
        pointer-events: none;
        overflow: hidden;
    }

    .particle {
        position: absolute;
        width: 4px;
        height: 4px;
        background: #92400e;
        border-radius: 50%;
        animation: float 3s infinite ease-in-out;
    }

    @keyframes float {
        0%, 100% { transform: translateY(0px) rotate(0deg); opacity: 0; }
        50% { transform: translateY(-20px) rotate(180deg); opacity: 1; }
    }

    .image-container {
        position: relative;
        border-radius: 15px;
        overflow: hidden;
        animation: slideInLeft 1s ease-out;
        box-shadow: 0 8px 32px rgba(0,0,0,0.1);
    }

    .image-overlay {
        position: absolute;
        top: 0;
        left: 0;
        right: 0;
        bottom: 0;
        background: linear-gradient(45deg, rgba(146, 64, 14, 0.1), rgba(194, 65, 12, 0.1));
        opacity: 0;
        transition: opacity 0.3s ease;
    }

    .image-container:hover .image-overlay {
        opacity: 1;
    }

    /* Mobile responsiveness */
    @media (max-width: 768px) {
        .main-header {
            padding: 1rem;
            font-size: 1rem;
            margin-bottom: 1rem;
        }
        .main-header h1 {
            font-size: 1.5rem !important;
        }
        .main-header p {
            font-size: 0.9rem !important;
        }
        .inspection-card, .analysis-result {
            padding: 1rem;
            margin-bottom: 1rem;
        }
        .upload-zone {
            padding: 1rem;
        }
        .metric-card {
            padding: 0.75rem;
            margin-bottom: 0.5rem;
        }
        .stButton>button {
            padding: 0.5rem 1rem;
            font-size: 0.9rem;
        }
        .stTabs [data-baseweb="tab-list"] {
            flex-direction: column;
        }
        .stTabs [data-baseweb="tab"] {
            width: 100%;
        }
        .stSidebar {
            width: 200px !important;
        }
        .stMetric {
            font-size: 0.8rem;
        }
        .stDataFrame {
            font-size: 0.7rem;
        }
        .stImage {
            max-width: 100%;
        }
    }
    @media (max-width: 480px) {
        .main-header h1 {
            font-size: 1.2rem !important;
        }
        .main-header p {
            font-size: 0.8rem !important;
        }
        .stSidebar {
            width: 150px !important;
        }
        .inspection-card, .analysis-result {
            padding: 0.75rem;
        }
    }
</style>
""", unsafe_allow_html=True)

# Inisialisasi session state
if 'dashboard_data' not in st.session_state:
    st.session_state.dashboard_data = {
        'total_scanned': 0,
        'good_beans': 0,
        'defective_beans': 0,
        'recent_scans': []
    }

if 'history_data' not in st.session_state:
    st.session_state.history_data = pd.DataFrame({
        'Tanggal': ['2024-12-26', '2024-12-25', '2024-12-24', '2024-12-23', '2024-12-22'],
        'ID Sampel': ['Sample A-001', 'Sample A-002', 'Sample B-001', 'Sample C-001', 'Sample A-003'],
        'Jumlah Biji': [75, 68, 82, 55, 79],
        'Kualitas': [92, 88, 95, 78, 91],
        'Cacat': [3, 5, 2, 8, 4],
        'Status': ['Premium', 'Baik', 'Premium', 'Cukup', 'Premium']
    })

# Fungsi untuk deteksi biji kakao dari gambar
def detect_cocoa_beans(image):
    """
    Deteksi apakah gambar mengandung biji kakao menggunakan analisis warna dan tekstur
    """
    # Convert PIL image to OpenCV format
    img_cv = cv2.cvtColor(np.array(image), cv2.COLOR_RGB2BGR)

    # Convert to HSV for better color analysis
    hsv = cv2.cvtColor(img_cv, cv2.COLOR_BGR2HSV)

    # Define color ranges for cocoa beans (brown/dark brown colors)
    # Cocoa beans typically have hue around 10-30, saturation 50-200, value 20-150
    lower_cocoa = np.array([5, 30, 10])   # Lower bound for cocoa brown
    upper_cocoa = np.array([40, 255, 200]) # Upper bound for cocoa brown

    # Create mask for cocoa-colored pixels
    mask = cv2.inRange(hsv, lower_cocoa, upper_cocoa)

    # Calculate percentage of cocoa-colored pixels
    cocoa_pixels = cv2.countNonZero(mask)
    total_pixels = img_cv.shape[0] * img_cv.shape[1]
    cocoa_percentage = (cocoa_pixels / total_pixels) * 100

    # Additional checks for cocoa bean characteristics
    # 1. Check for texture variation (cocoa beans have varied surface texture)
    gray = cv2.cvtColor(img_cv, cv2.COLOR_BGR2GRAY)
    texture_variation = np.var(gray)

    # 2. Check for shape characteristics (beans are oval/almond shaped)
    # Convert to binary and find contours
    _, thresh = cv2.threshold(gray, 127, 255, cv2.THRESH_BINARY)
    contours, _ = cv2.findContours(thresh, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    # Count potential bean-like shapes (contours with reasonable area and aspect ratio)
    bean_like_objects = 0
    for contour in contours:
        area = cv2.contourArea(contour)
        if area > 500:  # Minimum area to be considered a bean
            x, y, w, h = cv2.boundingRect(contour)
            aspect_ratio = float(w) / h
            # Beans typically have aspect ratio between 0.5 and 2.0
            if 0.3 < aspect_ratio < 3.0:
                bean_like_objects += 1

    # Decision logic for cocoa bean detection
    # Must have sufficient cocoa-colored pixels AND reasonable texture variation
    is_cocoa_bean = (
        cocoa_percentage > 15 and  # At least 15% cocoa-colored pixels
        texture_variation > 200 and  # Sufficient texture variation
        bean_like_objects > 0  # At least some bean-like objects
    )

    return is_cocoa_bean, cocoa_percentage, bean_like_objects

# Fungsi untuk simulasi deteksi
def simulate_detection(image):
    """Simulasi deteksi biji kakao dari gambar"""
    good_count = random.randint(50, 80)
    defective_count = random.randint(10, 30)
    total_beans = good_count + defective_count

    results = {
        'quality_score': int((good_count / total_beans) * 100),
        'moisture': random.randint(3, 8),
        'defects': int((defective_count / total_beans) * 100),
        'fermentation': random.randint(90, 100),
        'total_beans': total_beans,
        'good_beans': good_count,
        'defective_beans': defective_count,
        'flavor_profile': {
            'Cokelat': random.randint(70, 100),
            'Buah': random.randint(40, 80),
            'Kacang': random.randint(60, 90),
            'Pahit': random.randint(70, 90)
        },
        'chemical': {
            'Theobromine': round(random.uniform(1.2, 1.7), 2),
            'Kafein': round(random.uniform(0.15, 0.30), 2),
            'Lemak': round(random.uniform(50, 55), 1),
            'Protein': round(random.uniform(12, 15), 1),
            'pH': round(random.uniform(5.2, 5.7), 1),
            'Polifenol': round(random.uniform(6, 8), 1)
        }
    }

    return results

# Fungsi untuk update dashboard
def update_dashboard(results):
    """Update data dashboard dengan hasil scan terbaru"""
    st.session_state.dashboard_data['total_scanned'] += results['total_beans']
    st.session_state.dashboard_data['good_beans'] += results['good_beans']
    st.session_state.dashboard_data['defective_beans'] += results['defective_beans']

    new_scan = {
        'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'total': results['total_beans'],
        'good': results['good_beans'],
        'defective': results['defective_beans'],
        'quality': results['quality_score']
    }

    st.session_state.dashboard_data['recent_scans'].insert(0, new_scan)
    if len(st.session_state.dashboard_data['recent_scans']) > 5:
        st.session_state.dashboard_data['recent_scans'] = st.session_state.dashboard_data['recent_scans'][:5]

# Fungsi untuk update history data
def update_history(results):
    """Update data history dengan hasil scan terbaru"""
    # Generate sample ID
    sample_id = f"Sample {chr(65 + random.randint(0, 25))}-{random.randint(100, 999)}"

    # Determine status based on quality score
    quality_score = results['quality_score']
    if quality_score >= 90:
        status = 'Premium'
    elif quality_score >= 80:
        status = 'Baik'
    else:
        status = 'Cukup'

    new_entry = {
        'Tanggal': datetime.now().strftime('%Y-%m-%d'),
        'ID Sampel': sample_id,
        'Jumlah Biji': results['total_beans'],
        'Kualitas': quality_score,
        'Cacat': results['defects'],
        'Status': status
    }

    # Add new entry to history data
    st.session_state.history_data = pd.concat([pd.DataFrame([new_entry]), st.session_state.history_data], ignore_index=True)

# Fungsi untuk generate laporan Word
def generate_word_report(results):
    """Generate Word document report dari hasil analisis"""
    doc = Document()
    doc.add_heading('Laporan Analisis Biji Kakao', 0)

    # Informasi umum
    doc.add_heading('Informasi Analisis', level=1)
    doc.add_paragraph(f'Tanggal: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}')
    doc.add_paragraph(f'ID Sampel: Sample {chr(65 + random.randint(0, 25))}-{random.randint(100, 999)}')

    # Hasil deteksi
    doc.add_heading('Hasil Deteksi', level=1)
    doc.add_paragraph(f'Total Biji: {results["total_beans"]}')
    doc.add_paragraph(f'Biji Bagus: {results["good_beans"]}')
    doc.add_paragraph(f'Biji Rusak: {results["defective_beans"]}')
    doc.add_paragraph(f'Skor Kualitas: {results["quality_score"]}%')
    doc.add_paragraph(f'Kelembaban: {results["moisture"]}%')
    doc.add_paragraph(f'Fermentasi: {results["fermentation"]}%')
    doc.add_paragraph(f'Cacat: {results["defects"]}%')

    # Profil Rasa
    doc.add_heading('Profil Rasa', level=1)
    flavor_profile = results['flavor_profile']
    for flavor, value in flavor_profile.items():
        doc.add_paragraph(f'{flavor}: {value}%')

    # Analisis Kimia
    doc.add_heading('Analisis Kimia', level=1)
    chemical = results['chemical']
    doc.add_paragraph(f'Theobromine: {chemical["Theobromine"]}%')
    doc.add_paragraph(f'Kafein: {chemical["Kafein"]}%')
    doc.add_paragraph(f'Lemak: {chemical["Lemak"]}%')
    doc.add_paragraph(f'Protein: {chemical["Protein"]}%')
    doc.add_paragraph(f'pH: {chemical["pH"]}')
    doc.add_paragraph(f'Polifenol: {chemical["Polifenol"]}%')

    # Rekomendasi
    doc.add_heading('Rekomendasi', level=1)
    quality_score = results['quality_score']
    grade = "Premium" if quality_score >= 90 else "Baik" if quality_score >= 80 else "Cukup"

    doc.add_paragraph(f'• Buang {results["defective_beans"]} biji yang rusak')
    doc.add_paragraph('• Pengeringan lebih lanjut diperlukan (24 jam)')
    doc.add_paragraph(f'• Potensi grade {grade}')

    # Simpan ke BytesIO
    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# Header
# Logo Desa Pansor di kiri atas
col_left_logo, col_title = st.columns([1, 4])

with col_left_logo:
    st.image("img/Cuplikan_layar_2025-12-02_214637-removebg-preview.png", width=60, use_container_width=False)

with col_title:
    st.markdown("""
    <div style="background: linear-gradient(to right, #92400e, #c2410c);
                padding: 1.5rem;
                border-radius: 10px;
                color: white;
                text-align: center;
                margin-bottom: 2rem;">
        <h1 style="margin: 0; font-size: 2.5rem;">🫘 Analisis Biji Kakao Desa Pansor</h1>
        <p style="margin: 0.5rem 0 0 0; font-size: 1.1rem;">Sistem Deteksi dan Analisis Kualitas Biji Kakao</p>
    </div>
    """, unsafe_allow_html=True)

# Sidebar untuk navigasi
with st.sidebar:
    st.image("img/OIP-removebg-preview (1).png", width=150, use_container_width=True)
    st.title("Menu Navigasi")
    
    menu = st.radio(
        "Pilih Menu:",
        ["🔐 Login & Manajemen User", "📝 Input Data Kakao", "🤖 Deteksi Gambar AI", "🔍 Inspeksi Visual", "📊 Dashboard", "🧪 Analisis Kimia", "💧 Kadar Air", "📈 Visualisasi Hasil Analisis", "⚖️ Perkiraan Berat", "💰 Perkiraan Harga Jual", "📋 Klasifikasi Kualitas", "🤖 Analisis Fuzzy", "🔧 Olah Data Biji Kakao", "👥 Komposisi Responden", "📁 Riwayat Data"],
        label_visibility="collapsed"
    )
    
    st.markdown("---")
    st.info("💡 **Tips:** Upload gambar biji kakao atau gunakan kamera untuk deteksi otomatis")

# ===== MENU 1: LOGIN & MANAJEMEN USER =====
if menu == "🔐 Login & Manajemen User":
    st.header("🔐 Login & Manajemen User")

    # Initialize user management
    if 'users' not in st.session_state:
        st.session_state.users = {}
    if 'current_user' not in st.session_state:
        st.session_state.current_user = None
    if 'user_role' not in st.session_state:
        st.session_state.user_role = None

    # Load users from file if exists
    users_file = 'users.json'
    if os.path.exists(users_file):
        try:
            with open(users_file, 'r') as f:
                st.session_state.users = json.load(f)
        except:
            st.session_state.users = {}

    # Save users to file
    def save_users():
        with open(users_file, 'w') as f:
            json.dump(st.session_state.users, f)

    # Hash password
    def hash_password(password):
        return hashlib.sha256(password.encode()).hexdigest()

    # Tabs for Login and Register
    tab1, tab2, tab3 = st.tabs(["🔑 Login", "📝 Register", "👤 User Info"])

    with tab1:
        st.subheader("🔑 Login")

        with st.form("login_form"):
            username = st.text_input("Username", help="Masukkan username Anda")
            password = st.text_input("Password", type="password", help="Masukkan password Anda")

            login_submitted = st.form_submit_button("🔑 Login", use_container_width=True)

        if login_submitted:
            if username in st.session_state.users:
                stored_password = st.session_state.users[username]['password']
                if hash_password(password) == stored_password:
                    st.session_state.current_user = username
                    st.session_state.user_role = st.session_state.users[username]['role']
                    st.success(f"✅ Login berhasil! Selamat datang, {username} ({st.session_state.user_role})")
                    st.rerun()
                else:
                    st.error("❌ Password salah!")
            else:
                st.error("❌ Username tidak ditemukan!")

    with tab2:
        st.subheader("📝 Register")

        with st.form("register_form"):
            new_username = st.text_input("Username Baru", help="Pilih username unik")
            new_password = st.text_input("Password", type="password", help="Minimal 6 karakter")
            confirm_password = st.text_input("Konfirmasi Password", type="password")
            role = st.selectbox("Role", ["Petani", "Pembeli", "Admin"], help="Pilih role Anda")

            register_submitted = st.form_submit_button("📝 Register", use_container_width=True)

        if register_submitted:
            if new_username in st.session_state.users:
                st.error("❌ Username sudah digunakan!")
            elif len(new_password) < 6:
                st.error("❌ Password minimal 6 karakter!")
            elif new_password != confirm_password:
                st.error("❌ Konfirmasi password tidak cocok!")
            else:
                st.session_state.users[new_username] = {
                    'password': hash_password(new_password),
                    'role': role,
                    'created_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                }
                save_users()
                st.success(f"✅ Registrasi berhasil! Silakan login dengan username: {new_username}")

    with tab3:
        st.subheader("👤 Informasi User")

        if st.session_state.current_user:
            st.success(f"✅ Anda login sebagai: **{st.session_state.current_user}**")
            st.info(f"🎭 Role: **{st.session_state.user_role}**")

            # User access information
            st.markdown("---")
            st.subheader("🔑 Hak Akses")

            if st.session_state.user_role == "Admin":
                st.success("✅ **Akses Penuh** - Dapat mengakses semua fitur aplikasi")
                access_list = [
                    "✅ Input Data Kakao",
                    "✅ Deteksi Gambar AI",
                    "✅ Inspeksi Visual",
                    "✅ Dashboard",
                    "✅ Analisis Kimia",
                    "✅ Kadar Air",
                    "✅ Visualisasi Hasil Analisis",
                    "✅ Perkiraan Berat",
                    "✅ Perkiraan Harga Jual",
                    "✅ Klasifikasi Kualitas",
                    "✅ Analisis Fuzzy",
                    "✅ Olah Data Biji Kakao",
                    "✅ Komposisi Responden",
                    "✅ Riwayat Data"
                ]
            elif st.session_state.user_role == "Petani":
                st.info("🌱 **Akses Petani** - Fokus pada input data dan analisis kualitas")
                access_list = [
                    "✅ Input Data Kakao",
                    "✅ Inspeksi Visual",
                    "✅ Dashboard",
                    "✅ Analisis Kimia",
                    "✅ Kadar Air",
                    "✅ Klasifikasi Kualitas",
                    "✅ Riwayat Data",
                    "❌ Deteksi Gambar AI (khusus admin)",
                    "❌ Visualisasi Hasil Analisis (khusus admin)",
                    "❌ Perkiraan Berat (khusus admin)",
                    "❌ Perkiraan Harga Jual (khusus pembeli)",
                    "❌ Analisis Fuzzy (khusus admin)",
                    "❌ Olah Data Biji Kakao (khusus admin)",
                    "❌ Komposisi Responden (khusus admin)"
                ]
            elif st.session_state.user_role == "Pembeli":
                st.info("🛒 **Akses Pembeli** - Fokus pada harga dan kualitas")
                access_list = [
                    "✅ Inspeksi Visual",
                    "✅ Dashboard",
                    "✅ Analisis Kimia",
                    "✅ Kadar Air",
                    "✅ Perkiraan Harga Jual",
                    "✅ Klasifikasi Kualitas",
                    "❌ Input Data Kakao (khusus petani)",
                    "❌ Deteksi Gambar AI (khusus admin)",
                    "❌ Visualisasi Hasil Analisis (khusus admin)",
                    "❌ Perkiraan Berat (khusus admin)",
                    "❌ Analisis Fuzzy (khusus admin)",
                    "❌ Olah Data Biji Kakao (khusus admin)",
                    "❌ Komposisi Responden (khusus admin)",
                    "❌ Riwayat Data (khusus petani)"
                ]

            for access in access_list:
                st.write(access)

            # Logout button
            st.markdown("---")
            if st.button("🚪 Logout", use_container_width=True):
                st.session_state.current_user = None
                st.session_state.user_role = None
                st.success("✅ Berhasil logout!")
                st.rerun()

        else:
            st.warning("⚠️ Anda belum login. Silakan login terlebih dahulu.")

        # User statistics (for admin)
        if st.session_state.current_user and st.session_state.user_role == "Admin":
            st.markdown("---")
            st.subheader("📊 Statistik User")

            total_users = len(st.session_state.users)
            admin_count = sum(1 for u in st.session_state.users.values() if u['role'] == 'Admin')
            petani_count = sum(1 for u in st.session_state.users.values() if u['role'] == 'Petani')
            pembeli_count = sum(1 for u in st.session_state.users.values() if u['role'] == 'Pembeli')

            col1, col2, col3, col4 = st.columns(4)

            with col1:
                st.metric("👥 Total User", total_users)

            with col2:
                st.metric("👑 Admin", admin_count)

            with col3:
                st.metric("🌱 Petani", petani_count)

            with col4:
                st.metric("🛒 Pembeli", pembeli_count)

            # User list
            st.markdown("---")
            st.subheader("📋 Daftar User")

            user_data = []
            for username, info in st.session_state.users.items():
                user_data.append({
                    'Username': username,
                    'Role': info['role'],
                    'Dibuat': info['created_at']
                })

            if user_data:
                st.dataframe(pd.DataFrame(user_data), use_container_width=True)
            else:
                st.info("Belum ada user terdaftar.")

# ===== MENU 2: INPUT DATA KAKAO =====
elif menu == "📝 Input Data Kakao":
    st.header("📝 Input Data Biji Kakao")

    # Initialize data input session state
    if 'cocoa_data' not in st.session_state:
        st.session_state.cocoa_data = []

    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader("📷 Upload Foto Kakao")

        # Photo upload
        uploaded_photo = st.file_uploader(
            "Upload foto biji kakao",
            type=['jpg', 'jpeg', 'png'],
            help="Format: JPG, JPEG, PNG (Max 10MB)"
        )

        if uploaded_photo is not None:
            image = Image.open(uploaded_photo)
            st.image(image, caption="Foto yang diupload", use_container_width=True)

            # Basic image analysis
            st.info("📊 Analisis dasar gambar:")
            img_array = np.array(image)
            st.write(f"📏 Dimensi: {img_array.shape[1]} x {img_array.shape[0]} pixels")
            st.write(f"📂 Ukuran file: {len(uploaded_photo.getvalue())/1024:.1f} KB")

    with col2:
        st.subheader("📋 Input Data Manual")

        # Manual input form
        with st.form("cocoa_data_form"):
            st.markdown("**Parameter Biji Kakao:**")

            # Color selection
            color = st.selectbox(
                "🎨 Warna Biji",
                ["Cokelat tua", "Cokelat sedang", "Cokelat muda", "Kuning kecoklatan", "Ungu (belum matang)"],
                help="Pilih warna biji kakao"
            )

            # Size input
            size = st.slider(
                "📏 Ukuran Biji (mm)",
                min_value=10.0,
                max_value=30.0,
                value=20.0,
                step=0.5,
                help="Ukuran biji dalam milimeter"
            )

            # Weight input
            weight = st.number_input(
                "⚖️ Berat (gram)",
                min_value=0.1,
                max_value=10.0,
                value=1.0,
                step=0.1,
                help="Berat biji dalam gram"
            )

            # Moisture level
            moisture = st.slider(
                "💧 Tingkat Kelembaban (%)",
                min_value=0.0,
                max_value=20.0,
                value=7.0,
                step=0.1,
                help="Persentase kelembaban biji"
            )

            # Aroma assessment
            aroma = st.selectbox(
                "👃 Aroma/Bau",
                ["Sangat kuat", "Kuat", "Sedang", "Lemah", "Tidak ada aroma"],
                help="Kualitas aroma biji kakao"
            )

            # Additional notes
            notes = st.text_area(
                "📝 Catatan Tambahan",
                placeholder="Masukkan catatan tentang kondisi biji...",
                help="Catatan opsional tentang kondisi biji"
            )

            # Submit button
            submit_data = st.form_submit_button("💾 Simpan Data", use_container_width=True)

        if submit_data:
            # Create data entry
            data_entry = {
                'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'color': color,
                'size_mm': size,
                'weight_g': weight,
                'moisture_percent': moisture,
                'aroma': aroma,
                'notes': notes,
                'photo_uploaded': uploaded_photo is not None
            }

            # Add to session state
            st.session_state.cocoa_data.insert(0, data_entry)

            # Limit to last 20 entries
            if len(st.session_state.cocoa_data) > 20:
                st.session_state.cocoa_data = st.session_state.cocoa_data[:20]

            st.success("✅ Data biji kakao berhasil disimpan!")
            st.rerun()

    # Display saved data
    if st.session_state.cocoa_data:
        st.markdown("---")
        st.subheader("📊 Data Biji Kakao yang Tersimpan")

        # Summary metrics
        total_entries = len(st.session_state.cocoa_data)
        avg_size = sum(entry['size_mm'] for entry in st.session_state.cocoa_data) / total_entries
        avg_weight = sum(entry['weight_g'] for entry in st.session_state.cocoa_data) / total_entries
        avg_moisture = sum(entry['moisture_percent'] for entry in st.session_state.cocoa_data) / total_entries

        col1, col2, col3, col4 = st.columns(4)

        with col1:
            st.metric("📦 Total Data", total_entries, "entri tersimpan")

        with col2:
            st.metric("📏 Rata-rata Ukuran", f"{avg_size:.1f} mm")

        with col3:
            st.metric("⚖️ Rata-rata Berat", f"{avg_weight:.2f} g")

        with col4:
            st.metric("💧 Rata-rata Kelembaban", f"{avg_moisture:.1f}%")

        st.markdown("---")

        # Data table
        st.subheader("📋 Tabel Data Lengkap")

        # Prepare data for display
        display_data = []
        for entry in st.session_state.cocoa_data:
            display_data.append({
                'Waktu': entry['timestamp'],
                'Warna': entry['color'],
                'Ukuran (mm)': entry['size_mm'],
                'Berat (g)': entry['weight_g'],
                'Kelembaban (%)': entry['moisture_percent'],
                'Aroma': entry['aroma'],
                'Foto': "✅" if entry['photo_uploaded'] else "❌",
                'Catatan': entry['notes'][:50] + "..." if len(entry['notes']) > 50 else entry['notes']
            })

        df = pd.DataFrame(display_data)
        st.dataframe(df, use_container_width=True, height=300)

        # Quality assessment based on inputs
        st.markdown("---")
        st.subheader("⭐ Penilaian Kualitas Otomatis")

        if st.session_state.cocoa_data:
            latest_entry = st.session_state.cocoa_data[0]

            # Simple quality scoring algorithm
            quality_score = 0

            # Color scoring (brown colors are better)
            if latest_entry['color'] in ["Cokelat tua", "Cokelat sedang"]:
                quality_score += 25
            elif latest_entry['color'] == "Cokelat muda":
                quality_score += 20
            elif latest_entry['color'] == "Kuning kecoklatan":
                quality_score += 15
            else:  # Purple/unripe
                quality_score += 5

            # Size scoring (larger beans are generally better)
            if latest_entry['size_mm'] >= 22:
                quality_score += 20
            elif latest_entry['size_mm'] >= 18:
                quality_score += 15
            elif latest_entry['size_mm'] >= 15:
                quality_score += 10
            else:
                quality_score += 5

            # Weight scoring
            if latest_entry['weight_g'] >= 1.2:
                quality_score += 20
            elif latest_entry['weight_g'] >= 0.9:
                quality_score += 15
            elif latest_entry['weight_g'] >= 0.7:
                quality_score += 10
            else:
                quality_score += 5

            # Moisture scoring (optimal range 6-8%)
            if 6 <= latest_entry['moisture_percent'] <= 8:
                quality_score += 20
            elif 4 <= latest_entry['moisture_percent'] <= 10:
                quality_score += 15
            elif 2 <= latest_entry['moisture_percent'] <= 12:
                quality_score += 10
            else:
                quality_score += 5

            # Aroma scoring
            if latest_entry['aroma'] == "Sangat kuat":
                quality_score += 10
            elif latest_entry['aroma'] == "Kuat":
                quality_score += 8
            elif latest_entry['aroma'] == "Sedang":
                quality_score += 6
            elif latest_entry['aroma'] == "Lemah":
                quality_score += 4
            else:
                quality_score += 2

            # Determine grade
            if quality_score >= 80:
                grade = "Premium"
                grade_color = "#10b981"
                recommendation = "✅ Kualitas sangat baik. Cocok untuk pasar ekspor atau produk premium."
            elif quality_score >= 65:
                grade = "Baik"
                grade_color = "#f59e0b"
                recommendation = "📋 Kualitas baik. Sesuai untuk pasar lokal atau pengolahan komersial."
            else:
                grade = "Cukup"
                grade_color = "#ef4444"
                recommendation = "⚠️ Kualitas perlu diperbaiki. Periksa proses fermentasi dan pengeringan."

            # Display quality assessment
            col1, col2 = st.columns([1, 1])

            with col1:
                st.metric(
                    "⭐ Skor Kualitas",
                    f"{quality_score}/100",
                    f"Grade: {grade}"
                )

                # Quality gauge
                fig = go.Figure(go.Indicator(
                    mode="gauge+number",
                    value=quality_score,
                    domain={'x': [0, 1], 'y': [0, 1]},
                    title={'text': f"Kualitas: {grade}", 'font': {'size': 20}},
                    gauge={
                        'axis': {'range': [0, 100], 'tickwidth': 1},
                        'bar': {'color': grade_color},
                        'steps': [
                            {'range': [0, 65], 'color': "lightcoral"},
                            {'range': [65, 80], 'color': "lightyellow"},
                            {'range': [80, 100], 'color': "lightgreen"}
                        ],
                        'threshold': {
                            'line': {'color': "red", 'width': 4},
                            'thickness': 0.75,
                            'value': 80
                        }
                    }
                ))
                fig.update_layout(height=250)
                st.plotly_chart(fig, use_container_width=True)

            with col2:
                st.subheader("💡 Rekomendasi")
                if grade == "Premium":
                    st.success(f"**{recommendation}**")
                elif grade == "Baik":
                    st.warning(f"**{recommendation}**")
                else:
                    st.error(f"**{recommendation}**")

                st.markdown("**Faktor Penilaian:**")
                st.info(f"""
                • **Warna:** {latest_entry['color']} (+ poin sesuai kualitas)
                • **Ukuran:** {latest_entry['size_mm']}mm (+ poin sesuai ukuran)
                • **Berat:** {latest_entry['weight_g']}g (+ poin sesuai berat)
                • **Kelembaban:** {latest_entry['moisture_percent']}% (+ poin sesuai kadar air optimal)
                • **Aroma:** {latest_entry['aroma']} (+ poin sesuai kekuatan aroma)
                """)

        # Export data option
        st.markdown("---")
        st.subheader("📥 Export Data")

        if st.button("📄 Export ke CSV", use_container_width=True):
            csv_data = pd.DataFrame(display_data).to_csv(index=False).encode('utf-8')
            st.download_button(
                label="📥 Download CSV",
                data=csv_data,
                file_name=f'data_biji_kakao_{datetime.now().strftime("%Y%m%d_%H%M%S")}.csv',
                mime='text/csv',
                use_container_width=True
            )
            st.success("✅ File CSV siap di-download!")

    else:
        st.info("⚠️ Belum ada data yang disimpan. Silakan isi form di atas untuk memulai input data biji kakao.")

# ===== MENU 2: DETEKSI GAMBAR AI =====
elif menu == "🤖 Deteksi Gambar AI":
    st.header("🤖 Deteksi Gambar AI - Analisis Biji Kakao")

    st.markdown("""
    **Fitur Deteksi Canggih menggunakan Computer Vision**

    Sistem ini dapat mendeteksi kondisi biji kakao secara otomatis dari gambar:
    - 🟢 **Kakao Bagus**: Biji berkualitas tinggi dengan warna dan bentuk optimal
    - 🔴 **Kakao Busuk**: Biji yang mengalami pembusukan atau kerusakan
    - 🟣 **Kakao Mentah**: Biji yang belum matang (masih berwarna ungu)
    - 🟡 **Kakao Kering**: Biji yang terlalu kering atau retak
    """)

    # Check for AI libraries
    try:
        import tensorflow as tf
        TF_AVAILABLE = True
        st.success("✅ TensorFlow tersedia untuk analisis AI canggih")
    except ImportError:
        TF_AVAILABLE = False
        st.warning("⚠️ TensorFlow tidak tersedia. Menggunakan analisis OpenCV dasar.")

    try:
        import torch
        TORCH_AVAILABLE = True
        st.success("✅ PyTorch tersedia untuk analisis AI canggih")
    except ImportError:
        TORCH_AVAILABLE = False

    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader("📷 Input Gambar")

        # Camera input
        camera_image = st.camera_input(
            "Ambil foto biji kakao menggunakan kamera",
            help="Pastikan pencahayaan cukup dan biji terlihat jelas"
        )

        # Or file upload
        uploaded_image = st.file_uploader(
            "Atau upload gambar biji kakao",
            type=['jpg', 'jpeg', 'png'],
            help="Format: JPG, JPEG, PNG"
        )

        # Select image source
        image_source = camera_image if camera_image is not None else uploaded_image

        if image_source is not None:
            # Load image
            image = Image.open(image_source)
            img_array = np.array(image)

            # Display original image
            st.image(image, caption="Gambar Input", use_container_width=True)

            # Basic image info
            st.info(f"📊 **Info Gambar:** {img_array.shape[1]} x {img_array.shape[0]} pixels")

    with col2:
        st.subheader("🔍 Hasil Deteksi AI")

        if image_source is not None:
            # Process image with OpenCV
            img_cv = cv2.cvtColor(img_array, cv2.COLOR_RGB2BGR)

            # Convert to HSV for color analysis
            hsv = cv2.cvtColor(img_cv, cv2.COLOR_BGR2HSV)
    st.header("🔍 Inspeksi Visual")

    # Enhanced camera permission handling
    st.markdown("""
    <script>
    // Enhanced camera permission handling
    async function requestCameraPermission() {
        try {
            if (navigator.mediaDevices && navigator.mediaDevices.getUserMedia) {
                const stream = await navigator.mediaDevices.getUserMedia({
                    video: {
                        width: { ideal: 1280 },
                        height: { ideal: 720 },
                        facingMode: 'environment'
                    }
                });
                console.log('Camera access granted successfully');
                // Stop the stream immediately to release camera
                stream.getTracks().forEach(track => track.stop());
                return true;
            } else {
                console.log('getUserMedia not supported');
                return false;
            }
        } catch (err) {
            console.log('Camera access error:', err);
            if (err.name === 'NotAllowedError') {
                alert('Camera access denied. Please allow camera access and refresh the page.');
            } else if (err.name === 'NotFoundError') {
                alert('No camera found on this device.');
            } else if (err.name === 'NotSupportedError') {
                alert('Camera not supported in this browser. Please use a modern browser.');
            } else if (err.name === 'NotSecureError') {
                alert('Camera requires HTTPS. Please access this site over HTTPS.');
            }
            return false;
        }
    }

    // Request camera permission on page load
    requestCameraPermission();

    // Also request notification permission
    if ('Notification' in window && Notification.permission === 'default') {
        Notification.requestPermission();
    }
    </script>
    """, unsafe_allow_html=True)

    # Add camera status indicator
    st.info("📷 **Status Kamera:** Sistem akan meminta izin akses kamera saat halaman dimuat. Pastikan untuk mengizinkan akses kamera di browser Anda.")

    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader("📷 Pindai Biji Kakao")

        # Tab untuk upload atau kamera
        tab1, tab2 = st.tabs(["📁 Upload Gambar", "📷 Gunakan Kamera"])
        
        with tab1:
            uploaded_file = st.file_uploader(
                "Pilih gambar biji kakao",
                type=['jpg', 'jpeg', 'png'],
                help="Format: JPG, JPEG, PNG (Max 10MB)"
            )

            if uploaded_file is not None:
                image = Image.open(uploaded_file)
                st.image(image, caption="Gambar yang diupload", use_container_width=True)

                if st.button("🔍 Analisis Gambar", key="analyze_upload"):
                    with st.spinner("Menganalisis biji kakao..."):
                        import time
                        time.sleep(2)

                        # Clear any previous results before analysis
                        if 'results' in st.session_state:
                            del st.session_state.results
                        st.session_state.last_analysis_success = False

                        # Detect cocoa beans using image analysis
                        is_cocoa_bean, cocoa_percentage, bean_count = detect_cocoa_beans(image)

                        if not is_cocoa_bean:
                            st.error("❌ Ini bukan biji kakao!")
                            st.warning("🎤 **Pesan Suara:** 'Ini bukan biji kakao. Coba upload gambar biji kakao yang benar.'")

                            # Voice feedback button
                            if st.button("🔊 Putar Suara", key="play_voice"):
                                st.markdown("""
                                <script>
                                if ('speechSynthesis' in window) {
                                    try {
                                        // Cancel any ongoing speech
                                        speechSynthesis.cancel();

                                        var utterance = new SpeechSynthesisUtterance('Ini bukan biji kakao. Coba upload gambar biji kakao yang benar.');
                                        utterance.rate = 0.8;
                                        utterance.pitch = 1;
                                        utterance.volume = 1; // Full volume

                                        // Wait for voices to load
                                        function speak() {
                                            var voices = speechSynthesis.getVoices();
                                            var indonesianVoice = voices.find(function(voice) {
                                                return voice.lang.startsWith('id') || voice.name.toLowerCase().includes('indonesia');
                                            });

                                            if (indonesianVoice) {
                                                utterance.voice = indonesianVoice;
                                                utterance.lang = 'id-ID';
                                                console.log('Using Indonesian voice:', indonesianVoice.name);
                                            } else {
                                                utterance.lang = 'en-US';
                                                console.log('Indonesian voice not available, using English fallback');
                                            }

                                            utterance.onstart = function() { console.log('Speech started'); };
                                            utterance.onend = function() { console.log('Speech ended'); };
                                            utterance.onerror = function(event) { console.log('Speech error:', event.error); };

                                            speechSynthesis.speak(utterance);
                                        }

                                        if (speechSynthesis.getVoices().length === 0) {
                                            speechSynthesis.onvoiceschanged = speak;
                                        } else {
                                            speak();
                                        }
                                    } catch (error) {
                                        console.log('Speech synthesis error:', error);
                                        alert('Browser tidak mendukung speech synthesis atau terjadi error.');
                                    }
                                } else {
                                    console.log('Speech synthesis not supported');
                                    alert('Browser Anda tidak mendukung fitur speech synthesis.');
                                }
                                </script>
                                """, unsafe_allow_html=True)

                            st.info("💡 **Tips:** Klik tombol '🔊 Putar Suara' untuk mendengarkan pesan suara. Pastikan speaker tidak dimute.")
                            # Analysis failed - no results to show
                            st.session_state.last_analysis_success = False
                        else:
                            results = simulate_detection(image)
                            st.session_state.results = results
                            st.session_state.last_analysis_success = True
                            update_dashboard(results)
                            update_history(results)
                            st.success("✅ Analisis selesai!")
                            st.rerun()
        
        with tab2:
            st.info("📸 Gunakan kamera perangkat Anda untuk mengambil foto")

            camera_image = st.camera_input("Ambil foto biji kakao")
            
            if camera_image is not None:
                image = Image.open(camera_image)
                
                if st.button("🔍 Analisis Foto", key="analyze_camera"):
                    with st.spinner("Menganalisis biji kakao..."):
                        import time
                        time.sleep(2)

                        results = simulate_detection(image)
                        st.session_state.results = results
                        update_dashboard(results)
                        update_history(results)
                        st.success("✅ Analisis selesai!")

                        # Browser notification
                        st.markdown("""
                        <script>
                        if ('Notification' in window) {
                            if (Notification.permission === 'granted') {
                                new Notification('🍫 Analisis Biji Kakao Desa Pansor', {
                                    body: 'Analisis kamera selesai! Lihat hasilnya.',
                                    icon: 'https://upload.wikimedia.org/wikipedia/commons/thumb/5/5c/Cocoa_pods.jpg/320px-Cocoa_pods.jpg'
                                });
                            } else if (Notification.permission !== 'denied') {
                                Notification.requestPermission().then(function(permission) {
                                    if (permission === 'granted') {
                                        new Notification('🍫 Analisis Biji Kakao', {
                                            body: 'Analisis kamera selesai! Lihat hasilnya.',
                                            icon: 'https://upload.wikimedia.org/wikipedia/commons/thumb/5/5c/Cocoa_pods.jpg/320px-Cocoa_pods.jpg'
                                        });
                                    }
                                });
                            }
                        }
                        </script>
                        """, unsafe_allow_html=True)

                        st.rerun()
        
        # Tampilkan detail jika sudah ada hasil dari analisis yang berhasil
        if st.session_state.get('last_analysis_success', False) and 'results' in st.session_state:
            st.markdown("---")
            st.subheader("📊 Detail Deteksi")

            col_a, col_b = st.columns(2)
            with col_a:
                st.metric("✅ Biji Bagus", st.session_state.results['good_beans'], "biji")
            with col_b:
                st.metric("❌ Biji Rusak", st.session_state.results['defective_beans'], "biji")

            st.metric("📦 Total Biji", st.session_state.results['total_beans'])
            st.metric("💧 Kelembaban", f"{st.session_state.results['moisture']}%")
            st.metric("🧫 Fermentasi", f"{st.session_state.results['fermentation']}%")

    with col2:
        if st.session_state.get('last_analysis_success', False) and 'results' in st.session_state:
            # Skor Kualitas
            st.subheader("⭐ Skor Kualitas")
            
            quality_score = st.session_state.results['quality_score']
            
            # Gauge chart untuk quality score
            fig = go.Figure(go.Indicator(
                mode="gauge+number",
                value=quality_score,
                domain={'x': [0, 1], 'y': [0, 1]},
                title={'text': "Kualitas", 'font': {'size': 24}},
                gauge={
                    'axis': {'range': [None, 100], 'tickwidth': 1},
                    'bar': {'color': "darkgreen" if quality_score >= 90 else "orange" if quality_score >= 80 else "red"},
                    'steps': [
                        {'range': [0, 80], 'color': "lightgray"},
                        {'range': [80, 90], 'color': "lightyellow"},
                        {'range': [90, 100], 'color': "lightgreen"}
                    ],
                    'threshold': {
                        'line': {'color': "red", 'width': 4},
                        'thickness': 0.75,
                        'value': 90
                    }
                }
            ))
            fig.update_layout(height=300)
            st.plotly_chart(fig, use_container_width=True)
            
            # Profil Rasa
            st.markdown("---")
            st.subheader("🎨 Profil Rasa")
            
            flavor_data = st.session_state.results['flavor_profile']
            for flavor, value in flavor_data.items():
                st.write(f"**{flavor}**: {value}%")
                st.progress(value / 100)
            
            # Rekomendasi
            st.markdown("---")
            st.subheader("💡 Rekomendasi")
            
            st.success(f"• Buang {st.session_state.results['defective_beans']} biji yang rusak")
            st.warning("• Pengeringan lebih lanjut diperlukan (24 jam)")
            
            grade = "Premium" if quality_score >= 90 else "Baik" if quality_score >= 80 else "Cukup"
            st.info(f"• Potensi grade {grade}")
            
            # Tombol Generate Report
            st.markdown("---")
            if st.button("📄 Buat Laporan", use_container_width=True):
                # Generate Word document
                word_buffer = generate_word_report(st.session_state.results)

                # Create download button
                st.download_button(
                    label="📥 Download Laporan Word",
                    data=word_buffer,
                    file_name=f'laporan_analisis_biji_kakao_{datetime.now().strftime("%Y%m%d_%H%M%S")}.docx',
                    mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                    use_container_width=True
                )
                st.success("✅ Laporan berhasil dibuat! Klik tombol di atas untuk download.")

# ===== MENU 2: DASHBOARD =====
elif menu == "📊 Dashboard":
    st.header("📊 Dashboard Analisis")
    
    # Metrics Cards
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        st.metric(
            "📦 Total Dipindai",
            st.session_state.dashboard_data['total_scanned'],
            "biji dianalisis"
        )
    
    with col2:
        good = st.session_state.dashboard_data['good_beans']
        total = st.session_state.dashboard_data['total_scanned']
        percentage = (good / total * 100) if total > 0 else 0
        st.metric(
            "✅ Biji Bagus",
            good,
            f"{percentage:.1f}% dari total"
        )
    
    with col3:
        defective = st.session_state.dashboard_data['defective_beans']
        percentage = (defective / total * 100) if total > 0 else 0
        st.metric(
            "❌ Biji Rusak",
            defective,
            f"{percentage:.1f}% dari total"
        )
    
    with col4:
        success_rate = (good / total * 100) if total > 0 else 0
        st.metric(
            "🎯 Tingkat Keberhasilan",
            f"{success_rate:.1f}%",
            "rasio kualitas"
        )
    
    st.markdown("---")
    
    # Grafik Visualisasi
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("📊 Distribusi Biji Kakao")
        if total > 0:
            fig = go.Figure(data=[go.Pie(
                labels=['Biji Bagus', 'Biji Rusak'],
                values=[good, defective],
                hole=.4,
                marker_colors=['#10b981', '#ef4444']
            )])
            fig.update_layout(height=300)
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("Belum ada data untuk ditampilkan")
    
    with col2:
        st.subheader("📈 Riwayat Kualitas")
        if st.session_state.dashboard_data['recent_scans']:
            scans_df = pd.DataFrame(st.session_state.dashboard_data['recent_scans'])
            fig = px.line(scans_df, y='quality', 
                         title='Tren Skor Kualitas',
                         labels={'quality': 'Skor Kualitas (%)', 'index': 'Scan ke-'})
            fig.update_traces(line_color='#92400e', line_width=3)
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("Belum ada data untuk ditampilkan")
    
    # Pemindaian Terbaru
    st.markdown("---")
    st.subheader("🕐 Pemindaian Terbaru")
    
    if st.session_state.dashboard_data['recent_scans']:
        for scan in st.session_state.dashboard_data['recent_scans']:
            with st.expander(f"📅 {scan['timestamp']} - Kualitas: {scan['quality']}%"):
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.metric("Total", scan['total'])
                with col2:
                    st.metric("Bagus", scan['good'])
                with col3:
                    st.metric("Rusak", scan['defective'])
    else:
        st.info("⚠️ Belum ada pemindaian. Mulai pindai biji kakao di menu Inspeksi Visual!")
        if st.button("🔍 Ke Inspeksi Visual"):
            st.rerun()

# ===== MENU 3: ANALISIS KIMIA =====
elif menu == "🧪 Analisis Kimia":
    st.header("🧪 Analisis Kimia")
    
    if 'results' in st.session_state:
        chemical = st.session_state.results['chemical']
        
        # Grid untuk chemical components
        col1, col2, col3 = st.columns(3)
        
        components = [
            ("Theobromine", chemical['Theobromine'], "1.0-1.5%", "🧪", "blue"),
            ("Kafein", chemical['Kafein'], "0.1-0.3%", "☕", "green"),
            ("Lemak", chemical['Lemak'], "48-55%", "🥜", "yellow"),
            ("Protein", chemical['Protein'], "10-15%", "💪", "purple"),
            ("pH", chemical['pH'], "5.0-5.8", "📊", "red"),
            ("Polifenol", chemical['Polifenol'], "5-8%", "🌿", "indigo")
        ]
        
        for i, (name, value, normal, emoji, color) in enumerate(components):
            with [col1, col2, col3][i % 3]:
                st.markdown(f"""
                <div style="background: linear-gradient(135deg, #{color}33 0%, #{color}11 100%);
                            padding: 1.5rem; border-radius: 10px; border: 2px solid #{color}55;
                            text-align: center; margin-bottom: 1rem;">
                    <div style="font-size: 2rem;">{emoji}</div>
                    <h3 style="margin: 0.5rem 0;">{name}</h3>
                    <div style="font-size: 2rem; font-weight: bold; color: #92400e;">{value}%</div>
                    <div style="font-size: 0.9rem; color: #666;">Normal: {normal}</div>
                </div>
                """, unsafe_allow_html=True)
        
        # Summary
        st.markdown("---")
        st.subheader("📋 Ringkasan Analisis Kimia")
        st.info("""
        **Analisis:** Sampel menunjukkan komposisi kimia yang baik dengan kadar theobromine dan kafein 
        yang seimbang. Kandungan lemak berada dalam kisaran optimal untuk produksi cokelat premium. 
        Tingkat pH menunjukkan proses fermentasi yang tepat.
        """)
        
    else:
        st.warning("⚠️ Belum ada data analisis. Silakan lakukan inspeksi visual terlebih dahulu.")
        if st.button("🔍 Ke Inspeksi Visual"):
            st.rerun()

# ===== MENU 4: KADAR AIR =====
elif menu == "💧 Kadar Air":
    st.header("💧 Analisis Kadar Air")

    if 'results' in st.session_state:
        moisture = st.session_state.results['moisture']

        # Main moisture display
        col1, col2 = st.columns([2, 1])

        with col1:
            st.subheader("📊 Tingkat Kelembaban")

            # Gauge chart untuk moisture level
            fig = go.Figure(go.Indicator(
                mode="gauge+number",
                value=moisture,
                domain={'x': [0, 1], 'y': [0, 1]},
                title={'text': "Kadar Air (%)", 'font': {'size': 24}},
                gauge={
                    'axis': {'range': [0, 15], 'tickwidth': 1},
                    'bar': {'color': "#1e40af" if moisture <= 7 else "#f59e0b" if moisture <= 9 else "#ef4444"},
                    'steps': [
                        {'range': [0, 7], 'color': "lightgreen"},
                        {'range': [7, 9], 'color': "lightyellow"},
                        {'range': [9, 15], 'color': "lightcoral"}
                    ],
                    'threshold': {
                        'line': {'color': "red", 'width': 4},
                        'thickness': 0.75,
                        'value': 9
                    }
                }
            ))
            fig.update_layout(height=300)
            st.plotly_chart(fig, use_container_width=True)

        with col2:
            st.subheader("📋 Status Kelembaban")

            # Status card
            if moisture <= 7:
                st.success("✅ **Optimal**\n\nKadar air dalam kisaran ideal untuk penyimpanan jangka panjang.")
            elif moisture <= 9:
                st.warning("⚠️ **Perlu Perhatian**\n\nKadar air cukup tinggi, segera lakukan pengeringan.")
            else:
                st.error("❌ **Terlalu Tinggi**\n\nKadar air berbahaya, risiko jamur dan fermentasi berlebih.")

            st.markdown("---")
            st.metric("💧 Kadar Air Saat Ini", f"{moisture}%")

        st.markdown("---")
        st.subheader("📈 Rekomendasi Pengeringan")

        # Drying recommendations based on moisture level
        if moisture <= 7:
            st.success("✅ **Kondisi Optimal**")
            st.info("• Kadar air sudah dalam kisaran aman\n• Simpan di tempat sejuk dan kering\n• Lakukan pengecekan berkala setiap 2 minggu")
        elif moisture <= 9:
            st.warning("⚠️ **Pengeringan Ringan Diperlukan**")
            st.info("• Lakukan pengeringan selama 12-24 jam\n• Suhu pengeringan: 40-50°C\n• Pastikan ventilasi yang baik\n• Monitor kadar air setiap 6 jam")
        else:
            st.error("🚨 **Pengeringan Darurat Diperlukan**")
            st.info("• Lakukan pengeringan segera selama 24-48 jam\n• Suhu pengeringan: 35-45°C\n• Gunakan kipas untuk sirkulasi udara\n• Monitor kadar air setiap 2-3 jam\n• Pisahkan biji yang terkontaminasi")

        # Drying progress simulation
        st.markdown("---")
        st.subheader("🔄 Simulasi Proses Pengeringan")

        if st.button("🚀 Mulai Simulasi Pengeringan", use_container_width=True):
            progress_bar = st.progress(0)
            status_text = st.empty()

            target_moisture = 7.0
            current_moisture = float(moisture)

            for i in range(101):
                # Simulate drying process (exponential decay)
                reduction = (current_moisture - target_moisture) * (1 - i/100) ** 2
                simulated_moisture = max(target_moisture, current_moisture - reduction)

                progress_bar.progress(i)
                status_text.text(f"⏳ Mengeringkan... Kadar air: {simulated_moisture:.1f}% (Target: {target_moisture}%)")

                import time
                time.sleep(0.05)

            progress_bar.progress(100)
            status_text.text(f"✅ Pengeringan selesai! Kadar air akhir: {target_moisture}%")

            st.success("🎉 Proses pengeringan berhasil disimulasikan!")
            st.balloons()

        # Additional moisture analysis
        st.markdown("---")
        st.subheader("📊 Analisis Detail Kadar Air")

        col1, col2 = st.columns(2)

        with col1:
            st.markdown("**Standar Industri:**")
            st.info("• Premium: ≤ 7%\n• Baik: 7-9%\n• Cukup: > 9%")

        with col2:
            st.markdown("**Risiko Berdasarkan Kadar Air:**")
            if moisture <= 7:
                st.success("• Risiko jamur: Rendah\n• Kualitas penyimpanan: Baik\n• Potensi fermentasi: Stabil")
            elif moisture <= 9:
                st.warning("• Risiko jamur: Sedang\n• Kualitas penyimpanan: Cukup\n• Potensi fermentasi: Waspada")
            else:
                st.error("• Risiko jamur: Tinggi\n• Kualitas penyimpanan: Buruk\n• Potensi fermentasi: Berbahaya")

    else:
        st.warning("⚠️ Belum ada data analisis. Silakan lakukan inspeksi visual terlebih dahulu.")
        if st.button("🔍 Ke Inspeksi Visual"):
            st.rerun()

# ===== MENU 5: PERKIRAAN BERAT =====
elif menu == "⚖️ Perkiraan Berat":
    st.header("⚖️ Perkiraan Berat Biji Kakao")

    # Initialize weight estimation data in session state
    if 'weight_estimates' not in st.session_state:
        st.session_state.weight_estimates = []

    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader("📝 Input Parameter")

        # Input form
        with st.form("weight_calculator"):
            st.markdown("**Parameter Biji Kakao:**")

            # Number of beans
            num_beans = st.number_input(
                "Jumlah Biji",
                min_value=1,
                max_value=10000,
                value=100,
                step=1,
                help="Masukkan jumlah biji kakao yang akan diperkirakan beratnya"
            )

            # Moisture content
            moisture_input = st.selectbox(
                "Sumber Kadar Air:",
                ["Dari Hasil Analisis", "Input Manual"],
                help="Pilih sumber data kadar air"
            )

            if moisture_input == "Dari Hasil Analisis":
                if 'results' in st.session_state:
                    moisture = st.session_state.results['moisture']
                    st.info(f"📊 Kadar air dari analisis: {moisture}%")
                else:
                    st.warning("⚠️ Belum ada hasil analisis. Silakan lakukan inspeksi visual terlebih dahulu.")
                    moisture = st.slider("Kadar Air Manual (%)", 3, 15, 7)
            else:
                moisture = st.slider("Kadar Air (%)", 3, 15, 7, help="Kadar air biji kakao")

            # Bean type
            bean_type = st.selectbox(
                "Tipe Biji:",
                ["Basah (Segar)", "Kering (Fermentasi)"],
                help="Pilih kondisi biji kakao"
            )

            # Calculate button
            calculate = st.form_submit_button("⚖️ Hitung Perkiraan Berat", use_container_width=True)

        if calculate:
            # Weight calculation logic
            # Base weight per bean (dry weight)
            base_weight_per_bean = 0.9  # grams (average dry weight)

            if bean_type == "Basah (Segar)":
                # Wet beans have higher moisture content
                # Weight increases with moisture
                moisture_factor = 1 + (moisture / 100) * 0.4  # Approximate moisture effect
                estimated_weight_per_bean = base_weight_per_bean * moisture_factor
            else:
                # Dry beans - adjust for remaining moisture
                moisture_factor = 1 + (moisture / 100) * 0.2  # Less moisture effect for dry beans
                estimated_weight_per_bean = base_weight_per_bean * moisture_factor

            total_estimated_weight = num_beans * estimated_weight_per_bean

            # Store result
            weight_result = {
                'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'num_beans': num_beans,
                'moisture': moisture,
                'bean_type': bean_type,
                'weight_per_bean': round(estimated_weight_per_bean, 3),
                'total_weight': round(total_estimated_weight, 2),
                'unit': 'gram'
            }

            st.session_state.weight_estimates.insert(0, weight_result)

            # Limit to last 10 estimates
            if len(st.session_state.weight_estimates) > 10:
                st.session_state.weight_estimates = st.session_state.weight_estimates[:10]

            st.success("✅ Perkiraan berat berhasil dihitung!")
            st.rerun()

    with col2:
        if st.session_state.weight_estimates:
            latest_estimate = st.session_state.weight_estimates[0]

            st.subheader("📊 Hasil Perkiraan")

            # Main result display
            col_a, col_b = st.columns(2)

            with col_a:
                st.metric(
                    "⚖️ Berat Total",
                    f"{latest_estimate['total_weight']} {latest_estimate['unit']}",
                    f"{latest_estimate['num_beans']} biji"
                )

            with col_b:
                st.metric(
                    "🫘 Berat per Biji",
                    f"{latest_estimate['weight_per_bean']} {latest_estimate['unit']}",
                    f"Kelembaban: {latest_estimate['moisture']}%"
                )

            # Weight breakdown
            st.markdown("---")
            st.subheader("📈 Breakdown Perhitungan")

            breakdown_data = {
                'Komponen': ['Berat Kering', 'Tambahan Air', 'Total per Biji'],
                'Berat (gram)': [
                    round(latest_estimate['weight_per_bean'] / (1 + latest_estimate['moisture']/100 * (0.4 if 'Basah' in latest_estimate['bean_type'] else 0.2)), 3),
                    round(latest_estimate['weight_per_bean'] - (latest_estimate['weight_per_bean'] / (1 + latest_estimate['moisture']/100 * (0.4 if 'Basah' in latest_estimate['bean_type'] else 0.2))), 3),
                    latest_estimate['weight_per_bean']
                ]
            }

            st.table(pd.DataFrame(breakdown_data))

            # Weight visualization
            st.markdown("---")
            st.subheader("📊 Visualisasi Berat")

            # Bar chart for weight components
            fig = px.bar(
                breakdown_data,
                x='Komponen',
                y='Berat (gram)',
                title='Komposisi Berat per Biji',
                color='Komponen',
                color_discrete_sequence=['#92400e', '#c2410c', '#92400e']
            )
            fig.update_layout(height=300)
            st.plotly_chart(fig, use_container_width=True)

            # Recommendations based on weight
            st.markdown("---")
            st.subheader("💡 Rekomendasi")

            if latest_estimate['bean_type'] == "Basah (Segar)":
                if latest_estimate['moisture'] > 9:
                    st.warning("⚠️ **Perlu Pengeringan Segera**")
                    st.info("• Biji masih terlalu basah\n• Lakukan pengeringan untuk mengurangi berat air\n• Target kadar air: 7-8%")
                elif latest_estimate['moisture'] > 7:
                    st.info("📋 **Pengeringan Ringan**")
                    st.info("• Lakukan pengeringan selama 12-24 jam\n• Monitor berat berkala\n• Pastikan ventilasi yang baik")
                else:
                    st.success("✅ **Kondisi Optimal**")
                    st.info("• Berat biji dalam kisaran normal\n• Siap untuk proses fermentasi\n• Simpan di tempat sejuk")
            else:
                if latest_estimate['weight_per_bean'] < 0.8:
                    st.warning("⚠️ **Berat Terlalu Rendah**")
                    st.info("• Kemungkinan biji terlalu kering\n• Periksa proses pengeringan\n• Risiko kualitas berkurang")
                elif latest_estimate['weight_per_bean'] > 1.1:
                    st.info("📋 **Berat Normal**")
                    st.info("• Berat biji dalam kisaran baik\n• Kualitas fermentasi baik\n• Siap untuk pengolahan")
                else:
                    st.success("✅ **Berat Optimal**")
                    st.info("• Berat biji sangat baik\n• Kualitas premium\n• Potensi hasil tinggi")

        else:
            st.info("⚠️ Belum ada perkiraan berat. Silakan isi parameter di sebelah kiri.")

    # History of weight estimates
    if st.session_state.weight_estimates:
        st.markdown("---")
        st.subheader("📋 Riwayat Perkiraan Berat")

        # Display recent estimates
        for i, estimate in enumerate(st.session_state.weight_estimates[:5]):  # Show last 5
            with st.expander(f"⚖️ {estimate['timestamp']} - {estimate['total_weight']}g ({estimate['num_beans']} biji)"):
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.metric("Jumlah Biji", estimate['num_beans'])
                with col2:
                    st.metric("Berat Total", f"{estimate['total_weight']}g")
                with col3:
                    st.metric("Berat per Biji", f"{estimate['weight_per_bean']}g")

                st.write(f"**Tipe:** {estimate['bean_type']} | **Kelembaban:** {estimate['moisture']}%")

# ===== MENU 6: PERKIRAAN HARGA JUAL =====
elif menu == "💰 Perkiraan Harga Jual":
    st.header("💰 Perkiraan Harga Jual Biji Kakao Kering")

    # Initialize price estimation data in session state
    if 'price_estimates' not in st.session_state:
        st.session_state.price_estimates = []

    # Price calculation constants (defined globally for the menu)
    base_prices = {
        "Premium": 35000,  # IDR per kg
        "Baik": 28000,     # IDR per kg
        "Cukup": 20000     # IDR per kg
    }

    location_multipliers = {
        "Lokal (Desa Pansor)": 0.8,  # Lower price in rural areas
        "Kabupaten": 0.9,
        "Provinsi": 1.0,
        "Nasional": 1.2  # Higher price for national market
    }

    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader("📝 Input Parameter Penjualan")

        # Input form
        with st.form("price_calculator"):
            st.markdown("**Parameter Biji Kakao Kering:**")

            # Weight input
            weight_input = st.selectbox(
                "Sumber Data Berat:",
                ["Dari Perkiraan Berat", "Input Manual"],
                help="Pilih sumber data berat biji kakao"
            )

            if weight_input == "Dari Perkiraan Berat":
                if 'weight_estimates' in st.session_state and st.session_state.weight_estimates:
                    weight = st.session_state.weight_estimates[0]['total_weight']
                    st.info(f"📊 Berat dari perkiraan: {weight} gram")
                else:
                    st.warning("⚠️ Belum ada data perkiraan berat. Silakan lakukan perkiraan berat terlebih dahulu.")
                    weight = st.number_input("Berat Manual (gram)", min_value=1.0, max_value=10000.0, value=100.0, step=0.1)
            else:
                weight = st.number_input("Berat Total (gram)", min_value=1.0, max_value=10000.0, value=100.0, step=0.1, help="Berat total biji kakao kering dalam gram")

            # Quality grade
            quality_input = st.selectbox(
                "Sumber Grade Kualitas:",
                ["Dari Hasil Analisis", "Input Manual"],
                help="Pilih sumber data kualitas biji kakao"
            )

            if quality_input == "Dari Hasil Analisis":
                if 'results' in st.session_state:
                    quality_score = st.session_state.results['quality_score']
                    grade = "Premium" if quality_score >= 90 else "Baik" if quality_score >= 80 else "Cukup"
                    st.info(f"📊 Grade dari analisis: {grade} (Skor: {quality_score}%)")
                else:
                    st.warning("⚠️ Belum ada hasil analisis. Silakan lakukan inspeksi visual terlebih dahulu.")
                    grade = st.selectbox("Grade Manual:", ["Premium", "Baik", "Cukup"], index=1)
            else:
                grade = st.selectbox("Grade Kualitas:", ["Premium", "Baik", "Cukup"], index=1, help="Grade kualitas biji kakao")

            # Market location
            location = st.selectbox(
                "Lokasi Pasar:",
                ["Lokal (Desa Pansor)", "Kabupaten", "Provinsi", "Nasional"],
                help="Pilih lokasi pasar penjualan"
            )

            # Calculate button
            calculate_price = st.form_submit_button("💰 Hitung Perkiraan Harga", use_container_width=True)

        if calculate_price:
            # Price calculation logic based on Indonesian cocoa market (2024 prices)

            # Get base price for grade
            base_price_per_kg = base_prices[grade]

            # Apply location multiplier
            adjusted_price_per_kg = base_price_per_kg * location_multipliers[location]

            # Calculate total price (weight is in grams, convert to kg)
            weight_kg = weight / 1000
            total_price = weight_kg * adjusted_price_per_kg

            # Store result
            price_result = {
                'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'weight_grams': weight,
                'weight_kg': round(weight_kg, 3),
                'grade': grade,
                'location': location,
                'price_per_kg': round(adjusted_price_per_kg, 0),
                'total_price': round(total_price, 0),
                'currency': 'IDR'
            }

            st.session_state.price_estimates.insert(0, price_result)

            # Limit to last 10 estimates
            if len(st.session_state.price_estimates) > 10:
                st.session_state.price_estimates = st.session_state.price_estimates[:10]

            st.success("✅ Perkiraan harga berhasil dihitung!")
            st.rerun()

    with col2:
        if st.session_state.price_estimates:
            latest_estimate = st.session_state.price_estimates[0]

            st.subheader("📊 Hasil Perkiraan Harga")

            # Main result display
            col_a, col_b = st.columns(2)

            with col_a:
                st.metric(
                    "💰 Harga Total",
                    f"Rp {latest_estimate['total_price']:,}",
                    f"{latest_estimate['weight_kg']} kg"
                )

            with col_b:
                st.metric(
                    "📈 Harga per Kg",
                    f"Rp {latest_estimate['price_per_kg']:,}",
                    f"Grade: {latest_estimate['grade']}"
                )

            # Price breakdown
            st.markdown("---")
            st.subheader("📈 Breakdown Perhitungan")

            breakdown_data = {
                'Komponen': ['Harga Base Grade', 'Multiplikator Lokasi', 'Harga Final per Kg'],
                'Harga (IDR)': [
                    base_prices[latest_estimate['grade']],
                    f"{location_multipliers[latest_estimate['location']]}x",
                    latest_estimate['price_per_kg']
                ]
            }

            st.table(pd.DataFrame(breakdown_data))

            # Price visualization
            st.markdown("---")
            st.subheader("📊 Visualisasi Harga")

            # Bar chart for price components
            fig = px.bar(
                {
                    'Komponen': ['Harga Base', 'Harga Final'],
                    'Harga (IDR)': [base_prices[latest_estimate['grade']], latest_estimate['price_per_kg']]
                },
                x='Komponen',
                y='Harga (IDR)',
                title='Perbandingan Harga per Kg',
                color='Komponen',
                color_discrete_sequence=['#92400e', '#10b981']
            )
            fig.update_layout(height=300)
            st.plotly_chart(fig, use_container_width=True)

            # Market insights and recommendations
            st.markdown("---")
            st.subheader("💡 Rekomendasi & Insight Pasar")

            if latest_estimate['grade'] == "Premium":
                st.success("✅ **Grade Premium - Harga Optimal**")
                st.info("• Biji kakao premium memiliki nilai jual tinggi\n• Cocok untuk pasar ekspor atau produk cokelat premium\n• Pertimbangkan kemitraan dengan pembeli besar")
            elif latest_estimate['grade'] == "Baik":
                st.info("📋 **Grade Baik - Harga Stabil**")
                st.info("• Harga kompetitif untuk pasar lokal\n• Sesuai untuk pengolahan cokelat komersial\n• Pertimbangkan penjualan dalam jumlah besar")
            else:
                st.warning("⚠️ **Grade Cukup - Optimalkan Nilai**")
                st.info("• Fokus pada peningkatan kualitas untuk harga lebih baik\n• Cocok untuk pasar lokal dengan harga terjangkau\n• Pertimbangkan pencampuran dengan grade lebih tinggi")

            # Market comparison
            st.markdown("---")
            st.subheader("📊 Perbandingan Harga Pasar")

            market_comparison = {
                'Lokasi': ['Lokal (Desa Pansor)', 'Kabupaten', 'Provinsi', 'Nasional'],
                'Harga Premium (IDR/kg)': [
                    round(base_prices['Premium'] * location_multipliers['Lokal (Desa Pansor)']),
                    round(base_prices['Premium'] * location_multipliers['Kabupaten']),
                    round(base_prices['Premium'] * location_multipliers['Provinsi']),
                    round(base_prices['Premium'] * location_multipliers['Nasional'])
                ],
                'Harga Baik (IDR/kg)': [
                    round(base_prices['Baik'] * location_multipliers['Lokal (Desa Pansor)']),
                    round(base_prices['Baik'] * location_multipliers['Kabupaten']),
                    round(base_prices['Baik'] * location_multipliers['Provinsi']),
                    round(base_prices['Baik'] * location_multipliers['Nasional'])
                ]
            }

            st.table(pd.DataFrame(market_comparison))

            # Additional tips
            st.markdown("---")
            st.subheader("🎯 Tips Pemasaran")

            st.info("""
            **Strategi Penjualan:**
            • **Musim Panen**: Harga cenderung lebih tinggi saat musim panen puncak
            • **Kualitas Konsisten**: Pertahankan kualitas untuk membangun reputasi
            • **Kemitraan**: Bangun hubungan jangka panjang dengan pembeli
            • **Diversifikasi**: Jual langsung ke konsumen atau melalui koperasi
            • **Sertifikasi**: Pertimbangkan sertifikasi organik untuk nilai tambah
            """)

        else:
            st.info("⚠️ Belum ada perkiraan harga. Silakan isi parameter di sebelah kiri.")

    # History of price estimates
    if st.session_state.price_estimates:
        st.markdown("---")
        st.subheader("📋 Riwayat Perkiraan Harga")

        # Display recent estimates
        for i, estimate in enumerate(st.session_state.price_estimates[:5]):  # Show last 5
            with st.expander(f"💰 {estimate['timestamp']} - Rp {estimate['total_price']:,} ({estimate['weight_kg']} kg)"):
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.metric("Berat", f"{estimate['weight_kg']} kg")
                with col2:
                    st.metric("Harga per Kg", f"Rp {estimate['price_per_kg']:,}")
                with col3:
                    st.metric("Total", f"Rp {estimate['total_price']:,}")

                st.write(f"**Grade:** {estimate['grade']} | **Lokasi:** {estimate['location']}")

# ===== MENU 7: KLASIFIKASI KUALITAS =====
elif menu == "📋 Klasifikasi Kualitas":
    st.header("📋 Klasifikasi Kualitas Biji Kakao")

    # Initialize quality classification data in session state
    if 'quality_classifications' not in st.session_state:
        st.session_state.quality_classifications = []

    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader("📝 Input Klasifikasi")

        # Input form
        with st.form("quality_classifier"):
            st.markdown("**Parameter Klasifikasi Biji Kakao:**")

            # Classification method
            classification_method = st.selectbox(
                "Metode Klasifikasi:",
                ["Input Manual", "Simulasi Otomatis"],
                help="Pilih metode klasifikasi biji kakao"
            )

            if classification_method == "Input Manual":
                st.markdown("**Masukkan jumlah biji untuk setiap kategori:**")

                good_beans = st.number_input(
                    "🟢 Biji Bagus",
                    min_value=0,
                    max_value=10000,
                    value=70,
                    step=1,
                    help="Jumlah biji kakao yang berkualitas baik"
                )

                bad_beans = st.number_input(
                    "🔴 Biji Buruk",
                    min_value=0,
                    max_value=10000,
                    value=10,
                    step=1,
                    help="Jumlah biji kakao yang berkualitas buruk"
                )

                damaged_beans = st.number_input(
                    "💔 Biji Rusak",
                    min_value=0,
                    max_value=10000,
                    value=8,
                    step=1,
                    help="Jumlah biji kakao yang rusak"
                )

                half_dry_beans = st.number_input(
                    "🌤️ Biji Setengah Kering",
                    min_value=0,
                    max_value=10000,
                    value=5,
                    step=1,
                    help="Jumlah biji kakao yang setengah kering"
                )

                dry_beans = st.number_input(
                    "☀️ Biji Kering",
                    min_value=0,
                    max_value=10000,
                    value=5,
                    step=1,
                    help="Jumlah biji kakao yang kering"
                )

                wet_beans = st.number_input(
                    "💧 Biji Basah",
                    min_value=0,
                    max_value=10000,
                    value=2,
                    step=1,
                    help="Jumlah biji kakao yang basah"
                )

            else:  # Simulasi Otomatis
                total_beans_sim = st.number_input(
                    "Total Biji untuk Klasifikasi",
                    min_value=10,
                    max_value=10000,
                    value=100,
                    step=1,
                    help="Total jumlah biji kakao yang akan diklasifikasikan"
                )

                # Simulate classification
                good_beans = int(total_beans_sim * random.uniform(0.6, 0.8))
                bad_beans = int(total_beans_sim * random.uniform(0.05, 0.15))
                damaged_beans = int(total_beans_sim * random.uniform(0.03, 0.1))
                half_dry_beans = int(total_beans_sim * random.uniform(0.02, 0.08))
                dry_beans = int(total_beans_sim * random.uniform(0.02, 0.08))
                wet_beans = total_beans_sim - good_beans - bad_beans - damaged_beans - half_dry_beans - dry_beans

                st.info(f"📊 Simulasi klasifikasi untuk {total_beans_sim} biji akan dilakukan")

            # Classify button
            classify = st.form_submit_button("📋 Lakukan Klasifikasi", use_container_width=True)

        if classify:
            # Calculate totals and percentages
            total_classified = good_beans + bad_beans + damaged_beans + half_dry_beans + dry_beans + wet_beans

            classification_result = {
                'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'method': classification_method,
                'total_beans': total_classified,
                'categories': {
                    'Biji Bagus': {'count': good_beans, 'percentage': round((good_beans/total_classified)*100, 1) if total_classified > 0 else 0},
                    'Biji Buruk': {'count': bad_beans, 'percentage': round((bad_beans/total_classified)*100, 1) if total_classified > 0 else 0},
                    'Biji Rusak': {'count': damaged_beans, 'percentage': round((damaged_beans/total_classified)*100, 1) if total_classified > 0 else 0},
                    'Biji Setengah Kering': {'count': half_dry_beans, 'percentage': round((half_dry_beans/total_classified)*100, 1) if total_classified > 0 else 0},
                    'Biji Kering': {'count': dry_beans, 'percentage': round((dry_beans/total_classified)*100, 1) if total_classified > 0 else 0},
                    'Biji Basah': {'count': wet_beans, 'percentage': round((wet_beans/total_classified)*100, 1) if total_classified > 0 else 0}
                },
                'quality_score': round((good_beans/total_classified)*100, 1) if total_classified > 0 else 0,
                'defect_rate': round(((bad_beans + damaged_beans)/total_classified)*100, 1) if total_classified > 0 else 0
            }

            st.session_state.quality_classifications.insert(0, classification_result)

            # Limit to last 10 classifications
            if len(st.session_state.quality_classifications) > 10:
                st.session_state.quality_classifications = st.session_state.quality_classifications[:10]

            st.success("✅ Klasifikasi kualitas berhasil dilakukan!")
            st.rerun()

    with col2:
        if st.session_state.quality_classifications:
            latest_classification = st.session_state.quality_classifications[0]

            st.subheader("📊 Hasil Klasifikasi")

            # Main metrics
            col_a, col_b, col_c = st.columns(3)

            with col_a:
                st.metric(
                    "📦 Total Biji",
                    latest_classification['total_beans'],
                    "biji diklasifikasikan"
                )

            with col_b:
                st.metric(
                    "⭐ Skor Kualitas",
                    f"{latest_classification['quality_score']}%",
                    "biji bagus"
                )

            with col_c:
                st.metric(
                    "⚠️ Tingkat Cacat",
                    f"{latest_classification['defect_rate']}%",
                    "biji cacat/rusak"
                )

            # Classification table
            st.markdown("---")
            st.subheader("📋 Tabel Klasifikasi Kualitas")

            # Prepare data for table
            table_data = []
            for category, data in latest_classification['categories'].items():
                table_data.append({
                    'Kategori': category,
                    'Jumlah Biji': data['count'],
                    'Persentase (%)': data['percentage']
                })

            classification_df = pd.DataFrame(table_data)
            st.table(classification_df)

            # Quality visualization
            st.markdown("---")
            st.subheader("📊 Visualisasi Klasifikasi")

            # Pie chart for quality distribution
            fig = px.pie(
                classification_df,
                values='Jumlah Biji',
                names='Kategori',
                title='Distribusi Kualitas Biji Kakao',
                color_discrete_sequence=['#10b981', '#ef4444', '#f59e0b', '#8b5cf6', '#06b6d4', '#84cc16']
            )
            fig.update_layout(height=400)
            st.plotly_chart(fig, use_container_width=True)

            # Bar chart for percentages
            fig2 = px.bar(
                classification_df,
                x='Kategori',
                y='Persentase (%)',
                title='Persentase Klasifikasi Kualitas',
                color='Kategori',
                color_discrete_sequence=['#10b981', '#ef4444', '#f59e0b', '#8b5cf6', '#06b6d4', '#84cc16']
            )
            fig2.update_layout(height=300)
            st.plotly_chart(fig2, use_container_width=True)

            # Recommendations based on classification
            st.markdown("---")
            st.subheader("💡 Rekomendasi Berdasarkan Klasifikasi")

            quality_score = latest_classification['quality_score']
            defect_rate = latest_classification['defect_rate']

            if quality_score >= 80:
                st.success("✅ **Kualitas Premium**")
                st.info("• Kualitas biji sangat baik\n• Cocok untuk pasar ekspor\n• Potensi harga jual tinggi\n• Lanjutkan praktik budidaya yang baik")
            elif quality_score >= 70:
                st.info("📋 **Kualitas Baik**")
                st.info("• Kualitas biji cukup baik\n• Sesuai untuk pasar lokal\n• Perbaiki penanganan pasca panen untuk meningkatkan kualitas")
            else:
                st.warning("⚠️ **Perlu Perbaikan**")
                st.info("• Kualitas biji perlu ditingkatkan\n• Periksa proses fermentasi dan pengeringan\n• Kurangi biji cacat melalui sortir yang lebih baik")

            # Specific recommendations for each category
            st.markdown("**Rekomendasi Per Kategori:**")
            recommendations = []

            if latest_classification['categories']['Biji Buruk']['count'] > 0:
                recommendations.append(f"• Buang {latest_classification['categories']['Biji Buruk']['count']} biji buruk")
            if latest_classification['categories']['Biji Rusak']['count'] > 0:
                recommendations.append(f"• Pisahkan {latest_classification['categories']['Biji Rusak']['count']} biji rusak")
            if latest_classification['categories']['Biji Basah']['count'] > 0:
                recommendations.append(f"• Lakukan pengeringan untuk {latest_classification['categories']['Biji Basah']['count']} biji basah")
            if latest_classification['categories']['Biji Setengah Kering']['count'] > 0:
                recommendations.append(f"• Selesaikan pengeringan {latest_classification['categories']['Biji Setengah Kering']['count']} biji setengah kering")

            if recommendations:
                for rec in recommendations:
                    st.info(rec)
            else:
                st.success("• Semua biji dalam kondisi baik!")

            # Download options
            st.markdown("---")
            st.subheader("📥 Download Laporan")

            # Generate Word report for quality classification
            if st.button("📄 Buat Laporan Klasifikasi Word", use_container_width=True):
                # Generate Word document
                doc = Document()
                doc.add_heading('Laporan Klasifikasi Kualitas Biji Kakao', 0)

                # Informasi umum
                doc.add_heading('Informasi Klasifikasi', level=1)
                doc.add_paragraph(f'Tanggal: {latest_classification["timestamp"]}')
                doc.add_paragraph(f'Metode: {latest_classification["method"]}')
                doc.add_paragraph(f'Total Biji: {latest_classification["total_beans"]}')

                # Ringkasan
                doc.add_heading('Ringkasan Kualitas', level=1)
                doc.add_paragraph(f'Skor Kualitas: {latest_classification["quality_score"]}%')
                doc.add_paragraph(f'Tingkat Cacat: {latest_classification["defect_rate"]}%')

                # Tabel klasifikasi
                doc.add_heading('Detail Klasifikasi', level=1)
                table = doc.add_table(rows=1, cols=3)
                table.style = 'Table Grid'

                # Header row
                header_cells = table.rows[0].cells
                header_cells[0].text = 'Kategori'
                header_cells[1].text = 'Jumlah Biji'
                header_cells[2].text = 'Persentase (%)'

                # Data rows
                for category, data in latest_classification['categories'].items():
                    row_cells = table.add_row().cells
                    row_cells[0].text = category
                    row_cells[1].text = str(data['count'])
                    row_cells[2].text = f"{data['percentage']}%"

                # Rekomendasi
                doc.add_heading('Rekomendasi', level=1)
                if quality_score >= 80:
                    doc.add_paragraph('Kualitas biji sangat baik. Lanjutkan praktik budidaya yang baik.')
                elif quality_score >= 70:
                    doc.add_paragraph('Kualitas biji cukup baik. Perbaiki penanganan pasca panen.')
                else:
                    doc.add_paragraph('Kualitas biji perlu ditingkatkan. Periksa proses fermentasi dan pengeringan.')

                # Simpan ke BytesIO
                buffer = BytesIO()
                doc.save(buffer)
                buffer.seek(0)

                # Create download button
                st.download_button(
                    label="📥 Download Laporan Word",
                    data=buffer,
                    file_name=f'laporan_klasifikasi_kualitas_{datetime.now().strftime("%Y%m%d_%H%M%S")}.docx',
                    mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                    use_container_width=True
                )
                st.success("✅ Laporan klasifikasi berhasil dibuat! Klik tombol di atas untuk download.")

        else:
            st.info("⚠️ Belum ada klasifikasi kualitas. Silakan isi parameter di sebelah kiri.")

    # History of quality classifications
    if st.session_state.quality_classifications:
        st.markdown("---")
        st.subheader("📋 Riwayat Klasifikasi Kualitas")

        # Display recent classifications
        for i, classification in enumerate(st.session_state.quality_classifications[:5]):  # Show last 5
            with st.expander(f"📋 {classification['timestamp']} - Kualitas: {classification['quality_score']}% ({classification['total_beans']} biji)"):
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.metric("Total Biji", classification['total_beans'])
                with col2:
                    st.metric("Skor Kualitas", f"{classification['quality_score']}%")
                with col3:
                    st.metric("Tingkat Cacat", f"{classification['defect_rate']}%")

                st.write(f"**Metode:** {classification['method']}")

                # Mini table for the expander
                mini_table_data = []
                for category, data in classification['categories'].items():
                    mini_table_data.append({
                        'Kategori': category,
                        'Jumlah': data['count'],
                        '%': data['percentage']
                    })
                st.table(pd.DataFrame(mini_table_data))

# ===== MENU 8: ANALISIS FUZZY =====
elif menu == "🤖 Analisis Fuzzy":
    st.header("🤖 Analisis Otomatis dengan Logika Fuzzy")

    # Display fuzzy library status
    if FUZZY_AVAILABLE:
        st.success("✅ **Scikit-Fuzzy tersedia** - Menggunakan implementasi fuzzy logic profesional")
    else:
        st.warning("⚠️ **Scikit-Fuzzy tidak tersedia** - Menggunakan implementasi sederhana sebagai fallback")

    # Initialize fuzzy analysis data in session state
    if 'fuzzy_analyses' not in st.session_state:
        st.session_state.fuzzy_analyses = []

    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader("📝 Input Parameter Analisis")

        # Input form
        with st.form("fuzzy_analyzer"):
            st.markdown("**Parameter Biji Kakao dengan Bobot:**")

            # Moisture (30% weight)
            moisture = st.slider(
                "💧 Kadar Air (%) - Bobot 30%",
                min_value=0.0,
                max_value=20.0,
                value=7.0,
                step=0.1,
                help="Kadar air biji kakao (0-20%)"
            )

            # Specific Gravity (25% weight)
            specific_gravity = st.slider(
                "⚖️ Berat Jenis - Bobot 25%",
                min_value=1.0,
                max_value=1.3,
                value=1.2,
                step=0.01,
                help="Berat jenis biji kakao (1.0-1.3)"
            )

            # Size (20% weight)
            size = st.slider(
                "📏 Ukuran Biji (mm) - Bobot 20%",
                min_value=10.0,
                max_value=30.0,
                value=20.0,
                step=0.5,
                help="Ukuran biji kakao dalam mm (10-30mm)"
            )

            # Defects (15% weight)
            defects = st.slider(
                "⚠️ Tingkat Cacat (%) - Bobot 15%",
                min_value=0.0,
                max_value=50.0,
                value=5.0,
                step=0.1,
                help="Persentase biji cacat (0-50%)"
            )

            # Fermentation (10% weight)
            fermentation = st.slider(
                "🧫 Tingkat Fermentasi (%) - Bobot 10%",
                min_value=0.0,
                max_value=100.0,
                value=85.0,
                step=1.0,
                help="Tingkat fermentasi biji (0-100%)"
            )

            # Analyze button
            analyze_fuzzy = st.form_submit_button("🤖 Lakukan Analisis Fuzzy", use_container_width=True)

        if analyze_fuzzy:
            if FUZZY_AVAILABLE:
                # Professional Fuzzy Logic Implementation using scikit-fuzzy
                try:
                    # Define fuzzy variables (Antecedents)
                    moisture_level = ctrl.Antecedent(np.arange(0, 21, 1), 'moisture')
                    sg_level = ctrl.Antecedent(np.arange(1.0, 1.31, 0.01), 'specific_gravity')
                    size_level = ctrl.Antecedent(np.arange(10, 31, 1), 'size')
                    defects_level = ctrl.Antecedent(np.arange(0, 51, 1), 'defects')
                    ferm_level = ctrl.Antecedent(np.arange(0, 101, 1), 'fermentation')

                    # Define fuzzy output (Consequent)
                    quality = ctrl.Consequent(np.arange(0, 101, 1), 'quality')

                    # Define membership functions for inputs
                    # Moisture: Low (0-7), Medium (4-12), High (8-20)
                    moisture_level['low'] = fuzz.trimf(moisture_level.universe, [0, 0, 7])
                    moisture_level['medium'] = fuzz.trimf(moisture_level.universe, [4, 8, 12])
                    moisture_level['high'] = fuzz.trimf(moisture_level.universe, [8, 20, 20])

                    # Specific Gravity: Low (1.0-1.15), Medium (1.1-1.25), High (1.2-1.3)
                    sg_level['low'] = fuzz.trimf(sg_level.universe, [1.0, 1.0, 1.15])
                    sg_level['medium'] = fuzz.trimf(sg_level.universe, [1.1, 1.2, 1.25])
                    sg_level['high'] = fuzz.trimf(sg_level.universe, [1.2, 1.3, 1.3])

                    # Size: Small (10-18), Medium (15-25), Large (20-30)
                    size_level['small'] = fuzz.trimf(size_level.universe, [10, 10, 18])
                    size_level['medium'] = fuzz.trimf(size_level.universe, [15, 20, 25])
                    size_level['large'] = fuzz.trimf(size_level.universe, [20, 30, 30])

                    # Defects: Low (0-10), Medium (5-25), High (20-50)
                    defects_level['low'] = fuzz.trimf(defects_level.universe, [0, 0, 10])
                    defects_level['medium'] = fuzz.trimf(defects_level.universe, [5, 15, 25])
                    defects_level['high'] = fuzz.trimf(defects_level.universe, [20, 50, 50])

                    # Fermentation: Low (0-40), Medium (30-80), High (70-100)
                    ferm_level['low'] = fuzz.trimf(ferm_level.universe, [0, 0, 40])
                    ferm_level['medium'] = fuzz.trimf(ferm_level.universe, [30, 60, 80])
                    ferm_level['high'] = fuzz.trimf(ferm_level.universe, [70, 100, 100])

                    # Quality output: Low (0-40), Medium (30-75), High (60-100)
                    quality['low'] = fuzz.trimf(quality.universe, [0, 0, 40])
                    quality['medium'] = fuzz.trimf(quality.universe, [30, 50, 75])
                    quality['high'] = fuzz.trimf(quality.universe, [60, 100, 100])

                    # Define fuzzy rules with weights
                    rules = []

                    # Rule 1: Optimal conditions (High quality) - Weight: 0.4
                    rule1 = ctrl.Rule(
                        moisture_level['low'] & sg_level['high'] & size_level['large'] &
                        defects_level['low'] & ferm_level['high'],
                        quality['high']
                    )
                    rules.append(('Rule 1: Kondisi optimal', rule1))

                    # Rule 2: Average conditions (Medium quality) - Weight: 0.3
                    rule2 = ctrl.Rule(
                        moisture_level['medium'] & sg_level['medium'] & size_level['medium'] &
                        defects_level['medium'] & ferm_level['medium'],
                        quality['medium']
                    )
                    rules.append(('Rule 2: Kondisi rata-rata', rule2))

                    # Rule 3: Poor conditions (Low quality) - Weight: 0.3
                    rule3 = ctrl.Rule(
                        moisture_level['high'] | sg_level['low'] | size_level['small'] |
                        defects_level['high'] | ferm_level['low'],
                        quality['low']
                    )
                    rules.append(('Rule 3: Kondisi buruk', rule3))

                    # Rule 4: Good moisture and fermentation (High-medium quality)
                    rule4 = ctrl.Rule(
                        moisture_level['low'] & ferm_level['high'] &
                        (sg_level['medium'] | sg_level['high']) &
                        (size_level['medium'] | size_level['large']) &
                        defects_level['low'],
                        quality['high']
                    )
                    rules.append(('Rule 4: Kadar air & fermentasi baik', rule4))

                    # Create control system
                    quality_ctrl = ctrl.ControlSystem(rules)
                    quality_sim = ctrl.ControlSystemSimulation(quality_ctrl)

                    # Input values
                    quality_sim.input['moisture'] = moisture
                    quality_sim.input['specific_gravity'] = specific_gravity
                    quality_sim.input['size'] = size
                    quality_sim.input['defects'] = defects
                    quality_sim.input['fermentation'] = fermentation

                    # Compute result
                    quality_sim.compute()
                    quality_score = quality_sim.output['quality']

                    # Get membership values for display
                    moisture_membership = {
                        'low': fuzz.interp_membership(moisture_level.universe, moisture_level['low'].mf, moisture),
                        'medium': fuzz.interp_membership(moisture_level.universe, moisture_level['medium'].mf, moisture),
                        'high': fuzz.interp_membership(moisture_level.universe, moisture_level['high'].mf, moisture)
                    }

                    sg_membership = {
                        'low': fuzz.interp_membership(sg_level.universe, sg_level['low'].mf, specific_gravity),
                        'medium': fuzz.interp_membership(sg_level.universe, sg_level['medium'].mf, specific_gravity),
                        'high': fuzz.interp_membership(sg_level.universe, sg_level['high'].mf, specific_gravity)
                    }

                    size_membership = {
                        'low': fuzz.interp_membership(size_level.universe, size_level['small'].mf, size),
                        'medium': fuzz.interp_membership(size_level.universe, size_level['medium'].mf, size),
                        'high': fuzz.interp_membership(size_level.universe, size_level['large'].mf, size)
                    }

                    defects_membership = {
                        'low': fuzz.interp_membership(defects_level.universe, defects_level['low'].mf, defects),
                        'medium': fuzz.interp_membership(defects_level.universe, defects_level['medium'].mf, defects),
                        'high': fuzz.interp_membership(defects_level.universe, defects_level['high'].mf, defects)
                    }

                    ferm_membership = {
                        'low': fuzz.interp_membership(ferm_level.universe, ferm_level['low'].mf, fermentation),
                        'medium': fuzz.interp_membership(ferm_level.universe, ferm_level['medium'].mf, fermentation),
                        'high': fuzz.interp_membership(ferm_level.universe, ferm_level['high'].mf, fermentation)
                    }

                    # Calculate rule strengths for display
                    rule_details = []
                    for rule_name, rule in rules:
                        # Simplified rule strength calculation
                        rule_strength = 0.5  # Placeholder - actual calculation would be complex
                        rule_details.append((rule_name, rule_strength, 0))  # Quality placeholder

                except Exception as e:
                    st.error(f"❌ Error dalam implementasi scikit-fuzzy: {str(e)}")
                    st.info("🔄 Beralih ke implementasi sederhana...")
                    FUZZY_AVAILABLE = False  # Force fallback

            if not FUZZY_AVAILABLE:
                # Simple Fuzzy Inference System implementation (fallback)
                def fuzzy_membership(value, low_range, medium_range, high_range):
                    """Calculate fuzzy membership values for low, medium, high"""
                    low = max(0, min(1, (low_range[1] - value) / (low_range[1] - low_range[0]) if value <= low_range[1] else 0))
                    medium = max(0, min(1, (value - medium_range[0]) / (medium_range[1] - medium_range[0]) if medium_range[0] <= value <= medium_range[1] else
                                        (medium_range[2] - value) / (medium_range[2] - medium_range[1]) if medium_range[1] < value <= medium_range[2] else 0))
                    high = max(0, min(1, (value - high_range[0]) / (high_range[1] - high_range[0]) if value >= high_range[0] else 0))
                    return {'low': low, 'medium': medium, 'high': high}

                # Define fuzzy ranges for each parameter
                moisture_membership = fuzzy_membership(moisture, (0, 7), (4, 8, 12), (8, 20))
                sg_membership = fuzzy_membership(specific_gravity, (1.0, 1.15), (1.1, 1.2, 1.25), (1.2, 1.3))
                size_membership = fuzzy_membership(size, (10, 18), (15, 20, 25), (20, 30))
                defects_membership = fuzzy_membership(defects, (0, 10), (5, 15, 25), (20, 50))
                ferm_membership = fuzzy_membership(fermentation, (0, 40), (30, 60, 80), (70, 100))

                # Fuzzy rules and inference
                # Each rule outputs a quality level (0-100)
                rule_details = []

                # Rule 1: If moisture low AND sg high AND size large AND defects low AND ferm high THEN quality high (90-100)
                rule1_strength = min(moisture_membership['low'], sg_membership['high'], size_membership['high'],
                                   defects_membership['low'], ferm_membership['high'])
                rule_details.append(('Rule 1: Optimal conditions', rule1_strength, 95))

                # Rule 2: If moisture medium AND sg medium AND size medium AND defects medium AND ferm medium THEN quality medium (60-80)
                rule2_strength = min(moisture_membership['medium'], sg_membership['medium'], size_membership['medium'],
                                   defects_membership['medium'], ferm_membership['medium'])
                rule_details.append(('Rule 2: Average conditions', rule2_strength, 70))

                # Rule 3: If moisture high OR sg low OR size small OR defects high OR ferm low THEN quality low (20-40)
                rule3_strength = max(moisture_membership['high'], sg_membership['low'], size_membership['low'],
                                   defects_membership['high'], ferm_membership['low'])
                rule_details.append(('Rule 3: Poor conditions', rule3_strength, 30))

                # Rule 4: Mixed conditions
                rule4_strength = min(moisture_membership['medium'], sg_membership['high'], size_membership['medium'],
                                   defects_membership['low'], ferm_membership['high'])
                rule_details.append(('Rule 4: Good moisture & fermentation', rule4_strength, 80))

                # Defuzzification using weighted average
                numerator = sum(strength * quality for _, strength, quality in rule_details)
                denominator = sum(strength for _, strength, _ in rule_details)

                quality_score = numerator / denominator if denominator > 0 else 50

            # Determine category
            if quality_score >= 75:
                category = "Tinggi"
                category_color = "#10b981"
            elif quality_score >= 50:
                category = "Sedang"
                category_color = "#f59e0b"
            else:
                category = "Rendah"
                category_color = "#ef4444"

            # Store result
            fuzzy_result = {
                'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'inputs': {
                    'moisture': moisture,
                    'specific_gravity': specific_gravity,
                    'size': size,
                    'defects': defects,
                    'fermentation': fermentation
                },
                'weights': {
                    'moisture': 0.30,
                    'specific_gravity': 0.25,
                    'size': 0.20,
                    'defects': 0.15,
                    'fermentation': 0.10
                },
                'memberships': {
                    'moisture': moisture_membership,
                    'specific_gravity': sg_membership,
                    'size': size_membership,
                    'defects': defects_membership,
                    'fermentation': ferm_membership
                },
                'rules': rule_details,
                'quality_score': round(quality_score, 1),
                'category': category,
                'category_color': category_color,
                'method': 'scikit-fuzzy' if FUZZY_AVAILABLE else 'simple'
            }

            st.session_state.fuzzy_analyses.insert(0, fuzzy_result)

            # Limit to last 10 analyses
            if len(st.session_state.fuzzy_analyses) > 10:
                st.session_state.fuzzy_analyses = st.session_state.fuzzy_analyses[:10]

            st.success("✅ Analisis fuzzy berhasil dilakukan!")
            st.rerun()

    with col2:
        if st.session_state.fuzzy_analyses:
            latest_analysis = st.session_state.fuzzy_analyses[0]

            st.subheader("📊 Hasil Analisis Fuzzy")

            # Main result display
            col_a, col_b = st.columns(2)

            with col_a:
                st.metric(
                    "⭐ Skor Kualitas",
                    f"{latest_analysis['quality_score']}/100",
                    f"Kategori: {latest_analysis['category']}"
                )

            with col_b:
                # Quality gauge
                fig = go.Figure(go.Indicator(
                    mode="gauge+number",
                    value=latest_analysis['quality_score'],
                    domain={'x': [0, 1], 'y': [0, 1]},
                    title={'text': f"Kualitas: {latest_analysis['category']}", 'font': {'size': 20}},
                    gauge={
                        'axis': {'range': [0, 100], 'tickwidth': 1},
                        'bar': {'color': latest_analysis['category_color']},
                        'steps': [
                            {'range': [0, 50], 'color': "lightcoral"},
                            {'range': [50, 75], 'color': "lightyellow"},
                            {'range': [75, 100], 'color': "lightgreen"}
                        ],
                        'threshold': {
                            'line': {'color': "red", 'width': 4},
                            'thickness': 0.75,
                            'value': 75
                        }
                    }
                ))
                fig.update_layout(height=200)
                st.plotly_chart(fig, use_container_width=True)

            # Parameter contributions
            st.markdown("---")
            st.subheader("📈 Kontribusi Parameter")

            # Calculate weighted contributions
            contributions = {}
            for param, weight in latest_analysis['weights'].items():
                # Simplified contribution based on membership
                membership = latest_analysis['memberships'][param]
                # Higher membership in 'high' for positive params, 'low' for negative params
                if param in ['moisture', 'defects']:
                    # Lower values are better
                    contribution = (membership['low'] * 100 + membership['medium'] * 50 + membership['high'] * 0) * weight
                else:
                    # Higher values are better
                    contribution = (membership['low'] * 0 + membership['medium'] * 50 + membership['high'] * 100) * weight
                contributions[param] = contribution

            # Display contributions
            contrib_df = pd.DataFrame({
                'Parameter': list(contributions.keys()),
                'Bobot': [f"{w*100:.0f}%" for w in latest_analysis['weights'].values()],
                'Kontribusi': [f"{c:.1f}" for c in contributions.values()]
            })
            st.table(contrib_df)

            # Fuzzy rules explanation
            st.markdown("---")
            st.subheader("🧠 Logika Fuzzy - Aturan yang Diterapkan")

            for rule_name, strength, quality in latest_analysis['rules']:
                if strength > 0.1:  # Only show significant rules
                    st.info(f"**{rule_name}** (Kekuatan: {strength:.2f}) → Kualitas: {quality}")

            # Recommendations
            st.markdown("---")
            st.subheader("💡 Rekomendasi")

            if latest_analysis['category'] == "Tinggi":
                st.success("✅ **Kualitas Tinggi**")
                st.info("• Biji kakao berkualitas premium\n• Cocok untuk pasar ekspor\n• Pertahankan kondisi penyimpanan optimal")
            elif latest_analysis['category'] == "Sedang":
                st.warning("⚠️ **Kualitas Sedang**")
                st.info("• Kualitas cukup baik untuk pasar lokal\n• Perbaiki parameter yang rendah\n• Optimalkan proses fermentasi dan pengeringan")
            else:
                st.error("❌ **Kualitas Rendah**")
                st.info("• Perlu perbaikan signifikan\n• Periksa proses panen dan penanganan\n• Kurangi kadar air dan cacat")

            # Specific recommendations based on parameters
            recommendations = []
            if moisture > 9:
                recommendations.append("• Kurangi kadar air melalui pengeringan")
            if specific_gravity < 1.15:
                recommendations.append("• Perbaiki kualitas biji untuk meningkatkan berat jenis")
            if size < 18:
                recommendations.append("• Pastikan biji mencapai ukuran optimal")
            if defects > 15:
                recommendations.append("• Kurangi biji cacat melalui sortir yang lebih baik")
            if fermentation < 70:
                recommendations.append("• Tingkatkan proses fermentasi")

            if recommendations:
                st.markdown("**Langkah Perbaikan:**")
                for rec in recommendations:
                    st.info(rec)

        else:
            st.info("⚠️ Belum ada hasil analisis fuzzy. Silakan isi parameter di sebelah kiri.")

    # History of fuzzy analyses
    if st.session_state.fuzzy_analyses:
        st.markdown("---")
        st.subheader("📋 Riwayat Analisis Fuzzy")

        # Display recent analyses
        for i, analysis in enumerate(st.session_state.fuzzy_analyses[:5]):  # Show last 5
            with st.expander(f"🤖 {analysis['timestamp']} - Kualitas: {analysis['quality_score']} ({analysis['category']})"):
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.metric("Skor Kualitas", f"{analysis['quality_score']}/100")
                with col2:
                    st.metric("Kategori", analysis['category'])
                with col3:
                    st.metric("Kadar Air", f"{analysis['inputs']['moisture']}%")

                st.write("**Parameter Input:**")
                params = analysis['inputs']
                st.write(f"• Berat Jenis: {params['specific_gravity']} | Ukuran: {params['size']}mm")
                st.write(f"• Cacat: {params['defects']}% | Fermentasi: {params['fermentation']}%")

# ===== MENU 9: OLAH DATA BIJI KAKAO =====
elif menu == "🔧 Olah Data Biji Kakao":
    st.header("🔧 Olah Data Biji Kakao")

    # Initialize data processing session state
    if 'processed_data' not in st.session_state:
        st.session_state.processed_data = None
    if 'original_data' not in st.session_state:
        st.session_state.original_data = None
    if 'data_info' not in st.session_state:
        st.session_state.data_info = {}

    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader("📁 Upload Data")

        # File upload
        uploaded_file = st.file_uploader(
            "Pilih file data biji kakao",
            type=['csv', 'xlsx', 'xls'],
            help="Format: CSV, Excel (.xlsx, .xls)"
        )

        if uploaded_file is not None:
            try:
                # Read file based on extension
                if uploaded_file.name.endswith('.csv'):
                    data = pd.read_csv(uploaded_file)
                else:
                    data = pd.read_excel(uploaded_file)

                st.session_state.original_data = data.copy()
                st.session_state.processed_data = data.copy()

                # Store data info
                st.session_state.data_info = {
                    'rows': len(data),
                    'columns': len(data.columns),
                    'columns_list': list(data.columns),
                    'file_name': uploaded_file.name,
                    'file_size': len(uploaded_file.getvalue())
                }

                st.success(f"✅ Data berhasil diupload! ({st.session_state.data_info['rows']} baris, {st.session_state.data_info['columns']} kolom)")

                # Data preview
                st.markdown("---")
                st.subheader("👀 Preview Data Asli")
                st.dataframe(data.head(10), use_container_width=True)

                # Basic info
                st.markdown("---")
                st.subheader("📊 Info Data")
                col_a, col_b, col_c = st.columns(3)
                with col_a:
                    st.metric("📏 Jumlah Baris", st.session_state.data_info['rows'])
                with col_b:
                    st.metric("📊 Jumlah Kolom", st.session_state.data_info['columns'])
                with col_c:
                    st.metric("📁 Ukuran File", f"{st.session_state.data_info['file_size']/1024:.1f} KB")

            except Exception as e:
                st.error(f"❌ Error membaca file: {str(e)}")

        # Data cleaning options
        if st.session_state.processed_data is not None:
            st.markdown("---")
            st.subheader("🧹 Pembersihan Data")

            with st.expander("⚙️ Opsi Pembersihan Data"):
                clean_col1, clean_col2 = st.columns(2)

                with clean_col1:
                    # Handle missing values
                    if st.checkbox("🕳️ Tangani Nilai Kosong"):
                        missing_method = st.selectbox(
                            "Metode penanganan nilai kosong:",
                            ["Hapus baris", "Isi dengan mean", "Isi dengan median", "Isi dengan mode", "Isi dengan 0"],
                            help="Pilih cara menangani data yang kosong"
                        )

                        if st.button("🧹 Bersihkan Nilai Kosong"):
                            data = st.session_state.processed_data.copy()

                            if missing_method == "Hapus baris":
                                data = data.dropna()
                            else:
                                for col in data.select_dtypes(include=[np.number]).columns:
                                    if missing_method == "Isi dengan mean":
                                        data[col] = data[col].fillna(data[col].mean())
                                    elif missing_method == "Isi dengan median":
                                        data[col] = data[col].fillna(data[col].median())
                                    elif missing_method == "Isi dengan mode":
                                        data[col] = data[col].fillna(data[col].mode().iloc[0] if not data[col].mode().empty else 0)
                                    elif missing_method == "Isi dengan 0":
                                        data[col] = data[col].fillna(0)

                            st.session_state.processed_data = data
                            st.success("✅ Nilai kosong berhasil dibersihkan!")
                            st.rerun()

                    # Handle duplicates
                    if st.checkbox("🔄 Tangani Data Duplikat"):
                        if st.button("🗑️ Hapus Duplikat"):
                            data = st.session_state.processed_data.copy()
                            before_count = len(data)
                            data = data.drop_duplicates()
                            after_count = len(data)
                            duplicates_removed = before_count - after_count

                            st.session_state.processed_data = data
                            st.success(f"✅ {duplicates_removed} data duplikat berhasil dihapus!")
                            st.rerun()

                with clean_col2:
                    # Data type conversion
                    if st.checkbox("🔄 Konversi Tipe Data"):
                        numeric_cols = st.multiselect(
                            "Pilih kolom untuk dikonversi ke numerik:",
                            st.session_state.processed_data.select_dtypes(include=['object']).columns.tolist()
                        )

                        if st.button("🔢 Konversi ke Numerik"):
                            data = st.session_state.processed_data.copy()
                            for col in numeric_cols:
                                try:
                                    data[col] = pd.to_numeric(data[col], errors='coerce')
                                except:
                                    st.warning(f"⚠️ Kolom {col} tidak dapat dikonversi")

                            st.session_state.processed_data = data
                            st.success("✅ Tipe data berhasil dikonversi!")
                            st.rerun()

                    # Outlier removal
                    if st.checkbox("📊 Tangani Outlier"):
                        outlier_method = st.selectbox(
                            "Metode deteksi outlier:",
                            ["IQR Method", "Z-Score"],
                            help="Pilih metode untuk mendeteksi outlier"
                        )

                        numeric_columns = st.session_state.processed_data.select_dtypes(include=[np.number]).columns.tolist()
                        target_col = st.selectbox("Pilih kolom target:", numeric_columns)

                        if st.button("🚫 Hapus Outlier"):
                            data = st.session_state.processed_data.copy()

                            if outlier_method == "IQR Method":
                                Q1 = data[target_col].quantile(0.25)
                                Q3 = data[target_col].quantile(0.75)
                                IQR = Q3 - Q1
                                lower_bound = Q1 - 1.5 * IQR
                                upper_bound = Q3 + 1.5 * IQR
                                data = data[(data[target_col] >= lower_bound) & (data[target_col] <= upper_bound)]
                            else:  # Z-Score
                                z_scores = np.abs((data[target_col] - data[target_col].mean()) / data[target_col].std())
                                data = data[z_scores < 3]

                            st.session_state.processed_data = data
                            st.success("✅ Outlier berhasil dihapus!")
                            st.rerun()

            # Data transformation
            st.markdown("---")
            st.subheader("🔄 Transformasi Data")

            with st.expander("⚙️ Opsi Transformasi"):
                trans_col1, trans_col2 = st.columns(2)

                with trans_col1:
                    # Normalization
                    if st.checkbox("📏 Normalisasi Data"):
                        norm_method = st.selectbox(
                            "Metode normalisasi:",
                            ["Min-Max Scaling", "Standard Scaling", "Robust Scaling"]
                        )

                        numeric_columns = st.session_state.processed_data.select_dtypes(include=[np.number]).columns.tolist()
                        norm_cols = st.multiselect("Pilih kolom untuk dinormalisasi:", numeric_columns)

                        if st.button("📏 Normalisasi"):
                            from sklearn.preprocessing import MinMaxScaler, StandardScaler, RobustScaler

                            data = st.session_state.processed_data.copy()

                            if norm_method == "Min-Max Scaling":
                                scaler = MinMaxScaler()
                            elif norm_method == "Standard Scaling":
                                scaler = StandardScaler()
                            else:
                                scaler = RobustScaler()

                            if norm_cols:
                                data[norm_cols] = scaler.fit_transform(data[norm_cols])

                            st.session_state.processed_data = data
                            st.success("✅ Data berhasil dinormalisasi!")
                            st.rerun()

                    # Encoding categorical data
                    if st.checkbox("🏷️ Encoding Kategori"):
                        categorical_cols = st.session_state.processed_data.select_dtypes(include=['object']).columns.tolist()
                        encode_cols = st.multiselect("Pilih kolom kategori untuk di-encode:", categorical_cols)

                        encode_method = st.selectbox(
                            "Metode encoding:",
                            ["Label Encoding", "One-Hot Encoding"]
                        )

                        if st.button("🏷️ Encode"):
                            data = st.session_state.processed_data.copy()

                            if encode_method == "Label Encoding":
                                from sklearn.preprocessing import LabelEncoder
                                for col in encode_cols:
                                    le = LabelEncoder()
                                    data[col] = le.fit_transform(data[col].astype(str))
                            else:  # One-Hot Encoding
                                data = pd.get_dummies(data, columns=encode_cols, drop_first=True)

                            st.session_state.processed_data = data
                            st.success("✅ Data kategori berhasil di-encode!")
                            st.rerun()

                with trans_col2:
                    # Feature engineering
                    if st.checkbox("⚙️ Feature Engineering"):
                        feat_options = st.multiselect(
                            "Pilih operasi feature engineering:",
                            ["Log Transform", "Square Root Transform", "Polynomial Features", "Binning"]
                        )

                        numeric_columns = st.session_state.processed_data.select_dtypes(include=[np.number]).columns.tolist()
                        feat_col = st.selectbox("Pilih kolom target:", numeric_columns)

                        if st.button("⚙️ Terapkan Feature Engineering"):
                            data = st.session_state.processed_data.copy()

                            for option in feat_options:
                                if option == "Log Transform":
                                    data[f'{feat_col}_log'] = np.log1p(data[feat_col])
                                elif option == "Square Root Transform":
                                    data[f'{feat_col}_sqrt'] = np.sqrt(data[feat_col].clip(0))
                                elif option == "Polynomial Features":
                                    data[f'{feat_col}_squared'] = data[feat_col] ** 2
                                    data[f'{feat_col}_cubed'] = data[feat_col] ** 3
                                elif option == "Binning":
                                    data[f'{feat_col}_binned'] = pd.cut(data[feat_col], bins=5, labels=['Very Low', 'Low', 'Medium', 'High', 'Very High'])

                            st.session_state.processed_data = data
                            st.success("✅ Feature engineering berhasil diterapkan!")
                            st.rerun()

    with col2:
        if st.session_state.processed_data is not None:
            st.subheader("📊 Preview Data Diproses")
            st.dataframe(st.session_state.processed_data.head(10), use_container_width=True)

            # Data statistics
            st.markdown("---")
            st.subheader("📈 Statistik Data")

            # Basic statistics
            numeric_data = st.session_state.processed_data.select_dtypes(include=[np.number])

            if not numeric_data.empty:
                stats_df = numeric_data.describe().T
                stats_df = stats_df[['count', 'mean', 'std', 'min', '25%', '50%', '75%', 'max']]
                stats_df = stats_df.round(2)
                st.dataframe(stats_df, use_container_width=True)

                # Missing values summary
                st.markdown("---")
                st.subheader("🕳️ Ringkasan Nilai Kosong")
                missing_summary = st.session_state.processed_data.isnull().sum()
                missing_df = pd.DataFrame({
                    'Kolom': missing_summary.index,
                    'Nilai Kosong': missing_summary.values,
                    'Persentase (%)': (missing_summary.values / len(st.session_state.processed_data) * 100).round(2)
                })
                st.dataframe(missing_df, use_container_width=True)

            # Data visualization
            st.markdown("---")
            st.subheader("📊 Visualisasi Data")

            with st.expander("📈 Opsi Visualisasi"):
                viz_col1, viz_col2 = st.columns(2)

                with viz_col1:
                    # Histogram
                    if st.checkbox("📊 Histogram"):
                        hist_col = st.selectbox("Pilih kolom untuk histogram:", numeric_data.columns.tolist(), key="hist")
                        if hist_col:
                            fig = px.histogram(st.session_state.processed_data, x=hist_col, title=f'Histogram {hist_col}')
                            st.plotly_chart(fig, use_container_width=True)

                    # Box plot
                    if st.checkbox("📦 Box Plot"):
                        box_col = st.selectbox("Pilih kolom untuk box plot:", numeric_data.columns.tolist(), key="box")
                        if box_col:
                            fig = px.box(st.session_state.processed_data, y=box_col, title=f'Box Plot {box_col}')
                            st.plotly_chart(fig, use_container_width=True)

                with viz_col2:
                    # Scatter plot
                    if st.checkbox("🔸 Scatter Plot"):
                        scatter_cols = st.multiselect("Pilih 2 kolom untuk scatter plot:", numeric_data.columns.tolist(), max_selections=2)
                        if len(scatter_cols) == 2:
                            fig = px.scatter(st.session_state.processed_data, x=scatter_cols[0], y=scatter_cols[1],
                                           title=f'Scatter Plot {scatter_cols[0]} vs {scatter_cols[1]}')
                            st.plotly_chart(fig, use_container_width=True)

                    # Correlation heatmap
                    if st.checkbox("🔥 Correlation Matrix"):
                        if len(numeric_data.columns) > 1:
                            corr_matrix = numeric_data.corr()
                            fig = px.imshow(corr_matrix, text_auto=True, title="Matriks Korelasi")
                            st.plotly_chart(fig, use_container_width=True)

            # Filter and sort data
            st.markdown("---")
            st.subheader("🔍 Filter & Sort Data")

            with st.expander("⚙️ Opsi Filter & Sort"):
                filter_col1, filter_col2 = st.columns(2)

                with filter_col1:
                    # Sort data
                    if st.checkbox("🔀 Sort Data"):
                        sort_col = st.selectbox("Pilih kolom untuk sorting:", st.session_state.processed_data.columns.tolist())
                        sort_order = st.selectbox("Urutan:", ["Ascending", "Descending"])

                        if st.button("🔀 Sort"):
                            data = st.session_state.processed_data.copy()
                            ascending = sort_order == "Ascending"
                            data = data.sort_values(by=sort_col, ascending=ascending)
                            st.session_state.processed_data = data
                            st.success("✅ Data berhasil di-sort!")
                            st.rerun()

                with filter_col2:
                    # Filter data
                    if st.checkbox("🎯 Filter Data"):
                        filter_column = st.selectbox("Pilih kolom untuk filter:", st.session_state.processed_data.columns.tolist())

                        if st.session_state.processed_data[filter_column].dtype in ['int64', 'float64']:
                            # Numeric filter
                            min_val, max_val = st.slider("Range nilai:", float(st.session_state.processed_data[filter_column].min()),
                                                       float(st.session_state.processed_data[filter_column].max()),
                                                       (float(st.session_state.processed_data[filter_column].min()),
                                                        float(st.session_state.processed_data[filter_column].max())))
                            if st.button("🎯 Filter"):
                                data = st.session_state.processed_data.copy()
                                data = data[(data[filter_column] >= min_val) & (data[filter_column] <= max_val)]
                                st.session_state.processed_data = data
                                st.success(f"✅ Data berhasil difilter! ({len(data)} baris tersisa)")
                                st.rerun()
                        else:
                            # Categorical filter
                            unique_values = st.session_state.processed_data[filter_column].unique().tolist()
                            selected_values = st.multiselect("Pilih nilai:", unique_values)
                            if st.button("🎯 Filter") and selected_values:
                                data = st.session_state.processed_data.copy()
                                data = data[data[filter_column].isin(selected_values)]
                                st.session_state.processed_data = data
                                st.success(f"✅ Data berhasil difilter! ({len(data)} baris tersisa)")
                                st.rerun()

            # Export processed data
            st.markdown("---")
            st.subheader("📥 Export Data")

            col_exp1, col_exp2 = st.columns(2)

            with col_exp1:
                if st.button("📄 Export ke CSV", use_container_width=True):
                    csv_data = st.session_state.processed_data.to_csv(index=False)
                    st.download_button(
                        label="📥 Download CSV",
                        data=csv_data,
                        file_name=f'data_biji_kakao_diproses_{datetime.now().strftime("%Y%m%d_%H%M%S")}.csv',
                        mime='text/csv',
                        use_container_width=True
                    )
                    st.success("✅ File CSV siap di-download!")

            with col_exp2:
                if st.button("📊 Export ke Excel", use_container_width=True):
                    excel_buffer = BytesIO()
                    with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                        st.session_state.processed_data.to_excel(writer, sheet_name='Data Diproses', index=False)

                        # Add statistics sheet
                        if not numeric_data.empty:
                            numeric_data.describe().to_excel(writer, sheet_name='Statistik', index=True)

                    excel_buffer.seek(0)
                    st.download_button(
                        label="📥 Download Excel",
                        data=excel_buffer,
                        file_name=f'data_biji_kakao_diproses_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx',
                        mime='application/vnd/openxmlformats-officedocument.spreadsheetml.sheet',
                        use_container_width=True
                    )
                    st.success("✅ File Excel siap di-download!")

        else:
            st.info("⚠️ Silakan upload file data terlebih dahulu di sebelah kiri.")

# ===== MENU 10: KOMPOSISI RESPONDEN =====
elif menu == "👥 Komposisi Responden":
    st.header("👥 Komposisi Responden Penelitian")

    # Kalkulator Jumlah Responden menggunakan Rumus Slovin
    st.subheader("🧮 Kalkulator Jumlah Responden (Rumus Slovin)")

    with st.expander("📐 Cara Menghitung Jumlah Responden"):
        st.markdown("""
        **Rumus Slovin:**
        ```
        n = N / (1 + N × e²)
        ```

        **Keterangan:**
        - n = jumlah responden (sampel)
        - N = jumlah populasi
        - e = tingkat kesalahan (error), biasanya 5% = 0.05 atau 10% = 0.10

        **Contoh:**
        - Populasi (N) = 200 orang
        - Error (e) = 5% (0.05)
        - n = 200 / (1 + 200 × 0.05²) = 200 / (1 + 200 × 0.0025) = 200 / (1 + 0.5) = 200 / 1.5 = 133.33 ≈ 133 responden
        """)

    # Form untuk kalkulasi
    with st.form("slovin_calculator"):
        col1, col2 = st.columns(2)

        with col1:
            population = st.number_input(
                "👥 Jumlah Populasi (N)",
                min_value=1,
                max_value=10000,
                value=200,
                step=1,
                help="Jumlah total populasi (misalnya jumlah petani kakao di desa)"
            )

        with col2:
            error_rate = st.slider(
                "📊 Tingkat Kesalahan (e)",
                min_value=0.01,
                max_value=0.20,
                value=0.05,
                step=0.01,
                format="%.2f",
                help="Tingkat kesalahan yang diinginkan (5% = 0.05, 10% = 0.10)"
            )

        calculate_sample = st.form_submit_button("🧮 Hitung Jumlah Responden", use_container_width=True)

    # Hitung jumlah responden
    if calculate_sample or 'calculated_sample' in st.session_state:
        if calculate_sample:
            # Rumus Slovin: n = N / (1 + N * e^2)
            sample_size = population / (1 + population * (error_rate ** 2))
            sample_size = round(sample_size)  # Bulatkan ke bilangan bulat

            st.session_state.calculated_sample = sample_size
            st.session_state.population = population
            st.session_state.error_rate = error_rate

        sample_size = st.session_state.calculated_sample

        st.success(f"✅ Jumlah responden yang dibutuhkan: **{sample_size} orang**")

        # Penjelasan hasil
        st.info(f"""
        **Penjelasan Perhitungan:**
        - Populasi: {st.session_state.population} orang
        - Tingkat kesalahan: {st.session_state.error_rate*100:.1f}%
        - Rumus: n = {st.session_state.population} / (1 + {st.session_state.population} * {st.session_state.error_rate}**2)
        - Hasil: n = {st.session_state.population} / (1 + {st.session_state.population * (st.session_state.error_rate ** 2):.2f}) = {sample_size:.1f} ≈ {sample_size} responden
        """)

        # Visual Analysis Section
        st.subheader("📊 Analisis Visual Perhitungan Responden")

        # Create visual representation of the calculation
        col_viz1, col_viz2 = st.columns([1, 1])

        with col_viz1:
            # Step-by-step calculation visualization
            st.markdown("**🔢 Langkah Perhitungan:**")

            steps = [
                ("Input Populasi (N)", f"{st.session_state.population}", "#92400e"),
                ("Input Error (e)", f"{st.session_state.error_rate:.3f}", "#c2410c"),
                ("Hitung N × e²", f"{st.session_state.population * (st.session_state.error_rate ** 2):.2f}", "#ea580c"),
                ("Hitung 1 + (N × e²)", f"{1 + st.session_state.population * (st.session_state.error_rate ** 2):.2f}", "#fb923c"),
                ("Hitung n = N ÷ (1 + N × e²)", f"{st.session_state.population / (1 + st.session_state.population * (st.session_state.error_rate ** 2)):.1f}", "#fcd34d"),
                ("Bulatkan ke bilangan bulat", f"{sample_size}", "#10b981")
            ]

            for i, (step, value, color) in enumerate(steps):
                st.markdown(f"""
                <div style="background: linear-gradient(135deg, {color}20, {color}10);
                            border-left: 4px solid {color};
                            padding: 0.75rem; margin: 0.5rem 0; border-radius: 8px;">
                    <strong>{i+1}. {step}:</strong> {value}
                </div>
                """, unsafe_allow_html=True)

        with col_viz2:
            # Sample size vs error rate chart
            st.markdown("**📈 Hubungan Ukuran Sampel vs Tingkat Error**")

            # Generate data for different error rates
            error_rates = [0.01, 0.03, 0.05, 0.07, 0.10, 0.15, 0.20]
            sample_sizes_chart = []

            for e in error_rates:
                n = st.session_state.population / (1 + st.session_state.population * (e ** 2))
                sample_sizes_chart.append(round(n))

            chart_data = pd.DataFrame({
                'Tingkat Error (%)': [f"{e*100:.1f}%" for e in error_rates],
                'Ukuran Sampel': sample_sizes_chart,
                'Error Rate': error_rates
            })

            # Highlight current calculation
            current_error_idx = error_rates.index(min(error_rates, key=lambda x: abs(x - st.session_state.error_rate)))

            fig = px.line(chart_data, x='Tingkat Error (%)', y='Ukuran Sampel',
                         title=f'Ukuran Sampel vs Tingkat Error (Populasi: {st.session_state.population})',
                         markers=True, color_discrete_sequence=['#92400e'])

            # Add current point marker
            fig.add_scatter(x=[f"{st.session_state.error_rate*100:.1f}%"],
                          y=[sample_size],
                          mode='markers',
                          marker=dict(size=12, color='#10b981', symbol='star'),
                          name='Perhitungan Saat Ini',
                          showlegend=True)

            fig.update_layout(height=300, showlegend=True)
            st.plotly_chart(fig, use_container_width=True)

        st.markdown("---")

        # Comparison scenarios
        st.subheader("🔍 Analisis Perbandingan Skenario")

        scenarios = [
            {"name": "Error Rendah (1%)", "error": 0.01, "color": "#10b981"},
            {"name": "Error Sedang (5%)", "error": 0.05, "color": "#f59e0b"},
            {"name": "Error Tinggi (10%)", "error": 0.10, "color": "#ef4444"}
        ]

        scenario_data = []
        for scenario in scenarios:
            n = st.session_state.population / (1 + st.session_state.population * (scenario["error"] ** 2))
            scenario_data.append({
                "Skenario": scenario["name"],
                "Tingkat Error": f"{scenario['error']*100:.0f}%",
                "Ukuran Sampel": round(n),
                "Persentase Populasi": f"{round(n)/st.session_state.population*100:.1f}%",
                "Color": scenario["color"]
            })

        scenario_df = pd.DataFrame(scenario_data)

        col_comp1, col_comp2 = st.columns([1, 1])

        with col_comp1:
            st.table(scenario_df[['Skenario', 'Tingkat Error', 'Ukuran Sampel', 'Persentase Populasi']])

        with col_comp2:
            # Bar chart comparison
            fig = px.bar(scenario_df, x='Skenario', y='Ukuran Sampel',
                        title='Perbandingan Ukuran Sampel Berdasarkan Tingkat Error',
                        color='Skenario',
                        color_discrete_map={s['Skenario']: s['Color'] for s in scenario_data})
            fig.update_layout(height=300, showlegend=False)
            st.plotly_chart(fig, use_container_width=True)

        # Sample size efficiency gauge
        st.markdown("---")
        st.subheader("🎯 Efisiensi Ukuran Sampel")

        col_gauge1, col_gauge2, col_gauge3 = st.columns(3)

        with col_gauge1:
            # Population coverage
            coverage_percentage = (sample_size / st.session_state.population) * 100
            fig = go.Figure(go.Indicator(
                mode="gauge+number",
                value=coverage_percentage,
                domain={'x': [0, 1], 'y': [0, 1]},
                title={'text': "Coverage Populasi", 'font': {'size': 16}},
                gauge={
                    'axis': {'range': [0, 100], 'tickwidth': 1},
                    'bar': {'color': "#92400e"},
                    'steps': [
                        {'range': [0, 20], 'color': "lightcoral"},
                        {'range': [20, 50], 'color': "lightyellow"},
                        {'range': [50, 100], 'color': "lightgreen"}
                    ],
                    'threshold': {
                        'line': {'color': "red", 'width': 4},
                        'thickness': 0.75,
                        'value': 50
                    }
                }
            ))
            fig.update_layout(height=200)
            st.plotly_chart(fig, use_container_width=True)

        with col_gauge2:
            # Error rate visualization
            fig = go.Figure(go.Indicator(
                mode="gauge+number",
                value=st.session_state.error_rate * 100,
                domain={'x': [0, 1], 'y': [0, 1]},
                title={'text': "Tingkat Error", 'font': {'size': 16}},
                gauge={
                    'axis': {'range': [0, 20], 'tickwidth': 1},
                    'bar': {'color': "#c2410c"},
                    'steps': [
                        {'range': [0, 5], 'color': "lightgreen"},
                        {'range': [5, 10], 'color': "lightyellow"},
                        {'range': [10, 20], 'color': "lightcoral"}
                    ],
                    'threshold': {
                        'line': {'color': "orange", 'width': 4},
                        'thickness': 0.75,
                        'value': 5
                    }
                }
            ))
            fig.update_layout(height=200)
            st.plotly_chart(fig, use_container_width=True)

        with col_gauge3:
            # Sample efficiency score (inverse of error rate, scaled)
            efficiency_score = max(0, 100 - (st.session_state.error_rate * 100 * 5))
            fig = go.Figure(go.Indicator(
                mode="gauge+number",
                value=efficiency_score,
                domain={'x': [0, 1], 'y': [0, 1]},
                title={'text': "Efisiensi Sampel", 'font': {'size': 16}},
                gauge={
                    'axis': {'range': [0, 100], 'tickwidth': 1},
                    'bar': {'color': "#10b981"},
                    'steps': [
                        {'range': [0, 50], 'color': "lightcoral"},
                        {'range': [50, 75], 'color': "lightyellow"},
                        {'range': [75, 100], 'color': "lightgreen"}
                    ],
                    'threshold': {
                        'line': {'color': "green", 'width': 4},
                        'thickness': 0.75,
                        'value': 75
                    }
                }
            ))
            fig.update_layout(height=200)
            st.plotly_chart(fig, use_container_width=True)

        st.markdown("---")

        # Tabel Hasil Perhitungan (moved after visual analysis)
        st.subheader("📋 Tabel Detail Perhitungan")

        calculation_data = {
            'Parameter': ['Jumlah Populasi (N)', 'Tingkat Kesalahan (e)', 'Rumus Slovin', 'Hasil Perhitungan (n)'],
            'Nilai': [
                f"{st.session_state.population} orang",
                f"{st.session_state.error_rate*100:.1f}% ({st.session_state.error_rate})",
                f"n = N / (1 + N × e²)",
                f"{sample_size} responden"
            ],
            'Penjelasan': [
                "Total populasi yang akan dijadikan sampel",
                "Tingkat kesalahan yang diinginkan dalam penelitian",
                "Rumus matematika untuk menghitung ukuran sampel",
                "Jumlah responden yang dibutuhkan berdasarkan perhitungan"
            ]
        }

        calculation_df = pd.DataFrame(calculation_data)
        st.table(calculation_df)

        # Download tabel perhitungan sebagai Excel
        st.markdown("---")
        col_download1, col_download2 = st.columns([3, 1])

        with col_download2:
            # Buat Excel dengan data perhitungan
            calculation_excel = pd.DataFrame({
                'Parameter': calculation_data['Parameter'],
                'Nilai': calculation_data['Nilai'],
                'Penjelasan': calculation_data['Penjelasan']
            })

            excel_buffer = BytesIO()
            with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                calculation_excel.to_excel(writer, sheet_name='Perhitungan Responden', index=False)

                # Tambahkan sheet detail perhitungan
                detail_data = pd.DataFrame({
                    'Langkah': [
                        '1. Input Populasi (N)',
                        '2. Input Tingkat Kesalahan (e)',
                        '3. Hitung N × e²',
                        '4. Hitung 1 + (N × e²)',
                        '5. Hitung n = N / (1 + N × e²)',
                        '6. Bulatkan ke bilangan bulat'
                    ],
                    'Nilai': [
                        st.session_state.population,
                        st.session_state.error_rate,
                        st.session_state.population * (st.session_state.error_rate ** 2),
                        1 + st.session_state.population * (st.session_state.error_rate ** 2),
                        st.session_state.population / (1 + st.session_state.population * (st.session_state.error_rate ** 2)),
                        sample_size
                    ],
                    'Rumus': [
                        'N = input pengguna',
                        'e = input pengguna',
                        'N × e²',
                        '1 + (N × e²)',
                        'N ÷ (1 + N × e²)',
                        'round(n)'
                    ]
                })
                detail_data.to_excel(writer, sheet_name='Detail Perhitungan', index=False)

            excel_buffer.seek(0)
            st.download_button(
                label="📥 Download Excel",
                data=excel_buffer,
                file_name=f'perhitungan_responden_slovin_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx',
                mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                use_container_width=True
            )

        # Update data responden berdasarkan sample size yang dihitung
        # Proporsi tetap sama, tapi jumlah disesuaikan
        petani_count = round(sample_size * 0.55)  # 55%
        pedagang_count = round(sample_size * 0.20)  # 20%
        penyuluh_count = round(sample_size * 0.15)  # 15%
        mahasiswa_count = sample_size - petani_count - pedagang_count - penyuluh_count  # 10%

        laki_count = round(sample_size * 0.625)  # 62.5%
        perempuan_count = sample_size - laki_count  # 37.5%

        usia_26_35 = round(sample_size * 0.375)  # 37.5%
        usia_36_45 = round(sample_size * 0.25)   # 25%
        usia_18_25 = round(sample_size * 0.15)   # 15%
        usia_46_55 = round(sample_size * 0.15)   # 15%
        usia_55_plus = sample_size - usia_26_35 - usia_36_45 - usia_18_25 - usia_46_55

        pengalaman_5_plus = round(sample_size * 0.55)  # 55%
        pengalaman_3_5 = round(sample_size * 0.20)     # 20%
        pengalaman_1_3 = round(sample_size * 0.15)     # 15%
        pengalaman_under_1 = sample_size - pengalaman_5_plus - pengalaman_3_5 - pengalaman_1_3

    else:
        # Default values jika belum dihitung
        sample_size = 40
        petani_count, pedagang_count, penyuluh_count, mahasiswa_count = 22, 8, 6, 4
        laki_count, perempuan_count = 25, 15
        usia_26_35, usia_36_45, usia_18_25, usia_46_55, usia_55_plus = 15, 10, 6, 6, 3
        pengalaman_5_plus, pengalaman_3_5, pengalaman_1_3, pengalaman_under_1 = 22, 8, 6, 4

    st.markdown("""
    <div style="background: linear-gradient(135deg, #f0f9ff, #e0f2fe);
                padding: 2rem; border-radius: 15px; margin-bottom: 2rem;
                border: 2px solid #0ea5e9;">
        <h3 style="color: #0c4a6e; margin-top: 0;">📊 Deskripsi Singkat Komposisi Responden</h3>
        <p style="color: #374151; font-size: 1.1rem; line-height: 1.6;">
        Responden dalam penelitian aplikasi pengecekan biji kakao berjumlah <strong>{} orang</strong> yang terdiri dari petani, pedagang, penyuluh, dan mahasiswa.
        Mayoritas responden berjenis kelamin <strong>laki-laki (62,5%)</strong> dan berada pada rentang usia <strong>26–35 tahun (37,5%)</strong>.
        Sebagian besar responden merupakan <strong>petani kakao (55%)</strong> dengan pengalaman lebih dari <strong>5 tahun (55%)</strong>.
        Hal ini menunjukkan bahwa pengguna aplikasi didominasi oleh pelaku utama di bidang perkakaoan, sehingga data yang diperoleh relevan untuk evaluasi kinerja aplikasi.
        </p>
    </div>
    """.format(sample_size), unsafe_allow_html=True)

    # Main metrics
    col1, col2, col3 = st.columns(3)

    with col1:
        st.metric(
            "👥 Total Responden",
            f"{sample_size} Orang",
            "100% dari populasi"
        )

    with col2:
        st.metric(
            "♂️ Laki-laki",
            "62.5%",
            f"{laki_count} orang"
        )

    with col3:
        st.metric(
            "♀️ Perempuan",
            "37.5%",
            f"{perempuan_count} orang"
        )

    st.markdown("---")

    # Respondent composition by profession
    st.subheader("🏢 Komposisi Berdasarkan Profesi")

    col1, col2 = st.columns([1, 1])

    with col1:
        # Profession distribution - menggunakan data yang dihitung
        profession_data = {
            'Profesi': ['Petani', 'Pedagang', 'Penyuluh', 'Mahasiswa'],
            'Jumlah': [petani_count, pedagang_count, penyuluh_count, mahasiswa_count],
            'Persentase': [55, 20, 15, 10]
        }

        profession_df = pd.DataFrame(profession_data)
        st.table(profession_df)

    with col2:
        # Pie chart for profession distribution
        fig = px.pie(
            profession_df,
            values='Jumlah',
            names='Profesi',
            title='Distribusi Profesi Responden',
            color_discrete_sequence=['#92400e', '#c2410c', '#ea580c', '#fb923c']
        )
        fig.update_layout(height=300)
        st.plotly_chart(fig, use_container_width=True)

    st.markdown("---")

    # Age distribution
    st.subheader("🎂 Distribusi Usia Responden")

    col1, col2 = st.columns([1, 1])

    with col1:
        # Age distribution data - menggunakan data yang dihitung
        age_data = {
            'Rentang Usia': ['18-25 tahun', '26-35 tahun', '36-45 tahun', '46-55 tahun', '55+ tahun'],
            'Jumlah': [usia_18_25, usia_26_35, usia_36_45, usia_46_55, usia_55_plus],
            'Persentase': [15, 37.5, 25, 15, 7.5]
        }

        age_df = pd.DataFrame(age_data)
        st.table(age_df)

    with col2:
        # Bar chart for age distribution
        fig = px.bar(
            age_df,
            x='Rentang Usia',
            y='Jumlah',
            title='Distribusi Usia Responden',
            color='Rentang Usia',
            color_discrete_sequence=['#92400e', '#c2410c', '#ea580c', '#fb923c', '#fdba74']
        )
        fig.update_layout(height=300)
        st.plotly_chart(fig, use_container_width=True)

    st.markdown("---")

    # Experience distribution
    st.subheader("💼 Pengalaman di Bidang Perkakaoan")

    col1, col2 = st.columns([1, 1])

    with col1:
        # Experience distribution data - menggunakan data yang dihitung
        experience_data = {
            'Pengalaman': ['< 1 tahun', '1-3 tahun', '3-5 tahun', '> 5 tahun'],
            'Jumlah': [pengalaman_under_1, pengalaman_1_3, pengalaman_3_5, pengalaman_5_plus],
            'Persentase': [10, 15, 20, 55]
        }

        experience_df = pd.DataFrame(experience_data)
        st.table(experience_df)

    with col2:
        # Horizontal bar chart for experience
        fig = px.bar(
            experience_df,
            x='Jumlah',
            y='Pengalaman',
            orientation='h',
            title='Distribusi Pengalaman',
            color='Pengalaman',
            color_discrete_sequence=['#92400e', '#c2410c', '#ea580c', '#fb923c']
        )
        fig.update_layout(height=300)
        st.plotly_chart(fig, use_container_width=True)

    st.markdown("---")

    # Gender distribution visualization
    st.subheader("⚧ Distribusi Jenis Kelamin")

    col1, col2 = st.columns([1, 1])

    with col1:
        # Gender data - menggunakan data yang dihitung
        gender_data = {
            'Jenis Kelamin': ['Laki-laki', 'Perempuan'],
            'Jumlah': [laki_count, perempuan_count],
            'Persentase': [62.5, 37.5]
        }

        gender_df = pd.DataFrame(gender_data)
        st.table(gender_df)

    with col2:
        # Donut chart for gender distribution
        fig = go.Figure(data=[go.Pie(
            labels=gender_data['Jenis Kelamin'],
            values=gender_data['Jumlah'],
            hole=.4,
            marker_colors=['#3b82f6', '#ec4899']
        )])
        fig.update_layout(
            title_text="Distribusi Jenis Kelamin",
            height=300
        )
        st.plotly_chart(fig, use_container_width=True)

    st.markdown("---")

    # Summary and implications
    st.subheader("📋 Kesimpulan dan Implikasi")

    st.info("""
    **🎯 Profil Responden:**
    - **Dominasi Petani:** Mayoritas responden adalah petani kakao berpengalaman (>5 tahun), menunjukkan aplikasi ini sangat relevan untuk pengguna utama di bidang perkakaoan.
    - **Keseimbangan Gender:** Meskipun didominasi laki-laki, terdapat proporsi perempuan yang cukup signifikan (37.5%).
    - **Usia Produktif:** Rentang usia 26-35 tahun yang dominan menunjukkan pengguna aplikasi adalah generasi muda yang adaptif terhadap teknologi.
    - **Kepercayaan Data:** Komposisi responden yang beragam (petani, pedagang, penyuluh, mahasiswa) memberikan validitas tinggi pada hasil evaluasi aplikasi.
    """)

    # Key insights
    st.markdown("---")
    st.subheader("🔑 Insight Penting")

    insight_col1, insight_col2 = st.columns(2)

    with insight_col1:
        st.success("✅ **Kelebihan Komposisi:**")
        st.markdown("""
        - ✅ Petani berpengalaman sebagai pengguna utama
        - ✅ Keragaman profesi memberikan perspektif holistik
        - ✅ Mayoritas usia produktif dan adaptif teknologi
        - ✅ Proporsi gender yang cukup berimbang
        """)

    with insight_col2:
        st.warning("⚠️ **Area Perhatian:**")
        st.markdown("""
        - ⚠️ Perlu lebih banyak responden perempuan
        - ⚠️ Kurangnya responden usia muda (<25 tahun)
        - ⚠️ Perlu lebih banyak pedagang sebagai pengguna
        - ⚠️ Diversifikasi geografis responden
        """)

    # Export respondent data
    st.markdown("---")
    st.subheader("📥 Download Data Responden")

    # Create sample respondent data for download
    respondent_details = pd.DataFrame({
        'ID': range(1, 41),
        'Profesi': ['Petani']*22 + ['Pedagang']*8 + ['Penyuluh']*6 + ['Mahasiswa']*4,
        'Jenis_Kelamin': ['Laki-laki']*25 + ['Perempuan']*15,
        'Rentang_Usia': ['26-35']*15 + ['36-45']*10 + ['18-25']*6 + ['46-55']*6 + ['55+']*3,
        'Pengalaman': ['>5 tahun']*22 + ['3-5 tahun']*8 + ['1-3 tahun']*6 + ['<1 tahun']*4
    })

    col1, col2 = st.columns([3, 1])

    with col2:
        csv_data = respondent_details.to_csv(index=False).encode('utf-8')
        st.download_button(
            label="📥 Download CSV",
            data=csv_data,
            file_name=f'komposisi_responden_{datetime.now().strftime("%Y%m%d")}.csv',
            mime='text/csv',
            use_container_width=True
        )

# ===== MENU 11: RIWAYAT DATA =====
elif menu == "📁 Riwayat Data":
    st.header("📁 Riwayat Data Analisis")
    
    # Summary Statistics
    col1, col2, col3 = st.columns(3)
    
    with col1:
        avg_quality = st.session_state.history_data['Kualitas'].mean()
        st.metric("📊 Kualitas Rata-rata", f"{avg_quality:.1f}%")
    
    with col2:
        total_samples = len(st.session_state.history_data)
        st.metric("📦 Total Sampel", total_samples)
    
    with col3:
        premium_count = len(st.session_state.history_data[st.session_state.history_data['Status'] == 'Premium'])
        st.metric("⭐ Grade Premium", premium_count)
    
    st.markdown("---")
    
    # Tabel Riwayat
    st.subheader("📋 Tabel Riwayat Analisis")
    
    # Styling untuk status
    def color_status(val):
        if val == 'Premium':
            return 'background-color: #d1fae5; color: #065f46'
        elif val == 'Baik':
            return 'background-color: #dbeafe; color: #1e40af'
        else:
            return 'background-color: #fef3c7; color: #92400e'
    
    # Display dataframe dengan styling
    styled_df = st.session_state.history_data.style.map(
        color_status,
        subset=['Status']
    )
    
    st.dataframe(styled_df, use_container_width=True, height=300)
    
    # Export Data
    st.markdown("---")
    col1, col2 = st.columns([3, 1])
    
    with col2:
        csv = st.session_state.history_data.to_csv(index=False).encode('utf-8')
        st.download_button(
            label="📥 Download CSV",
            data=csv,
            file_name=f'riwayat_analisis_{datetime.now().strftime("%Y%m%d")}.csv',
            mime='text/csv',
            use_container_width=True
        )

# Footer
st.markdown("---")

# Footer text centered
st.markdown("""
<div style="text-align: center; color: #666; padding: 1rem;">
    <p>🍫 <b>Aplikasi Analisis Biji Kakao</b> | Developed with ❤️ using Streamlit</p>
    <p style="font-size: 0.8rem;">© 2024 All Rights Reserved</p>
</div>
""", unsafe_allow_html=True)

# Add space to push image to bottom

# Image at the very bottom on the left
col_footer_left, col_footer_center, col_footer_right = st.columns([1, 2, 1])
