// Code.gs - Google Apps Script Backend untuk Portfolio Farmasi Bagus Setiawan
const SPREADSHEET_ID = '14RlOGaEtYKtn_OBi7TG9stG8FhMVsKRK1CJK8smVe_M';
const DRIVE_FOLDER_ID = '1nuHzlFaCEd6fqhEkJ0A_Ps9uUaYoxnVS';
const CV_FOLDER_ID = '1fvqM4Zc0okKnQ0ThTPpIIrYeeaiH_uRk';

// ==================== SERVING HTML ====================
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Bagus Setiawan - Portfolio Farmasi')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ==================== DATA RETRIEVAL ====================
function getAllData() {
  try {
    setupSpreadsheet();
    return {
      profile: getProfileData(),
      experiences: getSheetData('PENGALAMAN'),
      projects: getSheetData('PROYEK'),
      skills: getSheetData('KETERAMPILAN'),
      educations: getSheetData('PENDIDIKAN'),
      testimonials: getSheetData('TESTIMONI'),
      socials: getSheetData('SOSIAL'),
      certificates: getSheetData('SERTIFIKAT'),
      designs: getSheetData('DESAIN')
    };
  } catch (error) {
    console.error('Error getAllData:', error);
    throw error;
  }
}

function getProfileData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('PROFIL');
  if (!sheet || sheet.getLastRow() < 2) return {};
  
  const data = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues()[0];
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  const profile = {};
  for (let i = 0; i < headers.length; i++) {
    profile[headers[i]] = data[i] || '';
  }
  return profile;
}

function getSheetData(sheetName) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  
  const result = [];
  for (let i = 0; i < data.length; i++) {
    const row = {};
    for (let j = 0; j < headers.length; j++) {
      row[headers[j]] = data[i][j];
    }
    result.push(row);
  }
  return result;
}

// ==================== CONTACT FORM ====================
function saveContactMessage(nama, email, pesan) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName('PESAN');
    if (!sheet) {
      sheet = ss.insertSheet('PESAN');
      sheet.getRange(1, 1, 1, 4).setValues([['Timestamp', 'Nama', 'Email', 'Pesan']]);
      sheet.getRange(1, 1, 1, 4).setFontWeight('bold');
    }
    
    sheet.appendRow([new Date().toISOString(), nama, email, pesan]);
    return { success: true, message: 'Pesan terkirim' };
  } catch (error) {
    console.error('Error saveContactMessage:', error);
    throw error;
  }
}

// ==================== DOWNLOAD CV ====================
function getCVFolderUrl() {
  return CV_FOLDER_ID;
}

// ==================== AUTO SETUP ====================
function setupSpreadsheet() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    
    const sheetsConfig = {
      'PROFIL': ['Nama', 'Bio', 'Email', 'NoHP', 'Alamat', 'FotoURL', 'TitleJob'],
      'PENGALAMAN': ['ID', 'Tahun', 'Posisi', 'Perusahaan', 'Deskripsi', 'Icon'],
      'PROYEK': ['ID', 'NamaProyek', 'Deskripsi', 'GambarURL', 'LinkDemo', 'LinkGit', 'Teknologi'],
      'KETERAMPILAN': ['ID', 'SkillName', 'Level', 'Kategori', 'IconClass'],
      'PENDIDIKAN': ['ID', 'Tahun', 'Gelar', 'Institusi', 'Deskripsi'],
      'SOSIAL': ['Platform', 'URL', 'IconClass'],
      'TESTIMONI': ['ID', 'Nama', 'Posisi', 'Ulasan', 'FotoURL', 'Rating'],
      'SERTIFIKAT': ['ID', 'NamaSertifikat', 'Penerbit', 'Tahun', 'LinkFile', 'IconClass'],
      'DESAIN': ['ID', 'NamaDesain', 'JenisDesain', 'Tahun', 'LinkGambar', 'Deskripsi']
    };
    
    for (const [sheetName, headers] of Object.entries(sheetsConfig)) {
      let sheet = ss.getSheetByName(sheetName);
      if (!sheet) {
        sheet = ss.insertSheet(sheetName);
        const headerRange = sheet.getRange(1, 1, 1, headers.length);
        headerRange.setValues([headers]);
        headerRange.setFontWeight('bold');
        headerRange.setBackground('#10b981');
        headerRange.setFontColor('#ffffff');
      }
    }
    
    insertDummyDataIfNeeded(ss);
    return { success: true };
  } catch (error) {
    console.error('Error setupSpreadsheet:', error);
    throw error;
  }
}

function insertDummyDataIfNeeded(ss) {
  const profileSheet = ss.getSheetByName('PROFIL');
  if (profileSheet.getLastRow() === 1) {
    profileSheet.appendRow([
      'Bagus Setiawan',
      'Tenaga Vokasi Farmasi dengan pengalaman di bidang farmasi industri, desain kemasan obat, dan pengelolaan apotek. Berpengalaman dalam memastikan kualitas dan keamanan produk farmasi serta mengembangkan desain kemasan yang informatif dan menarik.',
      'bagus.setiawan@farmasi.com',
      '+62 812 3456 7890',
      'Yogyakarta, Indonesia',
      'https://randomuser.me/api/portraits/men/32.jpg',
      'Tenaga Vokasi Farmasi, Farmasi Industri, Desain Kemasan Obat, Pengelolaan Apotek'
    ]);
  }
  
  const expSheet = ss.getSheetByName('PENGALAMAN');
  if (expSheet.getLastRow() === 1) {
    expSheet.appendRow([1, '2022 - Sekarang', 'Tenaga Teknis Kefarmasian', 'Apotek Sehat Farma', 'Bertanggung jawab dalam pengelolaan obat, pelayanan resep, konsultasi obat, dan manajemen stok obat-obatan.', 'fas fa-hospital-user']);
    expSheet.appendRow([2, '2020 - 2022', 'Asisten Apoteker', 'PT Farmasi Makmur Sentosa', 'Membantu proses produksi obat, melakukan quality control, dan memastikan kepatuhan terhadap standar CPOB.', 'fas fa-flask']);
    expSheet.appendRow([3, '2019 - 2020', 'Desainer Kemasan Obat (Freelance)', 'CV Kreatif Medika', 'Merancang desain kemasan obat yang informatif, menarik, dan sesuai regulasi BPOM.', 'fas fa-palette']);
    expSheet.appendRow([4, '2018 - 2019', 'Praktik Kerja Lapangan', 'Rumah Sakit Umum Daerah', 'Mempelajari manajemen farmasi rumah sakit dan pelayanan kefarmasian.', 'fas fa-hand-holding-medical']);
  }
  
  const projectSheet = ss.getSheetByName('PROYEK');
  if (projectSheet.getLastRow() === 1) {
    projectSheet.appendRow([1, 'Desain Kemasan Obat Herbal', 'Desain kemasan untuk produk obat herbal dengan informasi lengkap dan desain menarik.', 'https://images.unsplash.com/photo-1584308666744-24d5c474f2ae?w=400', '#', '#', 'Desain Grafis,BPOM,Adobe Illustrator']);
    projectSheet.appendRow([2, 'Label Obat Generik', 'Redesain label obat generik yang lebih informatif dan mudah dibaca.', 'https://images.unsplash.com/photo-1587854692152-cbe660dbde88?w=400', '#', '#', 'Desain Label,Typography']);
    projectSheet.appendRow([3, 'Poster Edukasi Obat', 'Poster edukasi tentang cara penggunaan obat yang benar untuk apotek.', 'https://images.unsplash.com/photo-1576091160550-2173dba999ef?w=400', '#', '#', 'Edukasi Farmasi,Desain Poster']);
  }
  
  const skillSheet = ss.getSheetByName('KETERAMPILAN');
  if (skillSheet.getLastRow() === 1) {
    skillSheet.appendRow([1, 'Pelayanan Kefarmasian', 95, 'Farmasi', 'fas fa-capsules']);
    skillSheet.appendRow([2, 'Quality Control Obat', 90, 'Farmasi', 'fas fa-clipboard-list']);
    skillSheet.appendRow([3, 'Manajemen Apotek', 88, 'Farmasi', 'fas fa-chart-line']);
    skillSheet.appendRow([4, 'Desain Kemasan Obat', 85, 'Desain', 'fas fa-paintbrush']);
    skillSheet.appendRow([5, 'Regulasi BPOM', 87, 'Farmasi', 'fas fa-file-alt']);
    skillSheet.appendRow([6, 'Komunikasi Pasien', 92, 'Soft Skill', 'fas fa-comments']);
  }
  
  const eduSheet = ss.getSheetByName('PENDIDIKAN');
  if (eduSheet.getLastRow() === 1) {
    eduSheet.appendRow([1, '2020 - 2022', 'Diploma III Farmasi', 'Akademi Farmasi Yogyakarta', 'Lulus dengan predikat sangat memuaskan. Aktif dalam praktikum farmasi dan PKL di RSUD.']);
    eduSheet.appendRow([2, '2017 - 2020', 'SMK Farmasi', 'SMK Kesehatan Bina Husada', 'Jurusan Farmasi Klinis dan Komunitas. Lulus dengan nilai terbaik.']);
  }
  
  const socialSheet = ss.getSheetByName('SOSIAL');
  if (socialSheet.getLastRow() === 1) {
    socialSheet.appendRow(['LinkedIn', 'https://linkedin.com/in/bagus-setiawan-farmasi', 'fab fa-linkedin']);
    socialSheet.appendRow(['Instagram', 'https://instagram.com/bagusfarmasi', 'fab fa-instagram']);
    socialSheet.appendRow(['Portfolio Desain', 'https://behance.net/bagusfarmasi', 'fab fa-behance']);
  }
  
  const testimonialSheet = ss.getSheetByName('TESTIMONI');
  if (testimonialSheet.getLastRow() === 1) {
    testimonialSheet.appendRow([1, 'Dr. Siti Aminah, Sp.FRS', 'Kepala Instalasi Farmasi', 'Bagus sangat teliti dalam pekerjaan kefarmasian. Komunikasi dengan pasien sangat baik.', 'https://randomuser.me/api/portraits/women/1.jpg', 5]);
    testimonialSheet.appendRow([2, 'Ahmad Fauzi', 'Pemilik Apotek Sehat', 'Karyawan yang bertanggung jawab dan memiliki dedikasi tinggi.', 'https://randomuser.me/api/portraits/men/2.jpg', 5]);
    testimonialSheet.appendRow([3, 'Dewi Lestari', 'Rekan Sejawat', 'Bagus adalah tenaga farmasi yang profesional dan selalu update dengan perkembangan terbaru.', 'https://randomuser.me/api/portraits/women/3.jpg', 5]);
  }
  
  const certificateSheet = ss.getSheetByName('SERTIFIKAT');
  if (certificateSheet.getLastRow() === 1) {
    certificateSheet.appendRow([1, 'Sertifikasi Tenaga Teknis Kefarmasian', 'Kemenkes RI', '2023', 'https://drive.google.com/file/d/example1/view', 'fas fa-certificate']);
    certificateSheet.appendRow([2, 'Pelatihan CPOB', 'BPOM', '2022', 'https://drive.google.com/file/d/example2/view', 'fas fa-trophy']);
    certificateSheet.appendRow([3, 'Desain Kemasan Farmasi', 'Kreatif Academy', '2023', 'https://drive.google.com/file/d/example3/view', 'fas fa-award']);
  }
  
  const designSheet = ss.getSheetByName('DESAIN');
  if (designSheet.getLastRow() === 1) {
    designSheet.appendRow([1, 'Kemasan Obat Herbal', 'Kemasan Obat', '2023', 'https://images.unsplash.com/photo-1584308666744-24d5c474f2ae?w=400', 'Desain kemasan untuk produk herbal dengan informasi lengkap']);
    designSheet.appendRow([2, 'Label Sirup Obat', 'Label Produk', '2023', 'https://images.unsplash.com/photo-1587854692152-cbe660dbde88?w=400', 'Label sirup obat dengan desain yang ramah anak']);
    designSheet.appendRow([3, 'Infografis Cara Minum Obat', 'Edukasi', '2022', 'https://images.unsplash.com/photo-1576091160550-2173dba999ef?w=400', 'Poster edukasi untuk apotek']);
  }
}

// Run setup on script deployment
function setup() {
  setupSpreadsheet();
}

function openCVFolder() {
  return CV_FOLDER_ID;
}