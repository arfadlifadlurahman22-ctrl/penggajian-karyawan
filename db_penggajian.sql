-- Database Penggajian Karyawan
-- Cara: phpMyAdmin (XAMPP) > Import > pilih file ini
CREATE DATABASE IF NOT EXISTS db_penggajian;
USE db_penggajian;

DROP TABLE IF EXISTS detail_gaji;
DROP TABLE IF EXISTS penggajian;
DROP TABLE IF EXISTS karyawan;
DROP TABLE IF EXISTS jabatan;

CREATE TABLE jabatan (
  id_jabatan   INT AUTO_INCREMENT PRIMARY KEY,
  nama_jabatan VARCHAR(50) NOT NULL,
  gaji_pokok   DECIMAL(12,2) NOT NULL,
  tunjangan    DECIMAL(12,2) NOT NULL DEFAULT 0
);

CREATE TABLE karyawan (
  id_karyawan INT AUTO_INCREMENT PRIMARY KEY,
  nik         VARCHAR(20) NOT NULL UNIQUE,
  nama        VARCHAR(100) NOT NULL,
  id_jabatan  INT NOT NULL,
  telepon     VARCHAR(20),
  alamat      VARCHAR(200),
  tgl_masuk   DATE,
  FOREIGN KEY (id_jabatan) REFERENCES jabatan(id_jabatan)
);

CREATE TABLE penggajian (
  id_penggajian    INT AUTO_INCREMENT PRIMARY KEY,
  id_karyawan      INT NOT NULL,
  periode          CHAR(7) NOT NULL,            -- format YYYY-MM
  gaji_pokok       DECIMAL(12,2) NOT NULL,      -- input gaji pokok periode ini
  tunjangan        DECIMAL(12,2) NOT NULL DEFAULT 0,
  tgl_proses       DATETIME DEFAULT CURRENT_TIMESTAMP,
  total_pendapatan DECIMAL(12,2) NOT NULL,
  total_potongan   DECIMAL(12,2) NOT NULL,
  gaji_bersih      DECIMAL(12,2) NOT NULL,
  UNIQUE KEY uq_kar_periode (id_karyawan, periode),
  FOREIGN KEY (id_karyawan) REFERENCES karyawan(id_karyawan)
);

CREATE TABLE detail_gaji (
  id_detail     INT AUTO_INCREMENT PRIMARY KEY,
  id_penggajian INT NOT NULL,
  jenis         ENUM('pendapatan','potongan') NOT NULL,
  keterangan    VARCHAR(100) NOT NULL,
  jumlah        DECIMAL(12,2) NOT NULL,
  FOREIGN KEY (id_penggajian) REFERENCES penggajian(id_penggajian) ON DELETE CASCADE
);

-- Data contoh
INSERT INTO jabatan (nama_jabatan, gaji_pokok, tunjangan) VALUES
('Manager', 8000000, 1500000),
('Staf Administrasi', 4000000, 500000),
('Operator', 3200000, 300000);

INSERT INTO karyawan (nik, nama, id_jabatan, telepon, alamat, tgl_masuk) VALUES
('K001', 'Budi Santoso', 1, '081234567890', 'Jl. Merdeka No. 1', '2020-01-15'),
('K002', 'Siti Aminah',  2, '081298765432', 'Jl. Mawar No. 5',   '2022-03-01');
