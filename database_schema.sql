CREATE DATABASE IF NOT EXISTS `dashboard_kpi` DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;
USE `dashboard_kpi`;

CREATE TABLE IF NOT EXISTS `departments` (
  `id` varchar(50) PRIMARY KEY,
  `name` varchar(255) NOT NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS `biros` (
  `id` varchar(50) PRIMARY KEY,
  `department_id` varchar(50) NOT NULL,
  `name` varchar(255) NOT NULL,
  `sort_order` int DEFAULT 0,
  CONSTRAINT `fk_biros_dept` FOREIGN KEY (`department_id`) REFERENCES `departments` (`id`) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS `job_cards` (
  `id` varchar(36) PRIMARY KEY,
  `biro_id` varchar(50) NOT NULL,
  `personil_name` varchar(255) NOT NULL,
  `project_code` varchar(100) NOT NULL,
  `task_name` text NOT NULL,
  `start_date` date DEFAULT NULL,
  `end_date` date DEFAULT NULL,
  `jo` varchar(100) DEFAULT NULL,
  `kode_jc` varchar(100) DEFAULT NULL,
  `status` varchar(50) DEFAULT 'draft',
  `score` decimal(10,2) DEFAULT 0.00,
  `release` date DEFAULT NULL,
  `release_finish` date DEFAULT NULL,
  `type` varchar(50) DEFAULT NULL,
  `is_excluded` tinyint(1) DEFAULT 0,
  `exclude_comment` text DEFAULT NULL,
  `hold_score` decimal(10,2) DEFAULT NULL,
  `created_at` datetime DEFAULT CURRENT_TIMESTAMP,
  CONSTRAINT `fk_jc_biro` FOREIGN KEY (`biro_id`) REFERENCES `biros` (`id`) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS `app_kv` (
  `key` varchar(255) PRIMARY KEY,
  `value` longtext DEFAULT NULL,
  `updated_at` datetime DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS `outsourcing_timesheets` (
  `id` varchar(36) PRIMARY KEY,
  `status` varchar(50) DEFAULT 'draft',
  `created_at` datetime DEFAULT CURRENT_TIMESTAMP
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS `outsourcing_timesheet_lines` (
  `id` int AUTO_INCREMENT PRIMARY KEY,
  `timesheet_id` varchar(36) NOT NULL,
  `work_order_code` varchar(100) NOT NULL,
  `effective_hours` decimal(10,2) DEFAULT 0.00,
  `overtime_hours` decimal(10,2) DEFAULT 0.00
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- Seed departments and biros
INSERT INTO `departments` (`id`, `name`) VALUES
('dept-1', 'Perencanaan Desain'),
('dept-2', 'Desain Dasar'),
('dept-3', 'Struktur dan Perlengkapan Lambung'),
('dept-4', 'Struktur & Perlengkapan Permesinan'),
('dept-5', 'Perlengkapan Listrik & Elektronika'),
('dept-6', 'HPS')
ON DUPLICATE KEY UPDATE `name`=VALUES(`name`);

INSERT INTO `biros` (`id`, `department_id`, `name`, `sort_order`) VALUES
('b-101', 'dept-1', 'Biro Dokumen dan Perencanaan', 1),
('b-102', 'dept-1', 'Biro Dukungan Logistik Terpadu', 2),
('b-201', 'dept-2', 'Biro Desain Dasar Pengembangan Desain', 1),
('b-202', 'dept-2', 'Biro Desain Dasar Kapal Selam', 2),
('b-301', 'dept-3', 'Biro Desain Struktur Lambung', 1),
('b-302', 'dept-3', 'Biro Desain Akomodasi', 2),
('b-401', 'dept-4', 'Biro Sistem Propulsi', 1),
('b-402', 'dept-4', 'Biro Pengaturan Permesinan', 2),
('b-501', 'dept-5', 'Biro Sistem Kelistrikan', 1),
('b-502', 'dept-5', 'Biro Sistem Kontrol dan Otomasi', 2),
('b-601', 'dept-6', 'Biro HPS Material', 1),
('b-602', 'dept-6', 'Biro HPS Jasa & Investasi', 2)
ON DUPLICATE KEY UPDATE `name`=VALUES(`name`);
