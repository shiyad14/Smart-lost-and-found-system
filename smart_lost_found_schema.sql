CREATE DATABASE IF NOT EXISTS smart_lost_found_management;
USE smart_lost_found_management;

SET NAMES utf8mb4;
SET time_zone = '+00:00';

SET FOREIGN_KEY_CHECKS = 0;
DROP TABLE IF EXISTS claim_request;
DROP TABLE IF EXISTS found_item;
DROP TABLE IF EXISTS lost_item;
DROP TABLE IF EXISTS category;
DROP TABLE IF EXISTS `user`;
SET FOREIGN_KEY_CHECKS = 1;

CREATE TABLE `user` (
    user_id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
    full_name VARCHAR(120) NOT NULL,
    email VARCHAR(150) NOT NULL,
    phone VARCHAR(20) NULL,
    password_hash VARCHAR(255) NOT NULL,
    role ENUM('student', 'staff', 'admin') NOT NULL DEFAULT 'student',
    account_status ENUM('active', 'inactive', 'blocked') NOT NULL DEFAULT 'active',
    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    CONSTRAINT uq_user_email UNIQUE (email),
    CONSTRAINT uq_user_phone UNIQUE (phone)
) ENGINE=InnoDB;

CREATE TABLE category (
    category_id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
    category_name VARCHAR(100) NOT NULL,
    category_status ENUM('active', 'inactive') NOT NULL DEFAULT 'active',
    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CONSTRAINT uq_category_name UNIQUE (category_name)
) ENGINE=InnoDB;

CREATE TABLE lost_item (
    lost_item_id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
    reported_by_user_id INT UNSIGNED NOT NULL,
    category_id INT UNSIGNED NOT NULL,
    item_name VARCHAR(150) NOT NULL,
    description TEXT NULL,
    location_lost VARCHAR(200) NOT NULL,
    date_lost DATE NOT NULL,
    image_url VARCHAR(255) NULL,
    status ENUM('open', 'matched', 'claimed', 'closed') NOT NULL DEFAULT 'open',
    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    CONSTRAINT fk_lost_item_user
        FOREIGN KEY (reported_by_user_id)
        REFERENCES `user` (user_id)
        ON UPDATE CASCADE
        ON DELETE RESTRICT,
    CONSTRAINT fk_lost_item_category
        FOREIGN KEY (category_id)
        REFERENCES category (category_id)
        ON UPDATE CASCADE
        ON DELETE RESTRICT
) ENGINE=InnoDB;

CREATE TABLE found_item (
    found_item_id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
    reported_by_user_id INT UNSIGNED NOT NULL,
    category_id INT UNSIGNED NOT NULL,
    item_name VARCHAR(150) NOT NULL,
    description TEXT NULL,
    location_found VARCHAR(200) NOT NULL,
    date_found DATE NOT NULL,
    image_url VARCHAR(255) NULL,
    status ENUM('available', 'matched', 'returned', 'closed') NOT NULL DEFAULT 'available',
    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    CONSTRAINT fk_found_item_user
        FOREIGN KEY (reported_by_user_id)
        REFERENCES `user` (user_id)
        ON UPDATE CASCADE
        ON DELETE RESTRICT,
    CONSTRAINT fk_found_item_category
        FOREIGN KEY (category_id)
        REFERENCES category (category_id)
        ON UPDATE CASCADE
        ON DELETE RESTRICT
) ENGINE=InnoDB;

CREATE TABLE claim_request (
    claim_request_id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
    found_item_id INT UNSIGNED NOT NULL,
    lost_item_id INT UNSIGNED NULL,
    claimant_user_id INT UNSIGNED NOT NULL,
    proof_details TEXT NULL,
    status ENUM('pending', 'approved', 'rejected', 'cancelled') NOT NULL DEFAULT 'pending',
    requested_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    reviewed_at TIMESTAMP NULL DEFAULT NULL,
    reviewed_by_user_id INT UNSIGNED NULL,
    CONSTRAINT uq_claim_unique_request UNIQUE (found_item_id, claimant_user_id),
    CONSTRAINT fk_claim_found_item
        FOREIGN KEY (found_item_id)
        REFERENCES found_item (found_item_id)
        ON UPDATE CASCADE
        ON DELETE CASCADE,
    CONSTRAINT fk_claim_lost_item
        FOREIGN KEY (lost_item_id)
        REFERENCES lost_item (lost_item_id)
        ON UPDATE CASCADE
        ON DELETE SET NULL,
    CONSTRAINT fk_claim_claimant
        FOREIGN KEY (claimant_user_id)
        REFERENCES `user` (user_id)
        ON UPDATE CASCADE
        ON DELETE RESTRICT,
    CONSTRAINT fk_claim_reviewer
        FOREIGN KEY (reviewed_by_user_id)
        REFERENCES `user` (user_id)
        ON UPDATE CASCADE
        ON DELETE SET NULL
) ENGINE=InnoDB;

CREATE INDEX idx_lost_item_status ON lost_item (status);
CREATE INDEX idx_lost_item_date_lost ON lost_item (date_lost);
CREATE INDEX idx_lost_item_category ON lost_item (category_id);
CREATE INDEX idx_found_item_status ON found_item (status);
CREATE INDEX idx_found_item_date_found ON found_item (date_found);
CREATE INDEX idx_found_item_category ON found_item (category_id);
CREATE INDEX idx_claim_request_status ON claim_request (status);
CREATE INDEX idx_claim_request_claimant ON claim_request (claimant_user_id);

INSERT INTO category (category_name) VALUES
    ('Electronics'),
    ('Documents'),
    ('Bags'),
    ('Books'),
    ('Keys'),
    ('Accessories'),
    ('Clothing'),
    ('Other');

INSERT INTO `user` (full_name, email, phone, password_hash, role) VALUES
    ('Ayaan Khan', 'ayaan.khan@college.edu', '9876543201', 'sample_hash_ayaan', 'student'),
    ('Nisha Verma', 'nisha.verma@college.edu', '9876543202', 'sample_hash_nisha', 'student'),
    ('Rohit Das', 'rohit.das@college.edu', '9876543203', 'sample_hash_rohit', 'staff'),
    ('Admin User', 'admin@college.edu', '9876543204', 'sample_hash_admin', 'admin');

INSERT INTO lost_item (
    reported_by_user_id,
    category_id,
    item_name,
    description,
    location_lost,
    date_lost,
    image_url,
    status
) VALUES
    (1, 1, 'Black Laptop', 'Dell Inspiron with college sticker', 'Library 2nd Floor', '2026-04-02', NULL, 'open'),
    (2, 2, 'Student ID Card', 'ID card in blue lanyard', 'Main Canteen', '2026-04-05', NULL, 'matched');

INSERT INTO found_item (
    reported_by_user_id,
    category_id,
    item_name,
    description,
    location_found,
    date_found,
    image_url,
    status
) VALUES
    (3, 1, 'Black Laptop', 'Found near reading area, sticker says CS Dept', 'Library 2nd Floor', '2026-04-03', NULL, 'available'),
    (1, 2, 'Student ID Card', 'Found near juice counter', 'Main Canteen', '2026-04-05', NULL, 'matched');

INSERT INTO claim_request (
    found_item_id,
    lost_item_id,
    claimant_user_id,
    proof_details,
    status,
    reviewed_at,
    reviewed_by_user_id
) VALUES
    (1, 1, 1, 'Can provide laptop wallpaper password and charger serial.', 'pending', NULL, NULL),
    (2, 2, 2, 'Card number and department details match.', 'approved', '2026-04-06 11:30:00', 4);
