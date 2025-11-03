-- Script de base de datos para el proyecto CRUD C# + MariaDB/MySQL
-- Crea la base y la tabla principal 'empleados' con campo de foto (BLOB)

-- Eliminar si existe (opcional, úsalo con cuidado)
-- DROP DATABASE IF EXISTS db_empresa;

CREATE DATABASE IF NOT EXISTS db_empresa
  CHARACTER SET utf8mb4
  COLLATE utf8mb4_general_ci;

USE db_empresa;

CREATE TABLE IF NOT EXISTS empleados (
  id INT NOT NULL AUTO_INCREMENT,
  nombre VARCHAR(60) NOT NULL,
  apellido VARCHAR(60) NOT NULL,
  foto LONGBLOB NULL,
  PRIMARY KEY (id)
) ENGINE=InnoDB;

-- Datos de ejemplo
INSERT INTO empleados (nombre, apellido) VALUES
('Ana', 'Pérez'),
('Luis', 'Martínez'),
('Sofía', 'García');
