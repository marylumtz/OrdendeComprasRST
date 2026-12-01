package com.mycompany.ocxrst.repository;

import com.mycompany.ocxrst.config.PostgreSQLConfig;
import com.mycompany.ocxrst.model.Usuario;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.Optional;

public final class PostgreSQLUsuarioRepository {

    private static final String CREAR_TABLA = """
            CREATE TABLE IF NOT EXISTS usuarios (
                id BIGSERIAL PRIMARY KEY,
                usuario VARCHAR(100) NOT NULL UNIQUE,
                contrasena VARCHAR(255) NOT NULL,
                nombre VARCHAR(200) NOT NULL DEFAULT '',
                area VARCHAR(150),
                puesto VARCHAR(150),
                correo VARCHAR(200),
                estado VARCHAR(30) NOT NULL DEFAULT 'Activo'
            )
            """;

    public Optional<Usuario> autenticar(String usuario, String contrasena) {
        try (Connection conexion = abrirConexion()) {
            prepararTabla(conexion);
            String sql = "SELECT usuario, nombre FROM usuarios "
                    + "WHERE usuario = ? AND contrasena = ? AND estado = 'Activo'";
            try (PreparedStatement sentencia = conexion.prepareStatement(sql)) {
                sentencia.setString(1, usuario);
                sentencia.setString(2, contrasena);
                try (ResultSet resultado = sentencia.executeQuery()) {
                    if (resultado.next()) {
                        return Optional.of(new Usuario(
                                resultado.getString("usuario"),
                                resultado.getString("nombre")));
                    }
                    return Optional.empty();
                }
            }
        } catch (SQLException ex) {
            throw new IllegalStateException("No se pudo consultar PostgreSQL.", ex);
        }
    }

    public Optional<Usuario> buscarPorUsuario(String usuario) {
        try (Connection conexion = abrirConexion()) {
            prepararTabla(conexion);
            String sql = "SELECT usuario, nombre FROM usuarios WHERE usuario = ?";
            try (PreparedStatement sentencia = conexion.prepareStatement(sql)) {
                sentencia.setString(1, usuario);
                try (ResultSet resultado = sentencia.executeQuery()) {
                    if (resultado.next()) {
                        return Optional.of(new Usuario(
                                resultado.getString("usuario"),
                                resultado.getString("nombre")));
                    }
                    return Optional.empty();
                }
            }
        } catch (SQLException ex) {
            throw new IllegalStateException("No se pudo consultar PostgreSQL.", ex);
        }
    }

    private Connection abrirConexion() throws SQLException {
        return DriverManager.getConnection(
                PostgreSQLConfig.url(),
                PostgreSQLConfig.usuario(),
                PostgreSQLConfig.contrasena());
    }

    private void prepararTabla(Connection conexion) throws SQLException {
        try (Statement sentencia = conexion.createStatement()) {
            sentencia.executeUpdate(CREAR_TABLA);
        }
    }
}
