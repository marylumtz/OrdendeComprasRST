package com.mycompany.ocxrst.config;

public final class PostgreSQLConfig {

    private PostgreSQLConfig() {
    }

    public static boolean estaConfigurado() {
        return valor("OCXRST_DB_PASSWORD") != null;
    }

    public static String url() {
        return "jdbc:postgresql://" + valorODefecto("OCXRST_DB_HOST", "localhost")
                + ":" + valorODefecto("OCXRST_DB_PORT", "5432")
                + "/" + valorODefecto("OCXRST_DB_NAME", "ocxrstbase");
    }

    public static String usuario() {
        return valorODefecto("OCXRST_DB_USER", "postgres");
    }

    public static String contrasena() {
        String contrasena = valor("OCXRST_DB_PASSWORD");
        if (contrasena == null) {
            throw new IllegalStateException(
                    "Configure la variable de entorno OCXRST_DB_PASSWORD para usar PostgreSQL.");
        }
        return contrasena;
    }

    private static String valorODefecto(String nombre, String defecto) {
        String valor = valor(nombre);
        return valor == null ? defecto : valor;
    }

    private static String valor(String nombre) {
        String valor = System.getenv(nombre);
        if (valor == null || valor.isBlank()) {
            return null;
        }
        return valor.trim();
    }
}
