package com.mycompany.ocxrst.service;

import java.io.FileInputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public final class CatalogoExcelService {

    public List<String> leerColumna(String ruta, int columna) throws IOException {
        List<String> valores = new ArrayList<>();
        for (String[] fila : leerFilas(ruta, columna)) {
            if (!fila[0].isEmpty()) {
                valores.add(fila[0]);
            }
        }
        return valores;
    }

    public List<String[]> leerFilas(String ruta, int... columnas) throws IOException {
        List<String[]> filas = new ArrayList<>();
        try (FileInputStream archivo = new FileInputStream(ruta);
                Workbook workbook = new XSSFWorkbook(archivo)) {
            Sheet hoja = workbook.getSheetAt(0);
            for (Row fila : hoja) {
                if (fila.getRowNum() == 0) {
                    continue;
                }

                String[] valores = new String[columnas.length];
                for (int i = 0; i < columnas.length; i++) {
                    org.apache.poi.ss.usermodel.Cell celda = fila.getCell(columnas[i]);
                    valores[i] = celda == null ? "" : celda.toString();
                }
                filas.add(valores);
            }
        }
        return filas;
    }
}
