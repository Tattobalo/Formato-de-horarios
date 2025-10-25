package poidemo;

import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.CreationHelper; // Necesario para formato de fecha
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.streaming.SXSSFSheet;

import java.io.FileOutputStream;
import java.io.IOException;
import java.util.Date;
import java.time.ZoneId; // Necesario para convertir LocalDate a Date

public class PrototipoHorarios {

    // Definición de la posición de inicio de la tabla
    // START_ROW = 11 (Fila 12 de Excel, base 0)
    private static final int START_ROW = 11; 
    private static final int START_COL = 0; 
    private static final String TITULO = "Ejemplo_Streaming"; 
    
    // La variable 'workbook' ya no es estática aquí; se crea y pasa en createExcelFile.
    // private static Workbook workbook; // Eliminamos esta variable estática global.

    public static void main(String[] args) {
        System.out.println("--- Iniciando creación de archivos Excel ---");

        createExcelFile(TITULO + ".xlsx", "SXSSFWorkbook");

        System.out.println("--- Proceso finalizado ---");
    }

    public static void createExcelFile(String fileName, String workbookType) {
        
        // 1. CREACIÓN DEL WORKBOOK (SXSSFWorkbook para streaming)
        Workbook workbook = new SXSSFWorkbook(100);

        // 2. CREACIÓN DEL SHEET
        Sheet sheet = workbook.createSheet("Muestra " + workbookType);

        // --- CONFIGURACIÓN OBLIGATORIA PARA SXSSFWorkbook ---
        if (workbook instanceof SXSSFWorkbook) {
            // Habilita el rastreo de columnas ANTES de crear cualquier fila
            ((SXSSFSheet) sheet).trackAllColumnsForAutoSizing();
        }
        
        // 3. CREACIÓN DE ESTILOS
        CellStyle headerStyle = crearEstiloEncabezado(workbook);
        CellStyle dateStyle = crearEstiloFecha(workbook); // Nuevo estilo para fechas

        // Datos para escribir
        String[] headers = {"ID", "Descripción del Producto", "Valor Unitario", "Fecha"};
        // Nota: java.time.LocalDate es compatible con POI, pero es mejor usar java.util.Date
        // o convertirlo con ZoneId para asegurar compatibilidad y formato correcto.
        Object[][] data = {
            {101, "Laptop de 15 pulgadas", 1250.75, java.time.LocalDate.now()},
            {102, "Monitor 4K", 350.00, java.time.LocalDate.now().minusDays(1)},
            {103, "Mouse Inalámbrico", 25, java.time.LocalDate.now().minusDays(2)}
        };

        // =========================================================================
        // 4. CREACIÓN DE FILAS Y CELDAS
        // =========================================================================
        crearEncabezado(headers, sheet, headerStyle);
        crearCuerpo(data, sheet, dateStyle); // Pasamos el estilo de fecha
        ajustarContenido(headers, sheet);

        // =========================================================================
        // 6. ESCRITURA Y CIERRE
        // =========================================================================
        try (FileOutputStream outputStream = new FileOutputStream(fileName)) {
            workbook.write(outputStream);
            System.out.println("Archivo creado exitosamente con " + workbookType + ": " + fileName + " ✅");
        } catch (IOException e) {
            System.err.println("Error al escribir el archivo: " + e.getMessage());
        } finally {
            try {
                if (workbook instanceof SXSSFWorkbook) {
                    ((SXSSFWorkbook) workbook).dispose(); // Liberar recursos temporales de streaming
                }
                workbook.close();
            } catch (IOException e) {
                e.printStackTrace();
            }
        }
    }

    /**
     * Crea la fila de encabezados en START_ROW (Fila 12).
     */
    private static void crearEncabezado(String[] headers, Sheet sheet, CellStyle headerStyle) {
        // Inicializa el contador de filas en la posición de inicio
        int rowNum = START_ROW;
        Row headerRow = sheet.createRow(rowNum); // Fila de Encabezados (índice 11)
        int currentHeaderCol = START_COL; 

        for (String header : headers) {
            Cell cell = headerRow.createCell(currentHeaderCol++);
            cell.setCellValue(header);
            cell.setCellStyle(headerStyle);
        }
    }

    /**
     * Crea las filas de datos a partir de START_ROW + 1.
     */
    private static void crearCuerpo(Object[][] data, Sheet sheet, CellStyle dateStyle) {
        // ¡CORRECCIÓN CRÍTICA!
        // Iniciamos el contador de filas en START_ROW + 1 para no SOBREESCRIBIR el encabezado.
        int rowNum = START_ROW + 1; 
        
        for (Object[] rowData : data) {
            Row row = sheet.createRow(rowNum++);
            int dataColNum = START_COL; 

            for (Object field : rowData) {
                Cell cell = row.createCell(dataColNum++);

                // Establecer el valor de la celda según el tipo de objeto
                if (field instanceof Integer) {
                    cell.setCellValue((Integer) field);
                } else if (field instanceof Double) {
                    cell.setCellValue((Double) field);
                } else if (field instanceof String) {
                    cell.setCellValue((String) field);
                } else if (field instanceof java.time.LocalDate) {
                    // ¡CORRECCIÓN CRÍTICA! 
                    // 1. Convertir java.time.LocalDate a java.util.Date.
                    Date date = Date.from(((java.time.LocalDate) field).atStartOfDay(ZoneId.systemDefault()).toInstant());
                    cell.setCellValue(date);
                    // 2. Aplicar el estilo de fecha para que Excel lo reconozca como tal.
                    cell.setCellStyle(dateStyle);
                }
            }
        }
    }

    /**
     * Ajusta el ancho de las columnas.
     */
    private static void ajustarContenido(String[] headers, Sheet sheet) {
        for (int i = 0; i < headers.length; i++) {
            // El índice de columna absoluto es START_COL + el índice relativo (i)
            sheet.autoSizeColumn(START_COL + i);
        }
    }

    /**
     * Crea y devuelve el estilo para el encabezado.
     * ¡CORRECCIÓN CRÍTICA! Hecho STATIC.
     */
    private static CellStyle crearEstiloEncabezado(Workbook workbook) {
        CellStyle headerStyle = workbook.createCellStyle();
        Font headerFont = workbook.createFont();
        headerFont.setBold(true);
        headerFont.setColor(IndexedColors.WHITE.getIndex());
        headerStyle.setFont(headerFont);
        headerStyle.setFillForegroundColor(IndexedColors.BLUE.getIndex());
        headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        
        return headerStyle;
    }
    
    /**
     * Nuevo método para crear el estilo de fecha.
     */
    private static CellStyle crearEstiloFecha(Workbook workbook) {
        CreationHelper createHelper = workbook.getCreationHelper();
        CellStyle dateStyle = workbook.createCellStyle();
        // Define el formato de fecha (puedes cambiarlo a "dd-mm-yyyy" si lo prefieres)
        dateStyle.setDataFormat(createHelper.createDataFormat().getFormat("yyyy-mm-dd")); 
        return dateStyle;
    }
}