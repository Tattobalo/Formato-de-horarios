package poidemo; 

import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;      // Para formato .xls (antiguo)
import org.apache.poi.xssf.usermodel.XSSFWorkbook;      // Para formato .xlsx (moderno)
import org.apache.poi.xssf.streaming.SXSSFWorkbook;     // Para XLSX grande (Modo Streaming)
import org.apache.poi.xssf.streaming.SXSSFSheet;       // Clase para trabajar con Streaming Sheet

import java.io.FileOutputStream;
import java.io.IOException;

public class PoiDemo {

    public static void main(String[] args) {
        // Llama a la función para crear un archivo Excel con cada uno de los tres métodos.
        System.out.println("--- Iniciando creación de archivos Excel ---");
        
        // 1. Método HSSFWorkbook: crea el formato .xls (hasta 65k filas)
        createExcelFile("HSSF_Demo.xls", "HSSFWorkbook");
        
        // 2. Método XSSFWorkbook: crea el formato .xlsx (hasta 1M filas, consume mucha RAM)
        createExcelFile("XSSF_Demo.xlsx", "XSSFWorkbook");
        
        // 3. Método SXSSFWorkbook: crea el formato .xlsx (modo streaming, ideal para archivos GIGANTES)
        createExcelFile("SXSSF_Demo_Streaming.xlsx", "SXSSFWorkbook");
        
        System.out.println("--- Proceso finalizado ---");
    }

    public static void createExcelFile(String fileName, String workbookType) {
        Workbook workbook;

        // =========================================================================
        // 1. CREACIÓN DEL WORKBOOK (Selección del motor POI)
        // =========================================================================
        if (workbookType.equals("HSSFWorkbook")) {
            // HSSFWorkbook: Para archivos .xls. Rápido, pero limitado en filas.
            workbook = new HSSFWorkbook();
        } else if (workbookType.equals("XSSFWorkbook")) {
            // XSSFWorkbook: Para archivos .xlsx. Soporta todas las características, pero usa mucha RAM.
            workbook = new XSSFWorkbook();
        } else if (workbookType.equals("SXSSFWorkbook")) {
            // SXSSFWorkbook: Para .xlsx en modo Streaming. Ideal para Big Data.
            // El '100' indica cuántas filas se mantienen en RAM antes de escribir a disco (flush).
            workbook = new SXSSFWorkbook(100); 
        } else {
            System.err.println("Tipo de Workbook no reconocido.");
            return;
        }
        
        // =========================================================================
        // 2. CREACIÓN DEL SHEET (Hoja de cálculo)
        // =========================================================================
        Sheet sheet = workbook.createSheet("Muestra " + workbookType);
        
        // --- CONFIGURACIÓN ESPECIAL PARA SXSSFWorkbook ---
        if (workbook instanceof SXSSFWorkbook) {
            // Para poder usar autoSizeColumn en modo streaming, debemos indicarle a POI
            // que haga seguimiento de las columnas ANTES de escribir las filas.
            ((SXSSFSheet) sheet).trackAllColumnsForAutoSizing();
        }
        
        // =========================================================================
        // 3. CREACIÓN DE ESTILOS (Formato para los encabezados)
        // =========================================================================
        
        // A. Estilo de Celda
        CellStyle headerStyle = workbook.createCellStyle();
        // B. Estilo de Fuente
        Font headerFont = workbook.createFont();
        headerFont.setBold(true);
        headerFont.setColor(IndexedColors.WHITE.getIndex());
        // C. Aplicar Fuente y Colores al Estilo
        headerStyle.setFont(headerFont);
        headerStyle.setFillForegroundColor(IndexedColors.BLUE.getIndex());
        headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

        // Datos para escribir en el Excel
        String[] headers = {"ID", "Descripción del Producto", "Valor Unitario", "Fecha"};
        Object[][] data = {
                {101, "Laptop de 15 pulgadas", 1250.75, java.time.LocalDate.now()},
                {102, "Monitor 4K", 350.00, java.time.LocalDate.now().minusDays(1)},
                {103, "Mouse Inalámbrico", 25, java.time.LocalDate.now().minusDays(2)}
        };

        int rowNum = 0;
        
        // =========================================================================
        // 4. CREACIÓN DE FILAS Y CELDAS (Iteración)
        // =========================================================================
        
        // 4.1. Fila de Encabezados
        Row headerRow = sheet.createRow(rowNum++);
        for (int i = 0; i < headers.length; i++) {
            Cell cell = headerRow.createCell(i);
            cell.setCellValue(headers[i]);
            cell.setCellStyle(headerStyle); // Aplicar estilo de encabezado
        }

        // 4.2. Filas de Datos
        for (Object[] rowData : data) {
            Row row = sheet.createRow(rowNum++);
            int colNum = 0;
            
            for (Object field : rowData) {
                Cell cell = row.createCell(colNum++);
                
                // Establecer el valor de la celda según el tipo de objeto
                if (field instanceof Integer) {
                    cell.setCellValue((Integer) field);
                } else if (field instanceof Double) {
                    cell.setCellValue((Double) field);
                } else if (field instanceof String) {
                    cell.setCellValue((String) field);
                } else if (field instanceof java.time.LocalDate) {
                    // Manejar fechas (LocalDate)
                    cell.setCellValue((java.time.LocalDate) field);
                    
                    // Opcional: Aplicar formato de fecha (requiere CellStyle adicional)
                    // CellStyle dateStyle = workbook.createCellStyle();
                    // dateStyle.setDataFormat(workbook.getCreationHelper().createDataFormat().getFormat("yyyy/MM/dd"));
                    // cell.setCellStyle(dateStyle);
                }
            }
        }
        
        // Ajustar automáticamente el ancho de las columnas basado en el contenido
        for(int i = 0; i < headers.length; i++) {
            sheet.autoSizeColumn(i); 
        }

        // =========================================================================
        // 5. ESCRITURA Y CIERRE DEL WORKBOOK
        // =========================================================================
        try (FileOutputStream outputStream = new FileOutputStream(fileName)) {
            workbook.write(outputStream);
            System.out.println("Archivo creado exitosamente con " + workbookType + ": " + fileName + " ✅");
        } catch (IOException e) {
            System.err.println("Error al escribir el archivo: " + e.getMessage());
        } finally {
            try {
                // Si es SXSSFWorkbook, se debe disponer de los recursos temporales de disco.
                if (workbook instanceof SXSSFWorkbook) {
                    ((SXSSFWorkbook) workbook).dispose();
                }
                // Cerrar el libro de trabajo para liberar memoria
                workbook.close();
            } catch (IOException e) {
                e.printStackTrace();
            }
        }
    }
}