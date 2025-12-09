package org.excel;
//
//import java.io.File;
//import java.io.FileInputStream;
//import java.io.FileOutputStream;
//import java.io.IOException;
//
//import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
//import org.apache.poi.ss.usermodel.Cell;
//import org.apache.poi.ss.usermodel.DataFormatter;
//import org.apache.poi.ss.usermodel.Row;
//import org.apache.poi.xssf.usermodel.XSSFCell;
//import org.apache.poi.xssf.usermodel.XSSFRow;
//import org.apache.poi.xssf.usermodel.XSSFSheet;
//import org.apache.poi.xssf.usermodel.XSSFWorkbook;
//
//public class WriteFile {
//
//	public static void main(String[] args) throws InvalidFormatException, IOException {
//
//		File f = new File("C:\\Users\\Keerthana\\eclipse\\java-2024-122\\eclipse\\Excel\\src\\test\\resources\\Book1.xlsx");
//		FileOutputStream o = new FileOutputStream(f);
//		XSSFWorkbook work = new XSSFWorkbook(f);
//		XSSFSheet sheet = work.getSheet("Details");
//		XSSFRow row_o = sheet.createRow(0);
//		XSSFCell cell_o = row_o.createCell(0);
//		cell_o.setCellValue("Python");
//		work.write(o);
//		work.close();
//		
//		
//	}
//
//}


import java.io.FileOutputStream;
import java.io.IOException;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class WriteFile {
    public static void main(String[] args) {
        // File path to save Excel
        String filePath = "C:\\Users\\Keerthana\\eclipse\\java-2024-122\\eclipse\\Excel\\src\\test\\resources\\Book1.xlsx";

        // Create a new workbook
        Workbook workbook = new XSSFWorkbook();

        // Create a new sheet
        Sheet sheet = workbook.createSheet("Details");

        // Create a row (index starts from 0)
        Row row = sheet.createRow(0);

        // Create cells and write data
        row.createCell(0).setCellValue("Name");
        row.createCell(1).setCellValue("Role");
        row.createCell(2).setCellValue("Location");
        row.createCell(3).setCellValue("Date");

        // Add another row
        Row row1 = sheet.createRow(1);
        row1.createCell(0).setCellValue("Keerthana");
        row1.createCell(1).setCellValue("Test Engineer");
        row1.createCell(2).setCellValue("Chennai");
        row1.createCell(3).setCellValue("07-11-2025");

        
        
        //Add another row
        
        Row row2 = sheet.createRow(2);
        row2.createCell(0).setCellValue("Bharath");
        row2.createCell(1).setCellValue("Test Engineer");
        row2.createCell(2).setCellValue("Chennai");
        row2.createCell(3).setCellValue("08-11-2025"); 
        // Auto-size columns
        for (int i = 0; i < 3; i++) {
            sheet.autoSizeColumn(i);
        }

        // Write the output to file
        try (FileOutputStream outputStream = new FileOutputStream(filePath)) {
            workbook.write(outputStream);
            workbook.close();
            System.out.println("✅ Excel file written successfully at: " + filePath);
        } catch (IOException e) {
            e.printStackTrace();
        }
    }
}

