package org.excel;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ExcelReadandWrite {
	
	public static void main(String[] args) throws IOException {
		
		File f = new File("C:\\Users\\Keerthana\\eclipse\\java-2024-122\\eclipse\\Excel\\src\\test\\resources\\Book1.xlsx");
		
		//Write
		FileOutputStream o = new FileOutputStream(f);
		XSSFWorkbook ow = new XSSFWorkbook();
		XSSFSheet sheet_o = ow.createSheet("Details");
		XSSFRow row_o = sheet_o.createRow(0);
		XSSFCell cell_o = row_o.createCell(0);
		cell_o.setCellValue("Address");
		ow.write(o);
		ow.close();
		
		
		// Read
		FileInputStream f1 = new FileInputStream(f);
		XSSFWorkbook w = new XSSFWorkbook(f1);
		XSSFSheet sheet = w.getSheet("Details");
		
		/*for(Row row: sheet)
		{
			for(Cell cell: row)
			{
				switch (cell.getCellType()) {
				case STRING:
					System.out.print(cell.getStringCellValue()+"\t");
					break;
					
				case NUMERIC:
					System.out.print(cell.getNumericCellValue()+"\t");
					break;
					
				case BOOLEAN:
					System.out.print(cell.getBooleanCellValue()+"\t");
					break;
					
					
				default:
					System.out.println("\t");
					break;
				}
			}
			System.out.println();
		}*/
		XSSFRow row = sheet.getRow(0);
		XSSFCell cell = row.getCell(0);
		String s = cell.getStringCellValue();
		System.out.println(s);
		
		System.out.println("Hi");
		w.close();
		f1.close();
		
		
	}

}

//package org.excel;
//
//import java.io.File;
//import java.io.FileInputStream;
//import java.io.IOException;
//
//import org.apache.poi.xssf.usermodel.XSSFCell;
//import org.apache.poi.xssf.usermodel.XSSFRow;
//import org.apache.poi.xssf.usermodel.XSSFSheet;
//import org.apache.poi.xssf.usermodel.XSSFWorkbook;
//
//public class ExcelReadandWrite {
//    
//    public static void main(String[] args) throws IOException {
//        
//        File f = new File("C:\\Users\\Keerthana\\eclipse\\java-2024-122\\eclipse\\Excel\\src\\test\\resources\\Book1.xlsx");
//        FileInputStream f1 = new FileInputStream(f);
//        XSSFWorkbook w = new XSSFWorkbook(f1);
//        
//        // Get the sheet
//        XSSFSheet sheet = w.getSheet("Student");   // make sure sheet name matches
//        if (sheet == null) {
//            System.out.println("Sheet 'Student' not found!");
//            w.close();
//            f1.close();
//            return;
//        }
//        
//        // Get row 0
//        XSSFRow row = sheet.getRow(0);
//        if (row == null) {
//            System.out.println("Row 0 not found!");
//            w.close();
//            f1.close();
//            return;
//        }
//        
//        // Get cell 0
//        XSSFCell cell = row.getCell(0);
//        if (cell == null) {
//            System.out.println("Cell 0 not found!");
//            w.close();
//            f1.close();
//            return;
//        }
//        
//        // Print cell value
//        String s = cell.getStringCellValue();
//        System.out.println("Cell value: " + s);
//        
//        w.close();
//        f1.close();
//    }
//}

