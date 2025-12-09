package org.excel;

import java.io.File;
import java.io.IOException;

import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class FirstExcelWrite {

	public static void main(String[] args) throws InvalidFormatException, IOException {

		File f = new File("C:\\Users\\Keerthana\\eclipse\\java-2024-122\\eclipse\\Excel\\src\\test\\resources\\Book1.xlsx");
		XSSFWorkbook w = new XSSFWorkbook();
		XSSFSheet s = w.createSheet("Student");
		XSSFRow r = s.createRow(0);
		r.createCell(0).setCellValue(0);
		
		
		
		
		
	}

}
