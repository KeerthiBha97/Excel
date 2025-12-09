package org.excel;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ReadFile {

    public static void main(String[] args) throws IOException {

        File f = new File("C:\\Users\\Keerthana\\eclipse\\java-2024-122\\eclipse\\Excel\\src\\test\\resources\\Book1.xlsx");

        
      
        
        
        FileInputStream f1 = new FileInputStream(f);
        XSSFWorkbook w = new XSSFWorkbook(f1);
        XSSFSheet sheet = w.getSheet("Details");

        // ✅ Use Apache POI's DataFormatter — keeps date & number formats same as Excel
        DataFormatter formatter = new DataFormatter();

        // Loop through all rows and cells
        for (Row row : sheet) {
            for (Cell cell : row) {
                String cellValue = formatter.formatCellValue(cell);
                System.out.print(cellValue + "\t");
            }
            System.out.println();
        }

        // Close resources
        w.close();
        f1.close();
    }
}
