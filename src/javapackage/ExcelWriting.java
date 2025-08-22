package javapackage;
	import org.apache.poi.ss.usermodel.*;
	import org.apache.poi.xssf.usermodel.XSSFWorkbook;
	import java.io.FileOutputStream;
	import java.io.IOException;
public class ExcelWriting {
	    public static void main1(String[] args) {
	        // Create a new workbook
	        Workbook workbook = new XSSFWorkbook();
	        // Create a new sheet with the name "Sheet1"
	        Sheet sheet = workbook.createSheet("Sheet1");
	        // Create header row
	        Row header = sheet.createRow(0);
	        header.createCell(0).setCellValue("Name");
	        header.createCell(1).setCellValue("Age");
	        header.createCell(2).setCellValue("Email");
	        // Data rows
	        Object[][] data = {
	                {"John Doe",   30,   "john@test.com"},
	                {"Jane Doe",   28,   "john@test.com"},
	                {"Bob Smith",  35,   "jacky@example.com"},
	                {"Swapnil",    37,   "swapnil@example.com"}
	        };
	         int rowNum = 1;
	        for (Object[] rowData : data) {
	            Row row = sheet.createRow(rowNum++);
	            int colNum = 0;
	            for (Object field : rowData) {
	                Cell cell = row.createCell(colNum++);
	                if (field instanceof String) {
	                    cell.setCellValue((String) field);
	                } else if (field instanceof Integer) {
	                    cell.setCellValue((Integer) field);
	                }
	            }
	        }
	        // Write the data to Excel file
	        try (FileOutputStream fileOut = new FileOutputStream("StudentData.xlsx")) {
	            workbook.write(fileOut);
	            workbook.close();
	            System.out.println("Excel file created successfully!");
	        } catch (IOException e) {
	            e.printStackTrace();
	        }
	    }
	
		    }
		

	


