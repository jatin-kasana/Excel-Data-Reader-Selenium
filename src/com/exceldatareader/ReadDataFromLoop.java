package com.exceldatareader;

import java.io.File;
import java.io.FileInputStream;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ReadDataFromLoop {

	public static void main(String[] args) throws Exception{
		File src = new File(".\\Apache Test Data\\Apache-Test-Data.xlsx");
		FileInputStream fis = new FileInputStream(src);
		XSSFWorkbook wb = new XSSFWorkbook(fis);
		XSSFSheet sheet1 = wb.getSheetAt(0);
		
		
		int rowCnt = sheet1.getLastRowNum();
		System.out.println("Total Rows in ExcelSheet ...." + rowCnt);
		
		
		for(int i = 0; i <= rowCnt; ++i) {
			String data = sheet1.getRow(i).getCell(0).getStringCellValue();
			System.out.println("Data from Row " + i + " is ...." + data);
		}
		
		wb.close();
	}

}
