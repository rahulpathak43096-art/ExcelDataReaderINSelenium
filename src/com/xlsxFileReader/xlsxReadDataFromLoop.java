package com.xlsxFileReader;

import java.io.File;
import java.io.FileInputStream;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class xlsxReadDataFromLoop {

	public static void main(String[] args) throws Exception {
		// TODO Auto-generated method stub
		File src=new File("D:\\SeleniumCompleteProgramm\\ExcelDataReaderINSelenium\\XlsxData\\TestData.xlsx");
		FileInputStream fis=new FileInputStream(src);
		XSSFWorkbook wb = new XSSFWorkbook(fis);
		XSSFSheet sheet1 = wb.getSheetAt(0);
		
		int rowCount = sheet1.getLastRowNum();
		System.out.println("Total Rows in ExcelSheet +++++...... " + rowCount);
		
		for(int i=0;i<=rowCount;i++) {
			String data0 = sheet1.getRow(i).getCell(0).getStringCellValue();
			System.out.println("Data from Row***.. "+ i +"is "+data0);
		}
		wb.close();
	}

}
