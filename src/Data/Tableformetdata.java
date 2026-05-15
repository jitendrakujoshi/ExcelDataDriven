package Data;

import java.io.FileInputStream;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class Tableformetdata {

	public static void main(String[] args) {

		try {

			String filePath = "C:\\Users\\Lenovo\\OneDrive\\Desktop\\TestData.xlsx";

			FileInputStream fis = new FileInputStream(filePath);

			XSSFWorkbook workbook = new XSSFWorkbook(fis);

			XSSFSheet sheet = workbook.getSheetAt(1);

			int rows = sheet.getPhysicalNumberOfRows();

			// Formatter for proper Excel data
			DataFormatter formatter = new DataFormatter();

			System.out.println("------------------------------------------------------------");
			System.out.printf("%-10s %-15s %-10s %-15s%n",
					"St_ID", "St_Name", "Class", "Phone");
			System.out.println("------------------------------------------------------------");

			for (int i = 1; i < rows; i++) {

				XSSFRow row = sheet.getRow(i);

				String id = formatter.formatCellValue(row.getCell(0));
				String name = formatter.formatCellValue(row.getCell(1));
				String studentClass = formatter.formatCellValue(row.getCell(2));
				String phone = formatter.formatCellValue(row.getCell(3));

				System.out.printf("%-10s %-15s %-10s %-15s%n",
						id, name, studentClass, phone);
			}

			System.out.println("------------------------------------------------------------");

			workbook.close();
			fis.close();

		} catch (Exception e) {

			System.out.println(e.getMessage());
		}
	}
}