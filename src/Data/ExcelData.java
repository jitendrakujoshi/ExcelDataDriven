package Data;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
//jitendra branch
public class ExcelData {

	public static void main(String[] args) {

		try {

			// Excel file path
			String filePath = "C:\\Users\\Lenovo\\OneDrive\\Desktop\\TestData.xlsx";

			// FileInputStream
			FileInputStream fis = new FileInputStream(filePath);

			// Workbook
			XSSFWorkbook workbook = new XSSFWorkbook(fis);

			// Sheet
			XSSFSheet sheet = workbook.getSheetAt(1);

			// Total Rows
			int rows = sheet.getPhysicalNumberOfRows();

			// Loop Rows
			for (int i = 0; i < rows; i++) {

				XSSFRow row = sheet.getRow(i);

				// Total Columns
				int cols = row.getPhysicalNumberOfCells();

				// Loop Columns
				for (int j = 0; j < cols; j++) {

					XSSFCell cell = row.getCell(j);

					// Print Cell Data
					System.out.print(cell.toString() + "   ");
				}

				System.out.println();
			}

			// Close
			workbook.close();
			fis.close();

		} catch (Exception e) {

			System.out.println("Error Message: " + e.getMessage());
		}
	}
}