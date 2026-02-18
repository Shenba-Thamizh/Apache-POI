package excelOperations;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ReadOperations {

	/**
	 * use this method to read the complete excel file
	 * 
	 * @param filePath
	 * @param sheetName
	 * @throws IOException
	 */
	public void readCompleteExcel(String filePath, String sheetName) throws IOException {

		/*
		 * Step - 1 : Read the excel file using FileInputStream to obtain input bytes from a file.
		 * a. Create the object of File b. Create the object of FileInputStream
		 */
		File fileobj = new File(filePath);
		FileInputStream fin = new FileInputStream(fileobj);


		/* Step - 2 : Create Workbook instance holding reference to .xlsx file */
		XSSFWorkbook workbook = new XSSFWorkbook(fin);


		/*
		 * Step - 3 : Get first/desired sheet from the workbook
		 */
		XSSFSheet sheet = workbook.getSheet(sheetName);

		/* Step - 4 : Get the last row number */
		int rownum = sheet.getLastRowNum();

		/*
		 * Step - 5 : Get the last cell number
		 */
		int colnum = sheet.getRow(1).getLastCellNum();

		/*
		 * Step - 6 : Use a for each loop to iterate the row a. get the row b. using for each loop
		 * iterate over Cell of the row c. using switch statement check Cell type d. print the cell
		 * value
		 *
		 */
		for(int outer=0; outer<=rownum; outer++){
			Row row = sheet.getRow(outer);
			for(int inner=0; inner<colnum; inner++){
				Cell cell = row.getCell(inner);
				switch(cell.getCellType()){
					case STRING: System.out.println(cell.getStringCellValue());
					break;
					case NUMERIC: System.out.println(cell.getNumericCellValue());
					break;
					case BOOLEAN: System.out.println(cell.getBooleanCellValue());
					break;
					default:
					System.out.println(cell.getCellType());
					break;

				}
				System.out.print("||");

			}
			System.out.println();
		}
		System.out.println("\n");
	}

	/**
	 * use this method to read the row values from excel
	 * 
	 * @param filePath
	 * @param sheetName
	 * @param rowIndex
	 * @throws IOException
	 */
	public void getRowValue(String filePath, String sheetName, int rowIndex) throws IOException {
		/*
		 * Step - 1 : Read the excel file using FileInputStream to obtain input bytes from a file.
		 * a. Create the object of File b. Create the object of FileInputStream
		 */
		File fileobj = new File(filePath);
		FileInputStream fin = new FileInputStream(fileobj);


		/* Step - 2 : Create Workbook instance holding reference to .xlsx file */
		XSSFWorkbook workbook = new XSSFWorkbook(fin);


		/*
		 * Step - 3 : Get first/desired sheet from the workbook
		 */
		XSSFSheet sheet = workbook.getSheet(sheetName);

		/* Step - 4 : Get the desire row */
		Row row = sheet.getRow(rowIndex);

		/*
		 * Step - 5 : Iterate over over each Cell using for each loop a. using switch statement
		 * check Cell type b. print the cell value
		 */
		for(Cell cell: row){
			switch(cell.getCellType()){
				case STRING: System.out.println(cell.getStringCellValue());
					break;
					case NUMERIC: System.out.println(cell.getNumericCellValue());
					break;
					case BOOLEAN: System.out.println(cell.getBooleanCellValue());
					break;
					default:
					System.out.println(cell.getCellType());
					break;

			}
			System.out.print("||");
		}
		System.out.println();
	}

	/**
	 * use this method to read column value
	 *
	 * @param filePath
	 * @param sheetName
	 * @param columnIndex
	 * @throws IOException
	 */
	public void getColunmValue(String filePath, String sheetName, int columnIndex)
			throws IOException {

		/*
		 * Step - 1 : Read the excel file using FileInputStream to obtain input bytes from a file.
		 * a. Create the object of File b. Create the object of FileInputStream
		 */
		File fileobj = new File(filePath);
		FileInputStream fin = new FileInputStream(fileobj);


		/* Step - 2 : Create Workbook instance holding reference to .xlsx file */
		XSSFWorkbook workbook = new XSSFWorkbook(fin);

		/*
		 * Step - 3 : Get first/desired sheet from the workbook
		 */
		XSSFSheet sheet = workbook.getSheet(sheetName);

		/*
		 * Step - 4 : Using for each loop iterate over each row a. using for each loop iterate over
		 * each Cell of row b. Compare the column index for which you want print the values. if,
		 * match found print the cell value
		 */
		int rownum = sheet.getLastRowNum();
		int colnum = sheet.getRow(1).getLastCellNum();

		for(int outer=0; outer<=rownum; outer++){
			Row row = sheet.getRow(outer);
			for(int inner=0; inner<colnum; inner++){
				
				if(inner == columnIndex){
					Cell cell = row.getCell(inner);
					switch(cell.getCellType()){
						case STRING: System.out.println(cell.getStringCellValue());
						break;
						case NUMERIC: System.out.println(cell.getNumericCellValue());
						break;
						case BOOLEAN: System.out.println(cell.getBooleanCellValue());
						break;
						default:
						System.out.println(cell.getCellType());
						break;
					}
	
				}

			}
		}
		
	}

	/**
	 * use this method to read a particular Cell value
	 * 
	 * @param filePath
	 * @param sheetName
	 * @param rowIndex
	 * @param colIndex
	 * @throws IOException
	 */
// 	public void getCellValue(String filePath, String sheetName, int rowIndex, int colIndex)
// 			throws IOException {

// 		/*
// 		 * Step - 1 : Read the excel file using FileInputStream to obtain input bytes from a file.
// 		 * a. Create the object of File b. Create the object of FileInputStream
// 		 */
// 		File fileobj = new File(filePath);
// 		FileInputStream fin = new FileInputStream(fileobj);

// 		/* Step - 2 : Create Workbook instance holding reference to .xlsx file */
// 		XSSFWorkbook workbook = new XSSFWorkbook(fin);

// 		/*
// 		 * Step - 3 : Get first/desired sheet from the workbook
// 		 */
// 		XSSFSheet sheet = workbook.getSheet(sheetName);

// 		/*
// 		 * Step - 4 : Get the row from which you want to read the cell data
// 		 * 
// 		 */
// 		Row row = sheet.getRow(rowIndex);
// 		if (row == null) { 
// 			System.out.println("Row " + rowIndex + " does not exist."); 
// 			return;
// 		}

// 		/* Step - 5 : Get the Cell value by passing the column index */
		
//         Cell cell = row.getCell(colIndex);
// 		if (cell == null) { 
// 			System.out.println("Cell at row " + rowIndex + ", column " + colIndex + " is empty."); 
// 			return;
// 		}

// 		/* Step - 6 : Print the cell value */
		
// switch (cell.getCellType()) {
//     case STRING:
//         System.out.print(cell.getStringCellValue());
//         break;
//     case NUMERIC:
//         System.out.print(cell.getNumericCellValue());
//         break;
//     case BOOLEAN:
//         System.out.print(cell.getBooleanCellValue());
//         break;
//     default:
// 	System.out.print("Unsupported cell type: " + cell.getCellType());
//         break;

// 	}
// }
public void getCellValue(String filePath, String sheetName, int rowIndex, int colIndex)
        throws IOException {

    try (FileInputStream fin = new FileInputStream(new File(filePath));
         XSSFWorkbook workbook = new XSSFWorkbook(fin)) {

        XSSFSheet sheet = workbook.getSheet(sheetName);
        if (sheet == null) {
            System.out.println("Sheet " + sheetName + " not found.");
            return;
        }

        Row row = sheet.getRow(rowIndex);
        if (row == null) {
            System.out.println("Row " + rowIndex + " does not exist.");
            return;
        }

        Cell cell = row.getCell(colIndex);
        if (cell == null) {
            System.out.println("Cell at row " + rowIndex + ", column " + colIndex + " is empty.");
            return;
        }

        switch (cell.getCellType()) {
            case STRING:
                System.out.print(cell.getStringCellValue());
                break;
            case NUMERIC:
                if (org.apache.poi.ss.usermodel.DateUtil.isCellDateFormatted(cell)) {
                    System.out.print(cell.getDateCellValue());
                } else {
                    System.out.print(cell.getNumericCellValue());
                }
                break;
            case BOOLEAN:
                System.out.print(cell.getBooleanCellValue());
                break;
            default:
                System.out.print("Unsupported cell type: " + cell.getCellType());
                break;
        }
    }
}


	public void run() throws IOException {
		// Call the desired methods
		String filepath = "/home/crio-user/workspace/bytes/me_apache_poi/APACHE_POI/lib/src/main/resources/Activity.xlsx";
		String sheetname = "Country Population";
		readCompleteExcel(filepath, sheetname);
		getRowValue(filepath, sheetname, 4);
		getColunmValue(filepath, sheetname, 3);
		getCellValue(filepath, sheetname, 0, 0); // India
		getCellValue(filepath, sheetname, 0, 1); // Delhi
		getCellValue(filepath, sheetname, 1, 2); // 6.74 (France)
		getCellValue(filepath, sheetname, 2, 2); // 1.16 (Belgium)
		getCellValue(filepath, sheetname, 3, 3); // 17-02-2021 (Italy survey date)

	}
}
