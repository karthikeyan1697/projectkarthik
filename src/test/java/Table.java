import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;


public class Table {
	public static void main(String[] args) throws IOException {
		File f = new File("C:\\Users\\karth\\eclipse-workspace\\Table\\src\\test\\resources\\excel\\random_data.xlsx");
		FileInputStream fi = new FileInputStream(f);
		Workbook w = new XSSFWorkbook(fi);
		
		Sheet sh = w.getSheet("Sheet");
		
		Row r = sh.getRow(1);
		
		Cell c = r.getCell(0);
		
		System.out.println(c);
		
		System.out.println("----row and cell------");

		int pr = sh.getPhysicalNumberOfRows();
		System.out.println(pr);
		
		int pc = r.getPhysicalNumberOfCells();
		System.out.println(pc);
		
		System.out.println("-----1 row----");
		
		for(int i=0;i<r.getPhysicalNumberOfCells();i++) {
			System.out.println(r.getCell(i));
		}
		
		System.out.println("----all row----");
		
		for (int i=0;i<sh.getPhysicalNumberOfRows();i++) {
			Row r1 = sh.getRow(i);
			for(int j=0;j<r1.getPhysicalNumberOfCells();j++) {
				System.out.print(r1.getCell(j));
			}
			System.out.println(i);
		}
		
		System.out.println("-----cell type----");
		CellType cellType = c.getCellType();
		System.out.println(cellType);	
		 System.out.println("Sathish");
		
		
		// 0 ----number/date  //1------String / char

		
	}
	}
		
		
		
		
		
		
