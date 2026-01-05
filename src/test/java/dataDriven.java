import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.util.NumberToTextConverter;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.util.ArrayList;
import java.util.Iterator;

public class dataDriven {

    public ArrayList<String> getData(String testcaseName) throws IOException {
        ArrayList<String> a= new ArrayList<String>();

        FileInputStream fis = new FileInputStream("C:\\Users\\Promod\\Downloads\\demoData1.xlsx");
        XSSFWorkbook workbook=new XSSFWorkbook(fis);

        int sheets=workbook.getNumberOfSheets();
        for(int i=0;i<sheets;i++){
            if(workbook.getSheetName(i).equalsIgnoreCase("Sheet1")){
                XSSFSheet sheet=workbook.getSheetAt(i);

                Iterator<Row> rows=sheet.iterator(); //sheet is collection of rows
                Row firstRow= rows.next();
                Iterator<Cell> cells=firstRow.cellIterator(); //row is collection of cells
                int k=0;
                int column=0;
                while(cells.hasNext()){
                    Cell value= cells.next();
                    if(value.getStringCellValue().equalsIgnoreCase("TestCases")){
                        //desired column
                        column=k;
                    }
                    k++;
                }
                System.out.println(column);
//                when column is identified then scan testcases row to identofy "purchase" then itereate through that row
                while(rows.hasNext()){

                    Row r= rows.next();
                    if(r.getCell(column).getStringCellValue().equalsIgnoreCase(testcaseName)){
//                        after you grab puchase row itereate on row values
                        Iterator <Cell> cv= r.cellIterator();
                        while (cv.hasNext()){
                            Cell c= cv.next();
                            if(c.getCellType()== CellType.STRING) {
//                            System.out.println(cv.next().getStringCellValue());
                                a.add(c.getStringCellValue());
                            }else{

                               a.add( NumberToTextConverter.toText((c.getNumericCellValue())));

                            }
                        }

                    }

                }
            }
        }
//        return a;
        return a;
    }
    public static void main(String[] args) throws IOException {



    }
}
