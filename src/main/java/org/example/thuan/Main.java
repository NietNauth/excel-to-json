package org.example.thuan;

import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

import com.fasterxml.jackson.databind.ObjectMapper;

import java.io.File;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

public class Main {
    public static void main(String[] args) throws Exception {
        Workbook workbook = WorkbookFactory.create(new File("F:\\java\\excel-to-json\\src\\main\\resources\\employees.xlsx"));
        Sheet sheet = workbook.getSheetAt(0);
        DataFormatter formatter = new DataFormatter();

        List<Map<String, String>> list = new ArrayList<>();
        Row header = sheet.getRow(0);

        for (int i = 1; i <= sheet.getLastRowNum(); i++) {
            Row row = sheet.getRow(i);
            if (row == null)
                continue;

            Map<String, String> obj = new LinkedHashMap<>();
            for (int j = 0; j < header.getLastCellNum(); j++) {
                obj.put(formatter.formatCellValue(header.getCell(j)),
                        formatter.formatCellValue(row.getCell(j)));
            }
            list.add(obj);
        }

        System.out.println(new ObjectMapper().writerWithDefaultPrettyPrinter().writeValueAsString(list));
        workbook.close();
    }
}