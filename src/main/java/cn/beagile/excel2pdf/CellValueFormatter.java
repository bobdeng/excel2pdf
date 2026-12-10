package cn.beagile.excel2pdf;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Workbook;

public class CellValueFormatter {
    private final DataFormatter dataFormatter = new DataFormatter();
    private final FormulaEvaluator formulaEvaluator;

    public CellValueFormatter(Workbook workbook) {
        this.formulaEvaluator = workbook.getCreationHelper().createFormulaEvaluator();
    }

    public String format(Cell cell) {
        if (cell == null) return " ";

        try {
            return dataFormatter.formatCellValue(cell, formulaEvaluator);
        } catch (Exception e) {
            return switch (cell.getCellType()) {
                case STRING -> cell.getStringCellValue();
                case NUMERIC -> formatNumericValue(cell.getNumericCellValue());
                case BOOLEAN -> String.valueOf(cell.getBooleanCellValue());
                case FORMULA -> handleFormulaCell(cell);
                default -> "";
            };
        }
    }

    private String formatNumericValue(double numericValue) {
        if (numericValue == Math.floor(numericValue)) {
            return String.valueOf((long) numericValue);
        } else {
            return String.valueOf(numericValue);
        }
    }

    private String handleFormulaCell(Cell cell) {
        try {
            return dataFormatter.formatCellValue(cell, formulaEvaluator);
        } catch (Exception ex) {
            try {
                CellType cachedType = cell.getCachedFormulaResultType();
                return switch (cachedType) {
                    case STRING -> cell.getStringCellValue();
                    case NUMERIC -> formatNumericValue(cell.getNumericCellValue());
                    case BOOLEAN -> String.valueOf(cell.getBooleanCellValue());
                    default -> cell.getCellFormula();
                };
            } catch (Exception fallbackEx) {
                return cell.getCellFormula();
            }
        }
    }
}
