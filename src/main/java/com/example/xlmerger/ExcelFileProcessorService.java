package com.example.xlmerger;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.core.io.ClassPathResource;
import org.springframework.stereotype.Service;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.time.LocalDate;
import java.time.YearMonth;
import java.time.format.DateTimeFormatter;
import java.util.*;
import java.util.stream.Stream;

@Service
class ExcelFileProcessorService {

    private static final DateTimeFormatter DATE_FORMATTER = DateTimeFormatter.ofPattern("dd-MM-yyyy");
    private static final String PAYMENT_DATE_COLUMN_HEADER = "PAYMENT_DATE";
    private static final String OUTPUT_DIR = "merged_output";
    private static final String OUTPUT_FILE_PREFIX = "payments_part_";
    private static final int MAX_ROWS_PER_WORKBOOK = 21; // Limit is 9 lakhs

    // Instance variables to manage the current state of the output workbook
    private Workbook currentWorkbook;
    private Sheet currentSheet;
    private int currentRowCount = 0;
    private int outputWorkbookIndex = 1;

    public void mergeFiles(String inputDirectoryPath) {
        File inputDirFile;
        try {
            ClassPathResource classPathResource = new ClassPathResource(inputDirectoryPath);
            inputDirFile = classPathResource.getFile();
        } catch (IOException e) {
            System.err.println("Error locating resource directory: " + e.getMessage());
            return;
        }
        Path inputDir = inputDirFile.toPath();

        if (!Files.isDirectory(inputDir)) {
            System.err.println("Input path is not a valid directory: " + inputDirectoryPath);
            return;
        }

        Path outputDir = Paths.get(OUTPUT_DIR);
        try {
            Files.createDirectories(outputDir);
        } catch (IOException e) {
            System.err.println("Error creating output directory: " + e.getMessage());
            return;
        }

        // Initialize the first output workbook
        createNewWorkbook();

        try (Stream<Path> files = Files.list(inputDir)) {
            // Process each file in the input directory. We sort by file name to ensure chronological order.
            files.filter(Files::isRegularFile)
                    .sorted() // Assuming file names are chronologically sortable
                    .forEach(this::processFile);
        } catch (IOException e) {
            System.err.println("Error listing files in the input directory: " + e.getMessage());
        } finally {
            // Write the final workbook to disk and close it
            closeAndSaveCurrentWorkbook();
        }
    }

    private void processFile(Path filePath) {
        System.out.println("Processing file: " + filePath.getFileName());

        // A temporary map to hold rows from a single file, grouped by month
        Map<YearMonth, List<Row>> monthlyRowsBuffer = new HashMap<>();
        Row headerRow = null;

        try (FileInputStream fis = new FileInputStream(filePath.toFile())) {
            try (Workbook sourceWorkbook = WorkbookFactory.create(fis)) {
                Sheet sourceSheet = sourceWorkbook.getSheetAt(0);
                if (sourceSheet == null || sourceSheet.getLastRowNum() < 1) {
                    System.err.println("Skipping empty file: " + filePath.getFileName());
                    return;
                }

                headerRow = sourceSheet.getRow(0);
                int paymentDateColumnIndex = getPaymentDateColumnIndex(headerRow);
                if (paymentDateColumnIndex == -1) {
                    System.err.println("PAYMENT_DATE column not found in " + filePath.getFileName() + ". Skipping file.");
                    return;
                }

                // Read all rows from the source file into a buffer
                for (int i = 1; i <= sourceSheet.getLastRowNum(); i++) {
                    Row sourceRow = sourceSheet.getRow(i);
                    if (sourceRow == null) {
                        continue;
                    }

                    Cell dateCell = sourceRow.getCell(paymentDateColumnIndex);
                    if (dateCell == null) {
                        continue;
                    }

                    try {
                        LocalDate paymentDate;
                        if (dateCell.getCellType() == CellType.STRING) {
                            paymentDate = LocalDate.parse(dateCell.getStringCellValue(), DATE_FORMATTER);
                        } else if (dateCell.getCellType() == CellType.NUMERIC && DateUtil.isCellDateFormatted(dateCell)) {
                            paymentDate = dateCell.getLocalDateTimeCellValue().toLocalDate();
                        } else {
                            // Skip row if date format is not recognized
                            continue;
                        }
                        YearMonth yearMonth = YearMonth.from(paymentDate);

                        // Store a cloned row in the buffer to avoid memory issues with the source workbook
                        Row clonedRow = cloneRow(sourceRow, headerRow.getLastCellNum());
                        monthlyRowsBuffer.computeIfAbsent(yearMonth, k -> new ArrayList<>()).add(clonedRow);

                    } catch (Exception e) {
                        System.err.println("Error processing row " + (i + 1) + " in file " + filePath.getFileName() + ": " + e.getMessage());
                    }
                }
            }
        } catch (IOException e) {
            System.err.println("Error processing file " + filePath.getFileName() + ": " + e.getMessage());
            return;
        }

        // Now process the buffered rows, grouping them by month
        // We sort the monthly keys to ensure chronological order of data in the output file
        List<YearMonth> sortedMonths = new ArrayList<>(monthlyRowsBuffer.keySet());
        sortedMonths.sort(Comparator.naturalOrder());

        for (YearMonth yearMonth : sortedMonths) {
            List<Row> rowsForMonth = monthlyRowsBuffer.get(yearMonth);

            // Check if adding this month's data exceeds the row limit
            if (currentRowCount + rowsForMonth.size() > MAX_ROWS_PER_WORKBOOK) {
                System.out.println("Row limit reached (" + currentRowCount + " rows). Starting a new workbook.");
                closeAndSaveCurrentWorkbook();
                createNewWorkbook();
            }

            // Append the header to the new workbook if it's the first time
            if (currentRowCount == 0 && headerRow != null) {
                writeHeaderRowToWorkbook(headerRow, currentWorkbook);
            }

            // Append the buffered rows for the month
            for (Row row : rowsForMonth) {
                writeRowToWorkbook(row, currentWorkbook);
            }

            currentRowCount += rowsForMonth.size();
        }
    }

    private void createNewWorkbook() {
        // Create the new workbook and sheet
        currentWorkbook = new XSSFWorkbook();
        currentSheet = currentWorkbook.createSheet("Payments");
        currentRowCount = 0;
    }

    private void closeAndSaveCurrentWorkbook() {
        if (currentWorkbook == null) {
            return;
        }

        String fileName = OUTPUT_FILE_PREFIX + outputWorkbookIndex + ".xlsx";
        Path outputDir = Paths.get(OUTPUT_DIR);
        File outputFile = outputDir.resolve(fileName).toFile();
        try (FileOutputStream fos = new FileOutputStream(outputFile)) {
            currentWorkbook.write(fos);
            System.out.println("Successfully wrote monthly file: " + fileName + " with " + currentRowCount + " rows.");
        } catch (IOException e) {
            System.err.println("Error writing workbook " + fileName + ": " + e.getMessage());
        } finally {
            try {
                currentWorkbook.close();
            } catch (IOException e) {
                System.err.println("Error closing workbook " + fileName + ": " + e.getMessage());
            }
        }
        outputWorkbookIndex++;
    }

    private int getPaymentDateColumnIndex(Row headerRow) {
        for (Cell cell : headerRow) {
            if (PAYMENT_DATE_COLUMN_HEADER.equals(cell.getStringCellValue())) {
                return cell.getColumnIndex();
            }
        }
        return -1;
    }

    // Creates a new Row with the same content as the sourceRow
    private Row cloneRow(Row sourceRow, int totalCells) {
        Row newRow = new XSSFWorkbook().createSheet().createRow(0); // Dummy workbook for row creation
        for (int i = 0; i < totalCells; i++) {
            Cell sourceCell = sourceRow.getCell(i);
            if (sourceCell != null) {
                Cell newCell = newRow.createCell(i);
                copyCell(sourceCell, newCell);
            }
        }
        return newRow;
    }

    private void writeHeaderRowToWorkbook(Row sourceHeaderRow, Workbook destinationWorkbook) {
        Sheet destinationSheet = destinationWorkbook.getSheetAt(0);
        int nextRowNum = destinationSheet.getLastRowNum() + 1;
        Row newRow = destinationSheet.createRow(nextRowNum);

        for (int i = 0; i < sourceHeaderRow.getLastCellNum(); i++) {
            Cell sourceCell = sourceHeaderRow.getCell(i);
            if (sourceCell != null) {
                Cell newCell = newRow.createCell(i);
                copyCell(sourceCell, newCell);
            }
        }
        currentRowCount++;
    }

    private void writeRowToWorkbook(Row sourceRow, Workbook destinationWorkbook) {
        Sheet destinationSheet = destinationWorkbook.getSheetAt(0);
        int nextRowNum = destinationSheet.getLastRowNum() + 1;
        Row newRow = destinationSheet.createRow(nextRowNum);

        // Copy cells from source to destination
        for (int i = 0; i < sourceRow.getLastCellNum(); i++) {
            Cell sourceCell = sourceRow.getCell(i);
            if (sourceCell != null) {
                Cell newCell = newRow.createCell(i);
                copyCell(sourceCell, newCell);
            }
        }
    }

    private void copyCell(Cell sourceCell, Cell destinationCell) {
        switch (sourceCell.getCellType()) {
            case STRING:
                destinationCell.setCellValue(sourceCell.getStringCellValue());
                break;
            case NUMERIC:
                destinationCell.setCellValue(sourceCell.getNumericCellValue());
                break;
            case BOOLEAN:
                destinationCell.setCellValue(sourceCell.getBooleanCellValue());
                break;
            default:
                // Handle other cell types as needed
                break;
        }
    }
}

