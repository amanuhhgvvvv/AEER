package com.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import javax.swing.*;
import java.awt.*;
import java.awt.event.ActionEvent;
import java.io.*;
import java.nio.file.*;
import java.text.SimpleDateFormat;
import java.util.*;
import java.util.List;
import java.util.stream.Collectors;

public class WaterLogger extends JFrame {

    private static final String[] LOCATIONS = {
            "Power Plant", "Plant Garage", "Drain A", "Drain B", "Drain C"
    };
    private static final String APP_FILENAME = System.getProperty("user.home")
            + File.separator + "ph_debit_data.xlsx";

    private JComboBox<String> locationBox;
    private JSpinner dateSpinner;
    private JTextField phField;
    private JTextField debitField;
    private JButton saveBtn;
    private JButton exportBtn;
    private XSSFWorkbook workbook;

    public WaterLogger() {
        super("Pencatat pH & Debit Air");
        initWorkbook();
        initUI();
        setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
        setSize(520, 260);
        setLocationRelativeTo(null);
    }

    private void initUI() {
        JPanel main = new JPanel(new GridBagLayout());
        GridBagConstraints c = new GridBagConstraints();
        c.insets = new Insets(8, 8, 8, 8);
        c.fill = GridBagConstraints.HORIZONTAL;

        // Lokasi
        c.gridx = 0; c.gridy = 0;
        main.add(new JLabel("Lokasi:"), c);
        locationBox = new JComboBox<>(LOCATIONS);
        c.gridx = 1; c.gridy = 0; c.gridwidth = 2;
        main.add(locationBox, c);
        c.gridwidth = 1;

        // Tanggal
        c.gridx = 0; c.gridy = 1;
        main.add(new JLabel("Tanggal:"), c);
        dateSpinner = new JSpinner(new SpinnerDateModel(new Date(), null, null, java.util.Calendar.DAY_OF_MONTH));
        JSpinner.DateEditor editor = new JSpinner.DateEditor(dateSpinner, "dd/MM/yyyy");
        dateSpinner.setEditor(editor);
        c.gridx = 1; c.gridy = 1; c.gridwidth = 2;
        main.add(dateSpinner, c);
        c.gridwidth = 1;

        // pH
        c.gridx = 0; c.gridy = 2;
        main.add(new JLabel("pH:"), c);
        phField = new JTextField();
        c.gridx = 1; c.gridy = 2; c.gridwidth = 2;
        main.add(phField, c);
        c.gridwidth = 1;

        // Debit
        c.gridx = 0; c.gridy = 3;
        main.add(new JLabel("Debit (l/s):"), c);
        debitField = new JTextField();
        c.gridx = 1; c.gridy = 3; c.gridwidth = 2;
        main.add(debitField, c);
        c.gridwidth = 1;

        // Tombol
        saveBtn = new JButton("Save");
        saveBtn.addActionListener(this::onSave);
        c.gridx = 0; c.gridy = 4;
        main.add(saveBtn, c);

        exportBtn = new JButton("Export / Download Excel");
        exportBtn.addActionListener(this::onExport);
        c.gridx = 1; c.gridy = 4; c.gridwidth = 2;
        main.add(exportBtn, c);

        getContentPane().add(main);
    }

    private void onSave(ActionEvent e) {
        String loc = (String) locationBox.getSelectedItem();
        Date date = (Date) dateSpinner.getValue();
        String phText = phField.getText().trim();
        String debitText = debitField.getText().trim();

        if (phText.isEmpty() || debitText.isEmpty()) {
            JOptionPane.showMessageDialog(this, "Isi pH dan Debit terlebih dahulu.", "Peringatan", JOptionPane.WARNING_MESSAGE);
            return;
        }

        double phVal;
        double debitVal;
        try {
            phVal = Double.parseDouble(phText);
            debitVal = Double.parseDouble(debitText);
        } catch (NumberFormatException ex) {
            JOptionPane.showMessageDialog(this, "Nilai pH dan Debit harus angka.", "Error", JOptionPane.ERROR_MESSAGE);
            return;
        }

        appendEntry(loc, date, phVal, debitVal);

        // Tambahkan rekap rata-rata bulanan
        Sheet sheet = workbook.getSheet(loc);
        updateMonthlyAverages(sheet);

        saveWorkbookToAppFile();
        JOptionPane.showMessageDialog(this, "Data tersimpan.", "OK", JOptionPane.INFORMATION_MESSAGE);

        phField.setText("");
        debitField.setText("");
    }

    private void onExport(ActionEvent e) {
        JFileChooser chooser = new JFileChooser();
        chooser.setDialogTitle("Simpan salinan Excel ke...");
        chooser.setSelectedFile(new File("ph_debit_data.xlsx"));
        int res = chooser.showSaveDialog(this);
        if (res == JFileChooser.APPROVE_OPTION) {
            File dest = chooser.getSelectedFile();
            try (FileOutputStream fos = new FileOutputStream(dest)) {
                workbook.write(fos);
                JOptionPane.showMessageDialog(this, "Berhasil mengekspor ke: " + dest.getAbsolutePath(), "Sukses", JOptionPane.INFORMATION_MESSAGE);
            } catch (IOException ex) {
                JOptionPane.showMessageDialog(this, "Gagal mengekspor: " + ex.getMessage(), "Error", JOptionPane.ERROR_MESSAGE);
            }
        }
    }

    private void initWorkbook() {
        Path p = Paths.get(APP_FILENAME);
        if (Files.exists(p)) {
            try (FileInputStream fis = new FileInputStream(APP_FILENAME)) {
                workbook = new XSSFWorkbook(fis);
            } catch (IOException e) {
                workbook = new XSSFWorkbook();
                createSheetsIfNeeded();
            }
        } else {
            workbook = new XSSFWorkbook();
            createSheetsIfNeeded();
            saveWorkbookToAppFile();
        }
    }

    private void createSheetsIfNeeded() {
        for (String loc : LOCATIONS) {
            if (workbook.getSheet(loc) == null) {
                Sheet sheet = workbook.createSheet(loc);
                createHeader(sheet);
            }
        }
    }

    private void createHeader(Sheet sheet) {
        Row header = sheet.createRow(0);
        CellStyle style = workbook.createCellStyle();
        XSSFFont font = workbook.createFont();
        font.setBold(true);
        style.setFont(font);

        String[] headers = {"Tanggal (dd/MM/yyyy)", "pH", "Debit"};
        for (int i = 0; i < headers.length; i++) {
            Cell c = header.createCell(i);
            c.setCellValue(headers[i]);
            c.setCellStyle(style);
            sheet.autoSizeColumn(i);
        }
    }

    private void appendEntry(String location, Date date, double ph, double debit) {
        Sheet sheet = workbook.getSheet(location);
        if (sheet == null) {
            sheet = workbook.createSheet(location);
            createHeader(sheet);
        }
        int rowNum = sheet.getLastRowNum() + 1;
        if (rowNum == 0) rowNum = 1;

        Row row = sheet.createRow(rowNum);
        SimpleDateFormat sdf = new SimpleDateFormat("dd/MM/yyyy");
        row.createCell(0).setCellValue(sdf.format(date));
        row.createCell(1).setCellValue(ph);
        row.createCell(2).setCellValue(debit);
    }

    // === Fitur tambahan: rekap rata-rata pH bulanan ===
    private void updateMonthlyAverages(Sheet sheet) {
        Map<String, List<Double>> phByMonth = new LinkedHashMap<>();
        int lastRow = sheet.getLastRowNum();
        for (int i = 1; i <= lastRow; i++) {
            Row row = sheet.getRow(i);
            if (row == null) continue;
            Cell dateCell = row.getCell(0);
            Cell phCell = row.getCell(1);
            if (dateCell == null || phCell == null) continue;
            String dateStr = dateCell.getStringCellValue();
            if (dateStr == null || dateStr.isEmpty()) continue;

            try {
                String[] parts = dateStr.split("/");
                if (parts.length == 3) {
                    String monthYear = parts[1] + "/" + parts[2]; // "MM/yyyy"
                    double ph = phCell.getNumericCellValue();
                    phByMonth.computeIfAbsent(monthYear, k -> new ArrayList<>()).add(ph);
                }
            } catch (Exception ignored) {}
        }

        int rekapStart = lastRow + 2;
        // Bersihkan rekap lama
        for (int i = rekapStart; i <= sheet.getLastRowNum(); i++) {
            Row r = sheet.getRow(i);
            if (r != null) sheet.removeRow(r);
        }

        Row header = sheet.createRow(rekapStart);
        header.createCell(0).setCellValue("Bulan (MM/yyyy)");
        header.createCell(1).setCellValue("Rata-rata pH");

        int rowIdx = rekapStart + 1;
        for (Map.Entry<String, List<Double>> e : phByMonth.entrySet()) {
            Row row = sheet.createRow(rowIdx++);
            row.createCell(0).setCellValue(e.getKey());
            double avg = e.getValue().stream().collect(Collectors.averagingDouble(Double::doubleValue));
            row.createCell(1).setCellValue(avg);
        }

        sheet.autoSizeColumn(0);
        sheet.autoSizeColumn(1);
    }

    private synchronized void saveWorkbookToAppFile() {
        File f = new File(APP_FILENAME);
        try {
            File parent = f.getParentFile();
            if (parent != null && !parent.exists()) parent.mkdirs();
            try (FileOutputStream fos = new FileOutputStream(f)) {
                workbook.write(fos);
                fos.flush();
            }
        } catch (IOException ex) {
            ex.printStackTrace();
        }
    }

    public static void main(String[] args) {
        SwingUtilities.invokeLater(() -> {
            WaterLogger app = new WaterLogger();
            app.setVisible(true);
        });
    }
}
