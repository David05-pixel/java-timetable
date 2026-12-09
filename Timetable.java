import javax.swing.*;
import javax.swing.border.EmptyBorder;
import javax.swing.table.DefaultTableModel;
import javax.swing.table.TableCellRenderer;
import java.awt.*;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.Locale;
import java.util.Optional;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/**
 * Course - Venue - Lecturer Timetable Generator (Swing GUI)
 * Zero external dependencies.
 * Compile & Run: javac Timetable.java && java Timetable
 */
public class Timetable {

    public enum Day {
        MONDAY, TUESDAY, WEDNESDAY, THURSDAY, FRIDAY
    }

    public static final int START_HOUR = 8;
    public static final int TOTAL_SLOTS = 9; // 08:00 to 17:00

    public record ClassSession(
            String course,
            String lecturer,
            String venue,
            Day day,
            int startSlot,
            int durationHours
    ) {
        public String formattedTimeRange() {
            int start = START_HOUR + startSlot;
            int end = start + durationHours;
            return String.format("%02d:00-%02d:00", start, end);
        }

        public boolean overlapsWith(ClassSession other) {
            if (this.day != other.day) return false;
            int thisEnd = this.startSlot + this.durationHours;
            int otherEnd = other.startSlot + other.durationHours;
            return this.startSlot < otherEnd && other.startSlot < thisEnd;
        }
    }

    // =========================================================================
    // Domain & Scheduling Logic
    // =========================================================================
    public static class TimetableSchedule {
        private final List<ClassSession> sessions = new ArrayList<>();

        public List<ClassSession> getSessions() {
            return Collections.unmodifiableList(sessions);
        }

        public void clear() {
            sessions.clear();
        }

        public void removeAt(int index) {
            if (index >= 0 && index < sessions.size()) {
                sessions.remove(index);
            }
        }

        public Optional<String> validateAndAdd(ClassSession candidate) {
            if (candidate.startSlot() + candidate.durationHours() > TOTAL_SLOTS) {
                return Optional.of("Class runs past 17:00. Choose an earlier start time or fewer hours.");
            }

            for (ClassSession existing : sessions) {
                if (!existing.overlapsWith(candidate)) continue;

                if (existing.lecturer().equalsIgnoreCase(candidate.lecturer())) {
                    return Optional.of(String.format("%s is already teaching %s during that slot.",
                            candidate.lecturer(), existing.course()));
                }
                if (existing.venue().equalsIgnoreCase(candidate.venue())) {
                    return Optional.of(String.format("%s is already occupied by %s during that slot.",
                            candidate.venue(), existing.course()));
                }
            }

            sessions.add(candidate);
            return Optional.empty();
        }

        /**
         * Builds a [slot][day] matrix of formatted cell strings.
         */
        public String[][] toGrid() {
            Day[] days = Day.values();
            String[][] grid = new String[TOTAL_SLOTS][days.length];

            for (ClassSession s : sessions) {
                int dayIdx = s.day().ordinal();
                String cellText = s.course() + " - " + s.venue() + "\n" + s.lecturer();

                for (int slot = s.startSlot(); slot < s.startSlot() + s.durationHours(); slot++) {
                    grid[slot][dayIdx] = (grid[slot][dayIdx] == null)
                            ? cellText
                            : grid[slot][dayIdx] + "\n" + cellText;
                }
            }
            return grid;
        }

        public void loadSampleData() {
            clear();
            validateAndAdd(new ClassSession("CSC 301", "Dr. Adeyemi", "Room A101", Day.MONDAY, 0, 2));
            validateAndAdd(new ClassSession("CSC 303", "Prof. Okafor", "Room A101", Day.MONDAY, 2, 2));
            validateAndAdd(new ClassSession("CSC 305", "Dr. Bello", "Room A102", Day.TUESDAY, 0, 2));
            validateAndAdd(new ClassSession("MTH 301", "Mrs. Eze", "Room A101", Day.WEDNESDAY, 1, 2));
            validateAndAdd(new ClassSession("CSC 307", "Dr. Adeyemi", "Computer Lab", Day.THURSDAY, 3, 2));
            validateAndAdd(new ClassSession("GST 101", "Mrs. Eze", "LT 1", Day.FRIDAY, 0, 2));
        }
    }

    // =========================================================================
    // File Exporters (.xlsx and .pdf)
    // =========================================================================
    public static class TimetableExporter {
        private static final String XML_HEADER = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
        private static final String SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

        public static void toExcel(File file, String[] headings, String[][] grid) throws IOException {
            Day[] days = Day.values();
            StringBuilder sheet = new StringBuilder(XML_HEADER);
            sheet.append("<worksheet xmlns=\"").append(SPREADSHEET_NS).append("\">")
                 .append("<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>")
                 .append("<cols><col min=\"1\" max=\"1\" width=\"15\" customWidth=\"1\"/>")
                 .append("<col min=\"2\" max=\"6\" width=\"28\" customWidth=\"1\"/></cols>")
                 .append("<sheetData>");

            for (int i = 0; i < headings.length; i++) {
                int rowNum = i + 1;
                sheet.append("<row r=\"").append(rowNum).append("\">");
                appendCell(sheet, "A" + rowNum, headings[i], 1);
                sheet.append("</row>");
            }

            int headerRow = headings.length + 2;
            sheet.append("<row r=\"").append(headerRow).append("\">");
            appendCell(sheet, "A" + headerRow, "TIME", 1);
            for (int d = 0; d < days.length; d++) {
                appendCell(sheet, (char) ('B' + d) + String.valueOf(headerRow), days[d].name(), 1);
            }
            sheet.append("</row>");

            for (int slot = 0; slot < TOTAL_SLOTS; slot++) {
                int rowNum = headerRow + 1 + slot;
                sheet.append("<row r=\"").append(rowNum).append("\" ht=\"54\" customHeight=\"1\">");
                appendCell(sheet, "A" + rowNum, slotLabel(slot), 1);
                for (int d = 0; d < days.length; d++) {
                    appendCell(sheet, (char) ('B' + d) + String.valueOf(rowNum), grid[slot][d], 2);
                }
                sheet.append("</row>");
            }

            sheet.append("</sheetData><pageSetup orientation=\"landscape\" fitToWidth=\"1\" fitToHeight=\"1\"/></worksheet>");

            String styles = XML_HEADER + "<styleSheet xmlns=\"" + SPREADSHEET_NS + "\">"
                    + "<fonts count=\"2\"><font><sz val=\"10\"/><name val=\"Arial\"/></font>"
                    + "<font><b/><sz val=\"10\"/><name val=\"Arial\"/></font></fonts>"
                    + "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill>"
                    + "<fill><patternFill patternType=\"gray125\"/></fill></fills>"
                    + "<borders count=\"2\"><border><left/><right/><top/><bottom/><diagonal/></border>"
                    + "<border><left style=\"thin\"><color auto=\"1\"/></left><right style=\"thin\"><color auto=\"1\"/></right>"
                    + "<top style=\"thin\"><color auto=\"1\"/></top><bottom style=\"thin\"><color auto=\"1\"/></bottom><diagonal/></border></borders>"
                    + "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
                    + "<cellXfs count=\"3\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
                    + "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>"
                    + "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyBorder=\"1\" applyAlignment=\"1\">"
                    + "<alignment vertical=\"top\" wrapText=\"1\"/></xf></cellXfs>"
                    + "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>";

            try (ZipOutputStream zip = new ZipOutputStream(new FileOutputStream(file))) {
                writeZipEntry(zip, "[Content_Types].xml", XML_HEADER + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                        + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                        + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                        + "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
                        + "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
                        + "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/></Types>");
                writeZipEntry(zip, "_rels/.rels", XML_HEADER + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                        + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                writeZipEntry(zip, "xl/workbook.xml", XML_HEADER + "<workbook xmlns=\"" + SPREADSHEET_NS + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                        + "<sheets><sheet name=\"Timetable\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
                writeZipEntry(zip, "xl/_rels/workbook.xml.rels", XML_HEADER + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                        + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                        + "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>");
                writeZipEntry(zip, "xl/styles.xml", styles);
                writeZipEntry(zip, "xl/worksheets/sheet1.xml", sheet.toString());
            }
        }

        private static void appendCell(StringBuilder sb, String ref, String text, int styleIndex) {
            sb.append("<c r=\"").append(ref).append("\" s=\"").append(styleIndex).append("\"");
            if (text == null || text.isEmpty()) {
                sb.append("/>");
                return;
            }
            sb.append(" t=\"inlineStr\"><is><t xml:space=\"preserve\">")
              .append(escapeXml(text))
              .append("</t></is></c>");
        }

        private static String escapeXml(String s) {
            return s.replace("&", "&amp;")
                    .replace("<", "&lt;")
                    .replace(">", "&gt;")
                    .replace("\"", "&quot;")
                    .replace("\n", "&#10;");
        }

        private static void writeZipEntry(ZipOutputStream z, String name, String content) throws IOException {
            z.putNextEntry(new ZipEntry(name));
            z.write(content.getBytes(StandardCharsets.UTF_8));
            z.closeEntry();
        }

        public static void toPdf(File file, String[] headings, String[][] grid) throws IOException {
            final double pageWidth = 842, margin = 28, timeColW = 80, tableTop = 480, tableBottom = 40, headerH = 24;
            Day[] days = Day.values();
            double dayColW = (pageWidth - 2 * margin - timeColW) / days.length;
            double rowH = (tableTop - tableBottom - headerH) / TOTAL_SLOTS;

            StringBuilder stream = new StringBuilder("0.6 w\n");

            for (int i = 0; i < headings.length; i++) {
                String font = (i == 0) ? "F2" : "F1";
                double fontSize = (i == 0) ? 15 : 10;
                double estWidth = 0.54 * fontSize * headings[i].length();
                double x = Math.max(margin, (pageWidth - estWidth) / 2);
                drawPdfText(stream, font, fontSize, x, 560 - i * 17, headings[i]);
            }

            for (int col = 0; col <= days.length; col++) {
                double x = (col == 0) ? margin : margin + timeColW + (col - 1) * dayColW;
                double w = (col == 0) ? timeColW : dayColW;
                stream.append("0.85 0.88 0.95 rg\n")
                      .append(pdfRect(x, tableTop - headerH, w, headerH, "f"))
                      .append("0 g\n")
                      .append(pdfRect(x, tableTop - headerH, w, headerH, "S"));
                drawPdfText(stream, "F2", 9, x + 5, tableTop - headerH + 8, col == 0 ? "TIME" : days[col - 1].name());
            }

            for (int slot = 0; slot < TOTAL_SLOTS; slot++) {
                double yTop = tableTop - headerH - slot * rowH;
                stream.append(pdfRect(margin, yTop - rowH, timeColW, rowH, "S"));
                drawPdfText(stream, "F2", 8, margin + 5, yTop - rowH / 2 - 3, slotLabel(slot));

                for (int d = 0; d < days.length; d++) {
                    double x = margin + timeColW + d * dayColW;
                    stream.append(pdfRect(x, yTop - rowH, dayColW, rowH, "S"));
                    if (grid[slot][d] == null) continue;

                    String[] lines = grid[slot][d].split("\n");
                    int maxChars = (int) ((dayColW - 10) / 4.3);
                    for (int k = 0; k < Math.min(lines.length, 4); k++) {
                        String line = lines[k].length() > maxChars
                                ? lines[k].substring(0, Math.max(0, maxChars - 2)) + ".."
                                : lines[k];
                        drawPdfText(stream, (k % 2 == 0) ? "F2" : "F1", 8, x + 5, yTop - 12 - k * 10.5, line);
                    }
                }
            }

            byte[] contentBytes = stream.toString().getBytes(StandardCharsets.ISO_8859_1);
            ByteArrayOutputStream pdfOut = new ByteArrayOutputStream();
            List<Integer> offsets = new ArrayList<>();

            writeAscii(pdfOut, "%PDF-1.4\n");
            writePdfObj(pdfOut, offsets, 1, "<< /Type /Catalog /Pages 2 0 R >>");
            writePdfObj(pdfOut, offsets, 2, "<< /Type /Pages /Kids [5 0 R] /Count 1 >>");
            writePdfObj(pdfOut, offsets, 3, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>");
            writePdfObj(pdfOut, offsets, 4, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>");
            writePdfObj(pdfOut, offsets, 5, "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 842 595] "
                    + "/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents 6 0 R >>");

            offsets.add(pdfOut.size());
            writeAscii(pdfOut, "6 0 obj\n<< /Length " + contentBytes.length + " >>\nstream\n");
            pdfOut.write(contentBytes);
            writeAscii(pdfOut, "\nendstream\nendobj\n");

            int xrefOffset = pdfOut.size();
            writeAscii(pdfOut, "xref\n0 7\n0000000000 65535 f \n");
            for (int off : offsets) {
                writeAscii(pdfOut, String.format(Locale.US, "%010d 00000 n \n", off));
            }
            writeAscii(pdfOut, "trailer\n<< /Size 7 /Root 1 0 R >>\nstartxref\n" + xrefOffset + "\n%%EOF\n");

            try (FileOutputStream fos = new FileOutputStream(file)) {
                fos.write(pdfOut.toByteArray());
            }
        }

        private static void writeAscii(ByteArrayOutputStream out, String s) {
            byte[] b = s.getBytes(StandardCharsets.ISO_8859_1);
            out.write(b, 0, b.length);
        }

        private static void writePdfObj(ByteArrayOutputStream out, List<Integer> offsets, int id, String body) {
            offsets.add(out.size());
            writeAscii(out, id + " 0 obj\n" + body + "\nendobj\n");
        }

        private static void drawPdfText(StringBuilder sb, String font, double size, double x, double y, String text) {
            StringBuilder escaped = new StringBuilder();
            for (char ch : text.toCharArray()) {
                if (ch < 32) ch = ' ';
                else if (ch > 255) ch = '?';
                if (ch == '(' || ch == ')' || ch == '\\') escaped.append('\\');
                escaped.append(ch);
            }
            sb.append(String.format(Locale.US, "BT /%s %.1f Tf %.2f %.2f Td (%s) Tj ET\n", font, size, x, y, escaped));
        }

        private static String pdfRect(double x, double y, double w, double h, String op) {
            return String.format(Locale.US, "%.2f %.2f %.2f %.2f re %s\n", x, y, w, h, op);
        }
    }

    // =========================================================================
    // Swing GUI Controller & View
    // =========================================================================
    private final TimetableSchedule schedule = new TimetableSchedule();
    private final JFrame frame = new JFrame("Timetable Builder - Course, Venue & Lecturer");

    private final JTextField uniField = new JTextField("BABCOCK UNIVERSITY", 18);
    private final JTextField deptField = new JTextField("DEPARTMENT OF COMPUTER SCIENCE", 24);
    private final JTextField titleField = new JTextField("LECTURE TIMETABLE 2026/2027", 20);

    private final DefaultTableModel listModel = new NonEditableTableModel(
            new String[]{"Course", "Lecturer", "Venue", "Day", "Time", "Hours"});
    private final DefaultTableModel gridModel = new NonEditableTableModel(
            new String[]{"TIME", "MONDAY", "TUESDAY", "WEDNESDAY", "THURSDAY", "FRIDAY"});

    public void showGui() {
        JTextField courseField = new JTextField(8);
        JTextField lecturerField = new JTextField(12);
        JTextField venueField = new JTextField(10);
        JComboBox<Day> dayBox = new JComboBox<>(Day.values());
        JComboBox<String> startBox = new JComboBox<>(buildSlotLabels());
        JComboBox<Integer> hoursBox = new JComboBox<>(new Integer[]{1, 2, 3});

        JButton addBtn = new JButton("Add Class");
        JButton removeBtn = new JButton("Remove Selected");
        JButton sampleBtn = new JButton("Load Sample");
        JButton exportExcelBtn = new JButton("Export to Excel");
        JButton exportPdfBtn = new JButton("Export to PDF");

        JPanel topPanel = new JPanel(new GridLayout(2, 1, 0, 4));
        topPanel.setBorder(new EmptyBorder(8, 10, 4, 10));

        JPanel metaRow = new JPanel(new FlowLayout(FlowLayout.LEFT, 8, 2));
        metaRow.add(new JLabel("University:")); metaRow.add(uniField);
        metaRow.add(new JLabel("Dept:"));       metaRow.add(deptField);
        metaRow.add(new JLabel("Title:"));      metaRow.add(titleField);

        JPanel inputRow = new JPanel(new FlowLayout(FlowLayout.LEFT, 8, 2));
        inputRow.add(new JLabel("Course:"));   inputRow.add(courseField);
        inputRow.add(new JLabel("Lecturer:")); inputRow.add(lecturerField);
        inputRow.add(new JLabel("Venue:"));    inputRow.add(venueField);
        inputRow.add(dayBox);
        inputRow.add(startBox);
        inputRow.add(new JLabel("Hours:"));    inputRow.add(hoursBox);
        inputRow.add(addBtn);

        topPanel.add(metaRow);
        topPanel.add(inputRow);

        JTable listTable = new JTable(listModel);
        listTable.setRowHeight(24);

        JTable gridTable = new JTable(gridModel);
        gridTable.setRowHeight(54);
        gridTable.setDefaultRenderer(Object.class, new MultiLineCellRenderer());
        gridTable.getTableHeader().setReorderingAllowed(false);

        JTabbedPane tabs = new JTabbedPane();
        tabs.addTab("Classes List", new JScrollPane(listTable));
        tabs.addTab("Weekly Timetable", new JScrollPane(gridTable));

        JPanel bottomPanel = new JPanel(new FlowLayout(FlowLayout.LEFT, 10, 8));
        bottomPanel.add(removeBtn);
        bottomPanel.add(sampleBtn);
        bottomPanel.add(Box.createHorizontalStrut(20));
        bottomPanel.add(exportExcelBtn);
        bottomPanel.add(exportPdfBtn);

        addBtn.addActionListener(e -> {
            String course = courseField.getText().trim();
            String lecturer = lecturerField.getText().trim();
            String venue = venueField.getText().trim();

            if (course.isEmpty() || lecturer.isEmpty() || venue.isEmpty()) {
                showWarning("Please fill in Course, Lecturer, and Venue.");
                return;
            }

            ClassSession session = new ClassSession(
                    course, lecturer, venue,
                    (Day) dayBox.getSelectedItem(),
                    startBox.getSelectedIndex(),
                    (Integer) hoursBox.getSelectedItem()
            );

            Optional<String> clash = schedule.validateAndAdd(session);
            if (clash.isPresent()) {
                showWarning(clash.get());
                return;
            }

            courseField.setText("");
            courseField.requestFocusInWindow();
            refreshTables();
            tabs.setSelectedIndex(1);
        });

        removeBtn.addActionListener(e -> {
            if (tabs.getSelectedIndex() != 0) {
                tabs.setSelectedIndex(0);
                showWarning("Select one or more rows in 'Classes List' first, then click Remove.");
                return;
            }
            int[] selectedRows = listTable.getSelectedRows();
            for (int i = selectedRows.length - 1; i >= 0; i--) {
                schedule.removeAt(selectedRows[i]);
            }
            refreshTables();
        });

        sampleBtn.addActionListener(e -> {
            schedule.loadSampleData();
            refreshTables();
            tabs.setSelectedIndex(1);
        });

        exportExcelBtn.addActionListener(e -> handleExport(false));
        exportPdfBtn.addActionListener(e -> handleExport(true));

        frame.getRootPane().setDefaultButton(addBtn);
        frame.add(topPanel, BorderLayout.NORTH);
        frame.add(tabs, BorderLayout.CENTER);
        frame.add(bottomPanel, BorderLayout.SOUTH);
        frame.setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
        frame.setSize(1120, 650);
        frame.setLocationRelativeTo(null);
        frame.setVisible(true);
    }

    private void refreshTables() {
        listModel.setRowCount(0);
        for (ClassSession s : schedule.getSessions()) {
            listModel.addRow(new Object[]{
                    s.course(), s.lecturer(), s.venue(), s.day(), s.formattedTimeRange(), s.durationHours()
            });
        }

        gridModel.setRowCount(0);
        String[][] grid = schedule.toGrid();
        Day[] days = Day.values();
        for (int slot = 0; slot < TOTAL_SLOTS; slot++) {
            Object[] row = new Object[days.length + 1];
            row[0] = slotLabel(slot);
            System.arraycopy(grid[slot], 0, row, 1, days.length);
            gridModel.addRow(row);
        }
    }

    private void handleExport(boolean asPdf) {
        if (schedule.getSessions().isEmpty()) {
            showWarning("Add at least one class before exporting.");
            return;
        }

        String ext = asPdf ? ".pdf" : ".xlsx";
        JFileChooser chooser = new JFileChooser();
        chooser.setSelectedFile(new File("timetable" + ext));

        if (chooser.showSaveDialog(frame) != JFileChooser.APPROVE_OPTION) return;

        File target = chooser.getSelectedFile();
        if (!target.getName().toLowerCase().endsWith(ext)) {
            target = new File(target.getPath() + ext);
        }

        if (target.exists()) {
            int overwrite = JOptionPane.showConfirmDialog(
                    frame, "File already exists. Overwrite?", "Confirm Overwrite", JOptionPane.YES_NO_OPTION);
            if (overwrite != JOptionPane.YES_OPTION) return;
        }

        String[] headings = {
                uniField.getText().trim(),
                deptField.getText().trim(),
                titleField.getText().trim()
        };

        try {
            if (asPdf) {
                TimetableExporter.toPdf(target, headings, schedule.toGrid());
            } else {
                TimetableExporter.toExcel(target, headings, schedule.toGrid());
            }
            JOptionPane.showMessageDialog(frame, "Saved successfully:\n" + target.getAbsolutePath());
        } catch (IOException ex) {
            showWarning("Export failed: " + ex.getMessage());
        }
    }

    private void showWarning(String message) {
        JOptionPane.showMessageDialog(frame, message, "Notice", JOptionPane.WARNING_MESSAGE);
    }

    private static String slotLabel(int slot) {
        int hour = START_HOUR + slot;
        return String.format("%02d:00-%02d:00", hour, hour + 1);
    }

    private static String[] buildSlotLabels() {
        String[] labels = new String[TOTAL_SLOTS];
        for (int i = 0; i < TOTAL_SLOTS; i++) labels[i] = slotLabel(i);
        return labels;
    }

    private static class NonEditableTableModel extends DefaultTableModel {
        NonEditableTableModel(String[] columns) { super(columns, 0); }
        @Override public boolean isCellEditable(int row, int column) { return false; }
    }

    private static class MultiLineCellRenderer extends JTextArea implements TableCellRenderer {
        private static final Color HEADER_BG = new Color(0xD9E1F2);
        private static final Color FILLED_BG = new Color(0xE2F0D9);

        MultiLineCellRenderer() {
            setLineWrap(true);
            setWrapStyleWord(true);
            setOpaque(true);
            setBorder(new EmptyBorder(4, 6, 4, 6));
        }

        @Override
        public Component getTableCellRendererComponent(
                JTable table, Object value, boolean isSelected, boolean hasFocus, int row, int col) {
            String text = (value == null) ? "" : value.toString();
            setText(text);
            setFont(new Font("SansSerif", col == 0 ? Font.BOLD : Font.PLAIN, 11));
            setBackground(col == 0 ? HEADER_BG : text.isEmpty() ? Color.WHITE : FILLED_BG);
            return this;
        }
    }

    public static void main(String[] args) throws Exception {
        if (args.length > 0 && "--demo".equals(args[0])) {
            TimetableSchedule demo = new TimetableSchedule();
            demo.loadSampleData();
            String[] headings = {
                    "BABCOCK UNIVERSITY",
                    "DEPARTMENT OF COMPUTER SCIENCE",
                    "LECTURE TIMETABLE 2026/2027"
            };
            TimetableExporter.toExcel(new File("simple_demo.xlsx"), headings, demo.toGrid());
            TimetableExporter.toPdf(new File("simple_demo.pdf"), headings, demo.toGrid());
            System.out.println("Generated simple_demo.xlsx and simple_demo.pdf");
            return;
        }

        try {
            UIManager.setLookAndFeel(UIManager.getSystemLookAndFeelClassName());
        } catch (Exception ignored) {}

        SwingUtilities.invokeLater(() -> new Timetable().showGui());
    }
}