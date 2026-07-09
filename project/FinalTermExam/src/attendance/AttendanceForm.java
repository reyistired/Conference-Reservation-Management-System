package attendance;

// GUI
import java.awt.Color;
import java.awt.Font;
import javax.swing.*;
import javax.swing.table.DefaultTableModel;
import com.toedter.calendar.JDateChooser;

// SQL & IO
import java.io.FileOutputStream;
import java.sql.*;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;

// Excel (Apache POI)
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Cell;
import java.math.BigDecimal;
import java.time.LocalDate;

// DB connection
import database.DBConn;

public class AttendanceForm extends JFrame {

    private JLabel lblTitle, lblStatus, lblSelected;
    private JTable tbl;
    private JTextField txtAttendID, txtFees;
    private JDateChooser dateChooser;
    private JComboBox<String> cmbParticipant, cmbConference;
    private JButton btnAdd, btnUpdate, btnDelete, btnClear, btnGoPart, btnGoConf, btnExport;

    public AttendanceForm() {
        setTitle("CRMS / Attendance List");
        setSize(1100, 700);
        setLayout(null);
        setLocationRelativeTo(null);
        setDefaultCloseOperation(JFrame.DISPOSE_ON_CLOSE);
        initGUI();
        loadParticipants();
        loadConferences();
        loadData();
        setupSelection();
    }

    private void initGUI() {
        getContentPane().setBackground(java.awt.Color.WHITE);

        lblTitle = new JLabel("CRMS / Attendance List");
        lblTitle.setFont(new Font("Segoe UI", Font.BOLD, 18));
        lblTitle.setBounds(20, 10, 600, 30);
        add(lblTitle);

        btnGoPart = new JButton("Go to Participants");
        btnGoPart.setBounds(620, 10, 150, 28);
        btnGoPart.addActionListener(e -> {
            new participant.ParticipantForm().setVisible(true);
            this.dispose();
        });
        add(btnGoPart);

        btnGoConf = new JButton("Go to Conferences");
        btnGoConf.setBounds(780, 10, 150, 28);
        btnGoConf.addActionListener(e -> {
            new conference.ConferenceForm().setVisible(true);
            this.dispose();
        });
        add(btnGoConf);

        btnExport = new JButton("Export Data");
        btnExport.setBounds(620, 46, 310, 28);
        btnExport.addActionListener(e -> exportData());
        add(btnExport);

        int x = 20, y = 60;
        addLabel("AttendanceID:", x, y);
        txtAttendID = addTextField(x + 130, y);
        txtAttendID.setEnabled(false);
        y += 35;

        addLabel("Participant:", x, y);
        cmbParticipant = new JComboBox<>();
        cmbParticipant.setBounds(x + 130, y, 320, 25);
        add(cmbParticipant);
        y += 35;

        addLabel("Conference:", x, y);
        cmbConference = new JComboBox<>();
        cmbConference.setBounds(x + 130, y, 320, 25);
        add(cmbConference);
        y += 35;

        addLabel("Fees (0.00):", x, y);
        txtFees = addTextField(x + 130, y);
        y += 35;

        addLabel("Date:", x, y);
        dateChooser = new JDateChooser();
        dateChooser.setBounds(x + 130, y, 320, 25);
        dateChooser.setDate(java.sql.Date.valueOf(java.time.LocalDate.now()));
        add(dateChooser);
        y += 45;

        // Buttons (compact)
        btnAdd = new JButton("Create");
        btnAdd.setBounds(x + 10, y, 80, 30);
        btnAdd.addActionListener(e -> addAttendance());
        add(btnAdd);

        btnUpdate = new JButton("Update");
        btnUpdate.setBounds(x + 105, y, 80, 30);
        btnUpdate.addActionListener(e -> updateAttendance());
        add(btnUpdate);

        btnDelete = new JButton("Delete");
        btnDelete.setBounds(x + 200, y, 80, 30);
        btnDelete.addActionListener(e -> deleteAttendance());
        add(btnDelete);

        btnClear = new JButton("Clear");
        btnClear.setBounds(x + 300, y, 80, 30);
        btnClear.addActionListener(e -> clearFields());
        add(btnClear);

        lblSelected = new JLabel("Selected ID: None");
        lblSelected.setBounds(20, 340, 320, 25);
        add(lblSelected);

        lblStatus = new JLabel("Status:");
        lblStatus.setBounds(20, 370, 900, 25);
        add(lblStatus);

        // Table with Fees and Date columns
        tbl = new JTable(new DefaultTableModel(new Object[]{"attendanceID", "Participant", "Conference", "Fees Paid", "Date"}, 0));
        JScrollPane jsp = new JScrollPane(tbl);
        jsp.setBounds(20, 400, 1040, 250);
        add(jsp);
    }

    private JTextField addTextField(int x, int y) {
        JTextField tf = new JTextField();
        tf.setBounds(x, y, 320, 25);
        add(tf);
        return tf;
    }

    private void addLabel(String t, int x, int y) {
        JLabel l = new JLabel(t);
        l.setBounds(x, y, 120, 25);
        add(l);
    }

    private void loadParticipants() {
        try (Connection conn = DBConn.getConnection();
             PreparedStatement pst = conn.prepareStatement("SELECT empID, fname, mi, lname FROM participant");
             ResultSet rs = pst.executeQuery()) {
            cmbParticipant.removeAllItems();
            while (rs.next()) {
                String full = rs.getString("fname") + " " + (rs.getString("mi") == null ? "" : rs.getString("mi") + " ") + rs.getString("lname");
                cmbParticipant.addItem(rs.getInt("empID") + " - " + full.trim());
            }
        } catch (Exception ex) {
            lblStatus.setText("Load participants failed: " + ex.getMessage());
        }
    }

    private void loadConferences() {
        try (Connection conn = DBConn.getConnection();
             PreparedStatement pst = conn.prepareStatement("SELECT confID, title FROM conference");
             ResultSet rs = pst.executeQuery()) {
            cmbConference.removeAllItems();
            while (rs.next()) {
                cmbConference.addItem(rs.getInt("confID") + " - " + rs.getString("title"));
            }
        } catch (Exception ex) {
            lblStatus.setText("Load conferences failed: " + ex.getMessage());
        }
    }

    private void loadData() {
        DefaultTableModel model = (DefaultTableModel) tbl.getModel();
        model.setRowCount(0);

        String sql = "SELECT a.attendanceID, p.fname, p.mi, p.lname, c.title, a.fees_paid, a.date " +
                     "FROM attendance a " +
                     "LEFT JOIN participant p ON a.empID = p.empID " +
                     "LEFT JOIN conference c ON a.confID = c.confID " +
                     "ORDER BY a.attendanceID";

        try (Connection conn = DBConn.getConnection();
             PreparedStatement pst = conn.prepareStatement(sql);
             ResultSet rs = pst.executeQuery()) {
            while (rs.next()) {
                String name = rs.getString("fname") + " " +
                              (rs.getString("mi") == null ? "" : rs.getString("mi") + " ") +
                              rs.getString("lname");
                model.addRow(new Object[]{
                        rs.getInt("attendanceID"),
                        name.trim(),
                        rs.getString("title"),
                        rs.getBigDecimal("fees_paid"),
                        rs.getDate("date")
                });
            }
            lblStatus.setText("Loaded attendance.");
        } catch (Exception ex) {
            lblStatus.setText("Load failed: " + ex.getMessage());
        }
    } // <-- IMPORTANT: loadData() closed here

    private void setupSelection() {
        tbl.setSelectionMode(ListSelectionModel.SINGLE_SELECTION);
        tbl.getSelectionModel().addListSelectionListener(e -> {
            if (!e.getValueIsAdjusting() && tbl.getSelectedRow() != -1) {
                int r = tbl.getSelectedRow();
                txtAttendID.setText(tbl.getValueAt(r, 0).toString());
                String participant = tbl.getValueAt(r, 1).toString();
                String conference = tbl.getValueAt(r, 2).toString();
                // select combos by id substring match
                selectComboByText(cmbParticipant, participant);
                selectComboByText(cmbConference, conference);

                // Date is in column index 4 (0-based)
                try {
                    Object dateObj = tbl.getValueAt(r, 4);
                    if (dateObj instanceof java.util.Date) {
                        dateChooser.setDate((java.util.Date) dateObj);
                    } else if (dateObj != null) {
                        // if it's stored as a String like "2025-11-05"
                        dateChooser.setDate(java.sql.Date.valueOf(dateObj.toString()));
                    } else {
                        dateChooser.setDate(null);
                    }
                } catch (Exception ex) {
                    dateChooser.setDate(null);
                }

                // Fees is column 3; set txtFees from that (safe)
                try {
                    Object feesObj = tbl.getValueAt(r, 3);
                    txtFees.setText(feesObj == null ? "" : feesObj.toString());
                } catch (Exception ex) {
                    txtFees.setText("");
                }

                lblSelected.setText("Selected ID: " + txtAttendID.getText());
            }
        });
    }

    private void selectComboByText(JComboBox<String> combo, String text) {
        if (text == null) { combo.setSelectedIndex(-1); return; }
        for (int i = 0; i < combo.getItemCount(); i++) {
            if (combo.getItemAt(i).toLowerCase().contains(text.toLowerCase())) {
                combo.setSelectedIndex(i);
                return;
            }
        }
        combo.setSelectedIndex(-1);
    }

    private boolean validateInput(boolean requireId) {
        if (cmbParticipant.getSelectedItem() == null) {
            JOptionPane.showMessageDialog(this, "Select participant.");
            return false;
        }
        if (cmbConference.getSelectedItem() == null) {
            JOptionPane.showMessageDialog(this, "Select conference.");
            return false;
        }
        if (txtFees.getText().trim().isEmpty()) {
            JOptionPane.showMessageDialog(this, "Enter fees (0.00 if none).");
            return false;
        }
        try {
            new BigDecimal(txtFees.getText().trim());
        } catch (Exception e) {
            JOptionPane.showMessageDialog(this, "Fees must be numeric.");
            return false;
        }
        if (dateChooser.getDate() == null) {
            JOptionPane.showMessageDialog(this, "Please select a date.");
            return false;
        }
        if (requireId && txtAttendID.getText().trim().isEmpty()) {
            JOptionPane.showMessageDialog(this, "Select attendance first.");
            return false;
        }
        return true;
    }

    private int extractId(String comboValue) {
        if (comboValue == null) return -1;
        try {
            return Integer.parseInt(comboValue.split(" - ")[0].trim());
        } catch (Exception ex) {
            return -1;
        }
    }

    private String extractLabel(String comboValue) {
        if (comboValue == null) return "";
        String[] p = comboValue.split(" - ", 2);
        return p.length > 1 ? p[1].trim() : comboValue;
    }

    private void addAttendance() {
        if (!validateInput(false)) return;

        int empID = extractId((String) cmbParticipant.getSelectedItem());
        int confID = extractId((String) cmbConference.getSelectedItem());
        BigDecimal fees = new BigDecimal(txtFees.getText().trim());

        // get selected date from JDateChooser and convert to java.sql.Date
        java.util.Date selectedDate = dateChooser.getDate();
        if (selectedDate == null) {
            JOptionPane.showMessageDialog(this, "Please select a date.");
            return;
        }
        java.sql.Date sqlDate = new java.sql.Date(selectedDate.getTime());

        String sql = "INSERT INTO attendance(empID, confID, fees_paid, date, conf_title, participant_name) VALUES (?, ?, ?, ?, ?, ?)";
        try (Connection conn = DBConn.getConnection();
             PreparedStatement pst = conn.prepareStatement(sql)) {
            pst.setInt(1, empID);
            pst.setInt(2, confID);
            pst.setBigDecimal(3, fees);
            pst.setDate(4, sqlDate);
            pst.setString(5, extractLabel((String) cmbConference.getSelectedItem()));
            pst.setString(6, extractLabel((String) cmbParticipant.getSelectedItem()));
            pst.executeUpdate();
            lblStatus.setText("Attendance added ✅");
            loadData();
            clearFields();
        } catch (Exception ex) {
            lblStatus.setText("Add failed: " + ex.getMessage());
        }
    }

    private void updateAttendance() {
        if (!validateInput(true)) return;
        int attendanceId = Integer.parseInt(txtAttendID.getText().trim());
        int empID = extractId((String) cmbParticipant.getSelectedItem());
        int confID = extractId((String) cmbConference.getSelectedItem());
        BigDecimal fees = new BigDecimal(txtFees.getText().trim());

        java.util.Date selectedDate = dateChooser.getDate();
        if (selectedDate == null) {
            JOptionPane.showMessageDialog(this, "Please select a date.");
            return;
        }
        java.sql.Date sqlDate = new java.sql.Date(selectedDate.getTime());

        String sql = "UPDATE attendance SET empID=?, confID=?, fees_paid=?, date=?, conf_title=?, participant_name=? WHERE attendanceID=?";
        try (Connection conn = DBConn.getConnection();
             PreparedStatement pst = conn.prepareStatement(sql)) {
            pst.setInt(1, empID);
            pst.setInt(2, confID);
            pst.setBigDecimal(3, fees);
            pst.setDate(4, sqlDate);
            pst.setString(5, extractLabel((String) cmbConference.getSelectedItem()));
            pst.setString(6, extractLabel((String) cmbParticipant.getSelectedItem()));
            pst.setInt(7, attendanceId);
            int rows = pst.executeUpdate();
            lblStatus.setText(rows > 0 ? "Attendance Updated ✅" : "Update failed.");
            loadData();
            clearFields();
        } catch (Exception ex) {
            lblStatus.setText("Update failed: " + ex.getMessage());
        }
    }

    private void deleteAttendance() {
        if (!validateInput(true)) return;
        int attendanceId = Integer.parseInt(txtAttendID.getText().trim());
        int confID = extractId((String) cmbConference.getSelectedItem());
        int confirm = JOptionPane.showConfirmDialog(this, "Delete this attendance?", "Confirm", JOptionPane.YES_NO_OPTION);
        if (confirm != JOptionPane.YES_OPTION) return;
        String sql = "DELETE FROM attendance WHERE attendanceID=?";
        try (Connection conn = DBConn.getConnection();
             PreparedStatement pst = conn.prepareStatement(sql)) {
            pst.setInt(1, attendanceId);
            int rows = pst.executeUpdate();
            if (rows > 0) {
                try (PreparedStatement pst2 = conn.prepareStatement("UPDATE conference SET no_of_attendees = GREATEST(no_of_attendees - 1, 0) WHERE confID=?")) {
                    pst2.setInt(1, confID);
                    pst2.executeUpdate();
                }
                lblStatus.setText("Attendance Deleted ✅");
                loadData();
                loadConferences();
                clearFields();
            } else lblStatus.setText("Delete failed (no rows).");
        } catch (Exception ex) {
            lblStatus.setText("Delete failed: " + ex.getMessage());
        }
    }

    private void clearFields() {
        txtAttendID.setText("");
        txtFees.setText("");
        dateChooser.setDate(java.sql.Date.valueOf(java.time.LocalDate.now()));
        cmbParticipant.setSelectedIndex(-1);
        cmbConference.setSelectedIndex(-1);
        lblSelected.setText("Selected ID: None");
        tbl.clearSelection();
    }

    private void exportData() {
        DefaultTableModel model = (DefaultTableModel) tbl.getModel();

        if (model.getRowCount() == 0) {
            JOptionPane.showMessageDialog(this, "No data to export.");
            return;
        }

        DateTimeFormatter fmt = DateTimeFormatter.ofPattern("yyyyMMdd_HHmm");
        String filename = getTitle().replace("CRMS / ", "").replace(" ", "_") + "_Export_" + LocalDateTime.now().format(fmt) + ".xlsx";

        try (XSSFWorkbook workbook = new XSSFWorkbook();
             FileOutputStream fos = new FileOutputStream(filename)) {

            XSSFSheet sheet = workbook.createSheet("Data");
            Row header = sheet.createRow(0);

            // Header row
            for (int c = 0; c < model.getColumnCount(); c++) {
                Cell cell = header.createCell(c);
                cell.setCellValue(model.getColumnName(c));
            }

            // Data rows
            for (int r = 0; r < model.getRowCount(); r++) {
                Row row = sheet.createRow(r + 1);
                for (int c = 0; c < model.getColumnCount(); c++) {
                    Object value = model.getValueAt(r, c);
                    row.createCell(c).setCellValue(value == null ? "" : value.toString());
                }
            }

            // Auto size columns
            for (int c = 0; c < model.getColumnCount(); c++) {
                sheet.autoSizeColumn(c);
            }

            workbook.write(fos);
            JOptionPane.showMessageDialog(this, "Data exported successfully!\nSaved as: " + filename);

        } catch (Exception e) {
            JOptionPane.showMessageDialog(this, "Export failed: " + e.getMessage());
        }
    }

    public static void main(String[] args) {
        SwingUtilities.invokeLater(() -> new AttendanceForm().setVisible(true));
    }
}
