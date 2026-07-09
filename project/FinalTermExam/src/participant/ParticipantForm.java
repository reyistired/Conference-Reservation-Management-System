package participant;

// GUI
import java.awt.Color;
import java.awt.Font;
import javax.swing.*;
import javax.swing.table.DefaultTableModel;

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

// DB connection
import database.DBConn;


public class ParticipantForm extends JFrame {

    private JLabel lblTitle, lblStatus, lblSelected;
    private JTable tbl;
    private JTextField txtEmpID, txtFname, txtMI, txtLname, txtAge, txtEmail, txtAddress, txtOffice;
    private JComboBox<String> cmbGender;
    private JButton btnAdd, btnUpdate, btnDelete, btnClear, btnGoConf, btnGoAttend, btnExport;

    public ParticipantForm() {
        setTitle("CRMS / Participants List");
        setSize(1100, 660);
        setLayout(null);
        setLocationRelativeTo(null);
        setDefaultCloseOperation(JFrame.DISPOSE_ON_CLOSE);
        initGUI();
        loadData();
        setupTableSelection();
    }

    private void initGUI() {
        getContentPane().setBackground(java.awt.Color.WHITE);

        lblTitle = new JLabel("CRMS / Participants List");
        lblTitle.setFont(new Font("Segoe UI", Font.BOLD, 18));
        lblTitle.setBounds(20, 10, 600, 30);
        add(lblTitle);

        // top navigation buttons
        btnGoConf = new JButton("Go to Conferences");
        btnGoConf.setBounds(700, 10, 150, 28);
        btnGoConf.addActionListener(e -> {
            new conference.ConferenceForm().setVisible(true);
            this.dispose();
        });
        add(btnGoConf);

        btnGoAttend = new JButton("Go to Attendance");
        btnGoAttend.setBounds(860, 10, 150, 28);
        btnGoAttend.addActionListener(e -> {
            new attendance.AttendanceForm().setVisible(true);
            this.dispose();
        });
        add(btnGoAttend);

        btnExport = new JButton("Export Data");
        btnExport.setBounds(700, 46, 310, 28);
        btnExport.addActionListener(e -> exportData());
        add(btnExport);

        // Left panel - fields
        int x = 20, y = 60;
        addLabel("EmpID:", x, y);
        txtEmpID = addTextField(x + 110, y); txtEmpID.setEnabled(false); y += 35;
        addLabel("First Name:", x, y);
        txtFname = addTextField(x + 110, y); y += 35;
        addLabel("MI:", x, y);
        txtMI = addTextField(x + 110, y); y += 35;
        addLabel("Last Name:", x, y);
        txtLname = addTextField(x + 110, y); y += 35;
        addLabel("Age:", x, y);
        txtAge = addTextField(x + 110, y); y += 35;
        addLabel("Gender:", x, y);
        cmbGender = new JComboBox<>(new String[]{"Male", "Female"});
        cmbGender.setBounds(x + 110, y, 200, 25); add(cmbGender); y += 35;
        addLabel("Email:", x, y);
        txtEmail = addTextField(x + 110, y); y += 35;
        addLabel("Address:", x, y);
        txtAddress = addTextField(x + 110, y); y += 35;
        addLabel("Office:", x, y);
        txtOffice = addTextField(x + 110, y); y += 35;

        // buttons
        btnAdd = new JButton("Create");
        btnAdd.setBounds(x + 10, y + 10, 80, 30);
        btnAdd.addActionListener(e -> addParticipant());
        add(btnAdd);

        btnUpdate = new JButton("Update");
        btnUpdate.setBounds(x + 105, y + 10, 80, 30);
        btnUpdate.addActionListener(e -> updateParticipant());
        add(btnUpdate);

        btnDelete = new JButton("Delete");
        btnDelete.setBounds(x + 200, y + 10, 80, 30);
        btnDelete.addActionListener(e -> deleteParticipant());
        add(btnDelete);

        btnClear = new JButton("Clear");
        btnClear.setBounds(x + 300, y + 10, 80, 30);
        btnClear.addActionListener(e -> clearFields());
        add(btnClear);

        lblSelected = new JLabel("Selected ID: None");
        lblSelected.setBounds(20, 480, 300, 25);
        add(lblSelected);

        lblStatus = new JLabel("Status:");
        lblStatus.setBounds(20, 520, 1000, 25);
        add(lblStatus);

        // table
        tbl = new JTable(new DefaultTableModel(
                new Object[]{"empID", "First Name", "MI", "Last Name", "Age", "Gender", "Email", "Address", "Office"}, 0));
        JScrollPane jsp = new JScrollPane(tbl);
        jsp.setBounds(430, 90, 640, 520);
        add(jsp);
    }

    private void addLabel(String t, int x, int y) {
        JLabel l = new JLabel(t);
        l.setBounds(x, y, 100, 25);
        add(l);
    }

    private JTextField addTextField(int x, int y) {
        JTextField tf = new JTextField();
        tf.setBounds(x, y, 280, 25);
        add(tf);
        return tf;
    }

    private void loadData() {
        DefaultTableModel model = (DefaultTableModel) tbl.getModel();
        model.setRowCount(0);
        try (Connection conn = DBConn.getConnection();
             PreparedStatement pst = conn.prepareStatement("SELECT * FROM participant");
             ResultSet rs = pst.executeQuery()) {
            while (rs.next()) {
                model.addRow(new Object[]{
                        rs.getInt("empID"),
                        rs.getString("fname"),
                        rs.getString("mi"),
                        rs.getString("lname"),
                        rs.getInt("age"),
                        rs.getString("gender"),
                        rs.getString("email"),
                        rs.getString("address"),
                        rs.getString("office")
                });
            }
            lblStatus.setText("Loaded participants.");
        } catch (Exception ex) {
            lblStatus.setText("Load error: " + ex.getMessage());
        }
    }

    private void setupTableSelection() {
        tbl.setSelectionMode(ListSelectionModel.SINGLE_SELECTION);
        tbl.getSelectionModel().addListSelectionListener(e -> {
            if (!e.getValueIsAdjusting() && tbl.getSelectedRow() != -1) {
                int r = tbl.getSelectedRow();
                txtEmpID.setText(tbl.getValueAt(r, 0).toString());
                txtFname.setText(tbl.getValueAt(r, 1).toString());
                txtMI.setText(tbl.getValueAt(r, 2).toString());
                txtLname.setText(tbl.getValueAt(r, 3).toString());
                txtAge.setText(tbl.getValueAt(r, 4).toString());
                cmbGender.setSelectedItem(tbl.getValueAt(r, 5).toString());
                txtEmail.setText(tbl.getValueAt(r, 6).toString());
                txtAddress.setText(tbl.getValueAt(r, 7).toString());
                txtOffice.setText(tbl.getValueAt(r, 8).toString());
                lblSelected.setText("Selected ID: " + txtEmpID.getText());
            }
        });
    }

    private boolean validateInput(boolean requireId) {
        if (txtFname.getText().trim().isEmpty()) { JOptionPane.showMessageDialog(this, "First name required."); return false; }
        if (txtLname.getText().trim().isEmpty()) { JOptionPane.showMessageDialog(this, "Last name required."); return false; }
        if (txtAge.getText().trim().isEmpty()) { JOptionPane.showMessageDialog(this, "Age required."); return false; }
        try { Integer.parseInt(txtAge.getText().trim()); } catch (NumberFormatException e) { JOptionPane.showMessageDialog(this,"Age must be a number."); return false; }
        if (txtEmail.getText().trim().isEmpty() || !txtEmail.getText().contains("@")) { JOptionPane.showMessageDialog(this,"Enter a valid email."); return false; }
        if (requireId) {
            if (txtEmpID.getText().trim().isEmpty()) { JOptionPane.showMessageDialog(this,"Select a record first."); return false; }
        }
        String mi = txtMI.getText().trim();
if (!mi.isEmpty() && !mi.matches("[a-zA-Z]")) {
    JOptionPane.showMessageDialog(this, "Middle initial must be a single letter.");
}

        return true;
    }

    private void addParticipant() {
        if (!validateInput(false)) return;
        String sql = "INSERT INTO participant(fname, mi, lname, email, age, address, office, gender) VALUES (?, ?, ?, ?, ?, ?, ?, ?)";
        try (Connection conn = DBConn.getConnection();
             PreparedStatement pst = conn.prepareStatement(sql)) {
            pst.setString(1, txtFname.getText().trim());
            pst.setString(2, txtMI.getText().trim());
            pst.setString(3, txtLname.getText().trim());
            pst.setString(4, txtEmail.getText().trim());
            pst.setInt(5, Integer.parseInt(txtAge.getText().trim()));
            pst.setString(6, txtAddress.getText().trim());
            pst.setString(7, txtOffice.getText().trim());
            pst.setString(8, cmbGender.getSelectedItem().toString());
            pst.executeUpdate();
            lblStatus.setText("Record Added ✅");
            loadData();
            clearFields();
        } catch (Exception ex) {
            lblStatus.setText("Insert failed: " + ex.getMessage());
        }
    }

    private void updateParticipant() {
        if (!validateInput(true)) return;
        int id = Integer.parseInt(txtEmpID.getText().trim());
        int confirm = JOptionPane.showConfirmDialog(this, "Update this record?", "Confirm", JOptionPane.YES_NO_OPTION);
        if (confirm != JOptionPane.YES_OPTION) return;
        String sql = "UPDATE participant SET fname=?, mi=?, lname=?, email=?, age=?, address=?, office=?, gender=? WHERE empID=?";
        try (Connection conn = DBConn.getConnection();
             PreparedStatement pst = conn.prepareStatement(sql)) {
            pst.setString(1, txtFname.getText().trim());
            pst.setString(2, txtMI.getText().trim());
            pst.setString(3, txtLname.getText().trim());
            pst.setString(4, txtEmail.getText().trim());
            pst.setInt(5, Integer.parseInt(txtAge.getText().trim()));
            pst.setString(6, txtAddress.getText().trim());
            pst.setString(7, txtOffice.getText().trim());
            pst.setString(8, cmbGender.getSelectedItem().toString());
            pst.setInt(9, id);
            int rows = pst.executeUpdate();
            lblStatus.setText(rows > 0 ? "Record Updated ✅" : "Update failed.");
            loadData();
            clearFields();
        } catch (Exception ex) {
            lblStatus.setText("Update failed: " + ex.getMessage());
        }
    }

    private void deleteParticipant() {
        if (txtEmpID.getText().trim().isEmpty()) { JOptionPane.showMessageDialog(this,"Select record to delete."); return; }
        int id = Integer.parseInt(txtEmpID.getText().trim());
        int confirm = JOptionPane.showConfirmDialog(this, "Delete this record?","Confirm", JOptionPane.YES_NO_OPTION);
        if (confirm != JOptionPane.YES_OPTION) return;
        String sql = "DELETE FROM participant WHERE empID=?";
        try (Connection conn = DBConn.getConnection();
             PreparedStatement pst = conn.prepareStatement(sql)) {
            pst.setInt(1, id);
            int rows = pst.executeUpdate();
            lblStatus.setText(rows > 0 ? "Record Deleted ✅" : "Delete failed.");
            loadData();
            clearFields();
        } catch (Exception ex) {
            lblStatus.setText("Delete failed: " + ex.getMessage());
        }
    }

    private void clearFields() {
        txtEmpID.setText("");
        txtFname.setText("");
        txtMI.setText("");
        txtLname.setText("");
        txtAge.setText("");
        cmbGender.setSelectedIndex(0);
        txtEmail.setText("");
        txtAddress.setText("");
        txtOffice.setText("");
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
        SwingUtilities.invokeLater(() -> new ParticipantForm().setVisible(true));
    }
}
