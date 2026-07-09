package conference;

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



public class ConferenceForm extends JFrame {

    private JLabel lblTitle, lblStatus, lblSelected;
    private JTable tbl;
    private JTextField txtConfID, txtTitleField, txtVenue, txtNo;
    private JButton btnAdd, btnUpdate, btnDelete, btnClear, btnGoParticipants, btnGoAttend, btnExport;

    public ConferenceForm() {
        setTitle("CRMS / Conference List");
        setSize(1000, 640);
        setLayout(null);
        setLocationRelativeTo(null);
        setDefaultCloseOperation(JFrame.DISPOSE_ON_CLOSE);
        initGUI();
        loadData();
        setupSelection();
    }

    private void initGUI() {
        getContentPane().setBackground(java.awt.Color.WHITE);

        lblTitle = new JLabel("CRMS / Conference List");
        lblTitle.setFont(new Font("Segoe UI", Font.BOLD, 18));
        lblTitle.setBounds(20, 10, 600, 30);
        add(lblTitle);

        btnGoParticipants = new JButton("Go to Participants");
        btnGoParticipants.setBounds(620, 10, 150, 28);
        btnGoParticipants.addActionListener(e -> { new participant.ParticipantForm().setVisible(true); this.dispose(); });
        add(btnGoParticipants);

        btnGoAttend = new JButton("Go to Attendance");
        btnGoAttend.setBounds(780, 10, 150, 28);
        btnGoAttend.addActionListener(e -> { new attendance.AttendanceForm().setVisible(true); this.dispose(); });
        add(btnGoAttend);

        btnExport = new JButton("Export Data");
        btnExport.setBounds(620, 46, 310, 28);
        btnExport.addActionListener(e -> exportData());
        add(btnExport);

        int x = 20, y = 60;
        addLabel("ConfID:", x, y);
        txtConfID = addTextField(x + 120, y); txtConfID.setEnabled(false); y += 35;
        addLabel("Title:", x, y);
        txtTitleField = addTextField(x + 120, y); y += 35;
        addLabel("Venue:", x, y);
        txtVenue = addTextField(x + 120, y); y += 35;
        addLabel("No. of Attendees:", x, y);
        txtNo = addTextField(x + 120, y); y += 35;

        btnAdd = new JButton("Create"); btnAdd.setBounds(x + 10, y, 80, 30); btnAdd.addActionListener(e -> addConference()); add(btnAdd);
        btnUpdate = new JButton("Update"); btnUpdate.setBounds(x + 105, y, 80, 30); btnUpdate.addActionListener(e -> updateConference()); add(btnUpdate);
        btnDelete = new JButton("Delete"); btnDelete.setBounds(x + 200, y, 80, 30); btnDelete.addActionListener(e -> deleteConference()); add(btnDelete);
        btnClear = new JButton("Clear"); btnClear.setBounds(x + 300, y, 80, 30); btnClear.addActionListener(e -> clearFields()); add(btnClear);

        lblSelected = new JLabel("Selected ID: None"); lblSelected.setBounds(20, 340, 300, 25); add(lblSelected);
        lblStatus = new JLabel("Status:"); lblStatus.setBounds(20, 370, 800, 25); add(lblStatus);

        tbl = new JTable(new DefaultTableModel(new Object[]{"confID", "Title", "Venue", "no_of_attendees"}, 0));
        JScrollPane jsp = new JScrollPane(tbl); jsp.setBounds(420, 90, 540, 520); add(jsp);
    }

    private void addLabel(String t, int x, int y) { JLabel l = new JLabel(t); l.setBounds(x, y, 120, 25); add(l); }
    private JTextField addTextField(int x, int y) { JTextField tf = new JTextField(); tf.setBounds(x, y, 260, 25); add(tf); return tf; }

    private void loadData() {
        DefaultTableModel model = (DefaultTableModel) tbl.getModel(); model.setRowCount(0);
        try (Connection conn = DBConn.getConnection();
             PreparedStatement pst = conn.prepareStatement("SELECT * FROM conference");
             ResultSet rs = pst.executeQuery()) {
            while (rs.next()) {
                model.addRow(new Object[]{ rs.getInt("confID"), rs.getString("title"), rs.getString("venue"), rs.getInt("no_of_attendees") });
            }
            lblStatus.setText("Loaded conferences.");
        } catch (Exception ex) { lblStatus.setText("Load error: " + ex.getMessage()); }
    }

    private void setupSelection() {
        tbl.setSelectionMode(ListSelectionModel.SINGLE_SELECTION);
        tbl.getSelectionModel().addListSelectionListener(e -> {
            if (!e.getValueIsAdjusting() && tbl.getSelectedRow() != -1) {
                int r = tbl.getSelectedRow();
                txtConfID.setText(tbl.getValueAt(r, 0).toString());
                txtTitleField.setText(tbl.getValueAt(r, 1).toString());
                txtVenue.setText(tbl.getValueAt(r, 2).toString());
                txtNo.setText(tbl.getValueAt(r, 3).toString());
                lblSelected.setText("Selected ID: " + txtConfID.getText());
            }
        });
    }

    private boolean validateInput(boolean requireId) {
        if (txtTitleField.getText().trim().isEmpty()) { JOptionPane.showMessageDialog(this,"Title required."); return false; }
        if (txtVenue.getText().trim().isEmpty()) { JOptionPane.showMessageDialog(this,"Venue required."); return false; }
        if (requireId && txtConfID.getText().trim().isEmpty()) { JOptionPane.showMessageDialog(this,"Select a record."); return false; }
        return true;
    }

    private void addConference() {
        if (!validateInput(false)) return;
        String sql = "INSERT INTO conference(title, venue, no_of_attendees) VALUES (?, ?, ?)";
try (Connection conn = DBConn.getConnection(); PreparedStatement pst = conn.prepareStatement(sql)) {
    pst.setString(1, txtTitleField.getText().trim());
    pst.setString(2, txtVenue.getText().trim());
    pst.setInt(3, Integer.parseInt(txtNo.getText().trim()));
    pst.executeUpdate();
            lblStatus.setText("Conference added ✅");
            loadData(); clearFields();
        } catch (Exception ex) { lblStatus.setText("Add failed: " + ex.getMessage()); }
    }

    private void updateConference() {
        if (!validateInput(true)) return;
        int id = Integer.parseInt(txtConfID.getText().trim());
        int confirm = JOptionPane.showConfirmDialog(this,"Update this conference?","Confirm",JOptionPane.YES_NO_OPTION);
        if (confirm != JOptionPane.YES_OPTION) return;
        String sql = "UPDATE conference SET title=?, venue=?, no_of_attendees=? WHERE confID=?";
        try (Connection conn = DBConn.getConnection(); PreparedStatement pst = conn.prepareStatement(sql)) {
            pst.setString(1, txtTitleField.getText().trim());
pst.setString(2, txtVenue.getText().trim());
pst.setInt(3, Integer.parseInt(txtNo.getText().trim()));
pst.setInt(4, id);

            int rows = pst.executeUpdate();
            lblStatus.setText(rows>0 ? "Conference Updated ✅" : "Update failed.");
            loadData(); clearFields();
        } catch (Exception ex) { lblStatus.setText("Update failed: " + ex.getMessage()); }
    }

    private void deleteConference() {
        if (txtConfID.getText().trim().isEmpty()) { JOptionPane.showMessageDialog(this,"Select a conference."); return; }
        int id = Integer.parseInt(txtConfID.getText().trim());
        int confirm = JOptionPane.showConfirmDialog(this,"Delete? Related attendance will be removed.","Confirm",JOptionPane.YES_NO_OPTION);
        if (confirm != JOptionPane.YES_OPTION) return;
        String sql = "DELETE FROM conference WHERE confID=?";
        try (Connection conn = DBConn.getConnection(); PreparedStatement pst = conn.prepareStatement(sql)) {
            pst.setInt(1, id);
            int rows = pst.executeUpdate();
            lblStatus.setText(rows>0 ? "Deleted ✅" : "Delete failed.");
            loadData(); clearFields();
        } catch (Exception ex) { lblStatus.setText("Delete failed: " + ex.getMessage()); }
    }

    private void clearFields() {
        txtConfID.setText(""); txtTitleField.setText(""); txtVenue.setText(""); txtNo.setText("");
        lblSelected.setText("Selected ID: None"); tbl.clearSelection();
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

    public static void main(String[] args) { SwingUtilities.invokeLater(() -> new ConferenceForm().setVisible(true)); }
}
