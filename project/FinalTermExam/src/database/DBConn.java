package database;
import java.sql.Connection;
import java.sql.DriverManager;

public class DBConn {
    public static Connection getConnection() {
        try {
            Class.forName("com.mysql.cj.jdbc.Driver");
            // Updated to your new database name
            return DriverManager.getConnection(
                "jdbc:mysql://localhost:3306/conference_registration_db",
                "root",
                "" // Add your password here if you set one
            );
        } catch (Exception e) {
            System.out.println("Connection Error: " + e.getMessage());
            return null;
        }
    }
}
