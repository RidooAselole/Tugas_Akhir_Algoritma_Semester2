package Monetra;

import javax.swing.SwingUtilities;

public class MainApp {
    public static void main(String[] args) {
        System.out.println("--- Menjalankan Aplikasi Monetra ---");
        
        // Memanggil UI FormKeuangan menggunakan Thread Swing
        SwingUtilities.invokeLater(new Runnable() {
        	@Override
        	public void run() {
        		FormKeuangan form = new FormKeuangan();
        		form.setVisible(true);
        	}
        });
    }
}