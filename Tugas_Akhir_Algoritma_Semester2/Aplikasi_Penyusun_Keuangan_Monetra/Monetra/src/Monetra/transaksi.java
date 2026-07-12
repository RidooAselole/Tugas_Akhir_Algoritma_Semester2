package Monetra;

public class transaksi {
    private int id;
    private String tanggal;
    private String jenis;
    private double jumlah;
    private String keterangan;

    // Constructor
    public transaksi(int id, String tanggal, String jenis, double jumlah, String keterangan) {
        this.id = id;
        this.tanggal = tanggal;
        this.jenis = jenis;
        this.jumlah = jumlah;
        this.keterangan = keterangan;
    }

    // Getter dan Setter (Sangat penting di materi Struktur Data/OOP)
    public int getId() { return id; }
    public void setId(int id) { this.id = id; }

    public String getTanggal() { return tanggal; }
    public void setTanggal(String tanggal) { this.tanggal = tanggal; }

    public String getJenis() { return jenis; }
    public void setJenis(String jenis) { this.jenis = jenis; }

    public double getJumlah() { return jumlah; }
    public void setJumlah(double jumlah) { this.jumlah = jumlah; }

    public String getKeterangan() { return keterangan; }
    public void setKeterangan(String keterangan) { this.keterangan = keterangan; }
}