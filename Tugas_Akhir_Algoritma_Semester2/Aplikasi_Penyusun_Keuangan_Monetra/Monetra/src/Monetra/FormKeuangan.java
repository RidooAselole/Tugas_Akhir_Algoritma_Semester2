package Monetra;

import javax.swing.*;
import javax.swing.table.DefaultTableModel;
import javax.swing.table.TableColumnModel;
import javax.swing.table.DefaultTableCellRenderer;
import java.awt.*;
import java.awt.event.ActionEvent;
import java.awt.event.ActionListener;
import java.sql.Connection;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.text.SimpleDateFormat;
import java.util.Date;

// IMPORTS BARU UNTUK FITUR REKAMAN & JARINGAN WIT.AI
import javax.sound.sampled.*;
import java.io.*;
import java.net.HttpURLConnection;
import java.net.URL;

public class FormKeuangan extends JFrame {
    // Komponen Input UI
    private JTextField txtJumlah, txtKeterangan;
    private JComboBox<String> cbJenis;
    private JButton btnSimpan;
    private JButton btnHapus;
    private JButton btnUbah;
    private JLabel lblSaldo;	
    
    // Komponen Model, Tabel UI, dan Pencarian
    private JTable tabelData;
    private DefaultTableModel modelTabel;
    private JTextField txtCari;
    
    // Komponen Baru untuk Filter Bulan
    private JComboBox<String> cbFilterBulan;

    // KOMPONEN FITUR SPEECH TO TEXT & EXCEL
    private JButton btnSuara;
    private JButton btnEkspor; // <--- Tambahan Komponen Baru untuk Excel
    
    // Sudah dikoreksi menggunakan Client Access Token dari screenshot Wit.ai kamu
    private final String WIT_AI_TOKEN = "ENASYZHZZVBB2PDEQVNNHOUNSMJNTFIN";
    
    public FormKeuangan() {
        // 1. Inisialisasi dan Pengaturan Frame Utama
        setTitle("Monetra - Pencatat Keuangan Pribadi");
        setSize(550, 710); 
        setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
        setLocationRelativeTo(null);
        setResizable(false);
        
        getContentPane().setBackground(new Color(248, 249, 250));
        
        setLayout(new GridBagLayout());
        GridBagConstraints gbc = new GridBagConstraints();
        gbc.insets = new Insets(8, 8, 8, 8);
        gbc.fill = GridBagConstraints.HORIZONTAL;

        // 2. Komponen Informasi Sisa Saldo (Baris 0)
        gbc.gridx = 0; gbc.gridy = 0;
        gbc.gridwidth = 2; 
        lblSaldo = new JLabel("Sisa Saldo: Rp0");
        lblSaldo.setFont(new Font("Arial", Font.BOLD, 18)); 
        lblSaldo.setForeground(new Color(41, 128, 185)); 
        lblSaldo.setHorizontalAlignment(SwingConstants.CENTER); 
        add(lblSaldo, gbc);
        
        gbc.gridwidth = 1; 

        // 3. Komponen Input Jenis Transaksi (Baris 1)
        gbc.gridx = 0; gbc.gridy = 1;
        JLabel lblJenis = new JLabel("Jenis Transaksi:");
        lblJenis.setFont(new Font("Arial", Font.PLAIN, 12));
        add(lblJenis, gbc);
        
        gbc.gridx = 1;
        String[] jenis = {"Pemasukan", "Pengeluaran"};
        cbJenis = new JComboBox<>(jenis);
        cbJenis.setFont(new Font("Arial", Font.PLAIN, 12));
        add(cbJenis, gbc);

        // 4. Komponen Input Jumlah Nominal (Baris 2)
        gbc.gridx = 0; gbc.gridy = 2;
        JLabel lblJml = new JLabel("Jumlah (Rp):");
        lblJml.setFont(new Font("Arial", Font.PLAIN, 12));
        add(lblJml, gbc);
        
        gbc.gridx = 1;
        txtJumlah = new JTextField(15);
        txtJumlah.setFont(new Font("Arial", Font.PLAIN, 12));
        add(txtJumlah, gbc);

        // 5. Komponen Input Keterangan (Baris 3)
        gbc.gridx = 0; gbc.gridy = 3;
        JLabel lblKet = new JLabel("Keterangan:");
        lblKet.setFont(new Font("Arial", Font.PLAIN, 12));
        add(lblKet, gbc);
        
        gbc.gridx = 1;
        txtKeterangan = new JTextField(15);
        txtKeterangan.setFont(new Font("Arial", Font.PLAIN, 12));
        add(txtKeterangan, gbc);

        // 6. Komponen Tombol Simpan (Baris 4)
        gbc.gridx = 0; gbc.gridy = 4;
        gbc.gridwidth = 2;
        btnSimpan = new JButton("Simpan ke Database");
        btnSimpan.setFont(new Font("Arial", Font.BOLD, 12));
        btnSimpan.setBackground(new Color(46, 204, 113));
        btnSimpan.setForeground(Color.WHITE);
        btnSimpan.setFocusPainted(false); 
        add(btnSimpan, gbc);
        
        // 7. Komponen Tombol Ubah (Baris 5 - Sebelah Kiri)
        gbc.gridx = 0; gbc.gridy = 5;
        gbc.gridwidth = 1; 
        btnUbah = new JButton("Ubah Data");
        btnUbah.setFont(new Font("Arial", Font.BOLD, 12));
        btnUbah.setBackground(new Color(241, 196, 15)); 
        btnUbah.setForeground(Color.WHITE);
        btnUbah.setFocusPainted(false);
        add(btnUbah, gbc);

        // 8. Komponen Tombol Hapus (Baris 5 - Sebelah Kanan)
        gbc.gridx = 1; gbc.gridy = 5;
        gbc.gridwidth = 1; 
        btnHapus = new JButton("Hapus Data");
        btnHapus.setFont(new Font("Arial", Font.BOLD, 12));
        btnHapus.setBackground(new Color(231, 76, 60)); 
        btnHapus.setForeground(Color.WHITE);
        btnHapus.setFocusPainted(false);
        add(btnHapus, gbc);

        // 9. Komponen Filter Bulan Baru (Baris 6)
        gbc.gridx = 0; gbc.gridy = 6;
        JLabel lblFilter = new JLabel("Pilih Bulan:");
        lblFilter.setFont(new Font("Arial", Font.BOLD, 12));
        add(lblFilter, gbc);
        
        gbc.gridx = 1;
        String[] daftarBulan = {
            "Semua Bulan", "Januari", "Februari", "Maret", "April", "Mei", 
            "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"
        };
        cbFilterBulan = new JComboBox<>(daftarBulan);
        cbFilterBulan.setFont(new Font("Arial", Font.PLAIN, 12));
        add(cbFilterBulan, gbc);

        // 10. Komponen Kotak Pencarian Teks (Baris 7)
        gbc.gridx = 0; gbc.gridy = 7;
        JLabel lblCari = new JLabel("Cari Teks:");
        lblCari.setFont(new Font("Arial", Font.ITALIC, 12)); 
        add(lblCari, gbc);
        
        gbc.gridx = 1;
        txtCari = new JTextField(15);
        txtCari.setFont(new Font("Arial", Font.PLAIN, 12));
        add(txtCari, gbc);

        // ===== POSISI TOMBOL SUARA & EXCEL (Baris 8 - Berdampingan) =====
        gbc.gridx = 0; gbc.gridy = 8;
        gbc.gridwidth = 1;
        btnSuara = new JButton("🎙️ Isi Lewat Suara");
        btnSuara.setFont(new Font("Arial", Font.BOLD, 12));
        btnSuara.setBackground(new Color(155, 89, 182)); // Warna ungu
        btnSuara.setForeground(Color.WHITE);
        btnSuara.setFocusPainted(false);
        add(btnSuara, gbc);

        gbc.gridx = 1; gbc.gridy = 8;
        gbc.gridwidth = 1;
        btnEkspor = new JButton("❇️ Ekspor Excel");
        btnEkspor.setFont(new Font("Arial", Font.BOLD, 12));
        btnEkspor.setBackground(new Color(39, 174, 96)); // Warna hijau khas Excel
        btnEkspor.setForeground(Color.WHITE);
        btnEkspor.setFocusPainted(false);
        add(btnEkspor, gbc);

        // 11. Pengaturan Komponen JTable (Diturunkan ke Baris 9)
        gbc.gridx = 0; gbc.gridy = 9;
        gbc.gridwidth = 2;
        gbc.weighty = 1.0;
        gbc.fill = GridBagConstraints.BOTH;

        String[] namaKolom = {"No", "Tanggal", "Jenis", "Jumlah", "Keterangan", "ID_Asli"};
        modelTabel = new DefaultTableModel(namaKolom, 0);
        tabelData = new JTable(modelTabel);
        
        // KOSMETIK TABEL DATA
        tabelData.setFont(new Font("Arial", Font.PLAIN, 12));
        tabelData.setRowHeight(24); 
        tabelData.setShowVerticalLines(false); 
        tabelData.setSelectionBackground(new Color(52, 152, 219)); 
        tabelData.setSelectionForeground(Color.WHITE);
        
        // KOSMETIK HEADER TABEL
        tabelData.getTableHeader().setFont(new Font("Arial", Font.BOLD, 12));
        tabelData.getTableHeader().setBackground(new Color(52, 73, 94)); 
        tabelData.getTableHeader().setForeground(Color.WHITE);

        // ALIGNMENT CELL RENDERER
        DefaultTableCellRenderer renderTengah = new DefaultTableCellRenderer();
        renderTengah.setHorizontalAlignment(JLabel.CENTER);
        
        DefaultTableCellRenderer renderKanan = new DefaultTableCellRenderer();
        renderKanan.setHorizontalAlignment(JLabel.RIGHT);

        TableColumnModel tcm = tabelData.getColumnModel();
        
        tcm.getColumn(0).setCellRenderer(renderTengah); 
        tcm.getColumn(0).setPreferredWidth(40);
        tcm.getColumn(0).setMaxWidth(50);
        
        tcm.getColumn(1).setCellRenderer(renderTengah); 
        tcm.getColumn(1).setPreferredWidth(90);
        
        tcm.getColumn(2).setCellRenderer(renderTengah); 
        tcm.getColumn(2).setPreferredWidth(90);
        
        tcm.getColumn(3).setCellRenderer(renderKanan);  
        tcm.getColumn(3).setPreferredWidth(100);
        
        tcm.getColumn(5).setMinWidth(0);
        tcm.getColumn(5).setMaxWidth(0);
        tcm.getColumn(5).setPreferredWidth(0);

        JScrollPane scrollPane = new JScrollPane(tabelData);
        add(scrollPane, gbc);

        // Memuat Data Awal dari Database
        tampilkanDataTabel();

        // EVENT LISTENER UNTUK TOMBOL SUARA WIT.AI
        btnSuara.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                btnSuara.setText("🎙️ Mendengarkan (4 detik)...");
                btnSuara.setEnabled(false);

                Thread voiceThread = new Thread(() -> {
                    File audioFile = rekamAudio(4); 
                    
                    if (audioFile != null) {
                        btnSuara.setText("⏳ Mengirim ke Wit.ai...");
                        String hasilTeks = kirimKeWitAI(audioFile);
                        
                        SwingUtilities.invokeLater(() -> {
                            prosesTeksKeForm(hasilTeks);
                            btnSuara.setText("🎙️ Isi Lewat Suara");
                            btnSuara.setEnabled(true);
                        });
                    } else {
                        SwingUtilities.invokeLater(() -> {
                            btnSuara.setText("🎙️ Isi Lewat Suara");
                            btnSuara.setEnabled(true);
                        });
                    }
                });
                voiceThread.start();
            }
        });

        // Event Listener Aksi Tombol Ekspor Excel Baru
        btnEkspor.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                eksporKeExcel();
            }
        });

        // Event Listener Aksi Perubahan Dropdown Filter Bulan
        cbFilterBulan.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                tampilkanDataTabel(); 
            }
        });

        // Event Listener untuk Aksi Tombol Simpan
        btnSimpan.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                simpanData();
            }
        });

        // Event Listener untuk Aksi Tombol Hapus
        btnHapus.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                hapusData();
            }
        });
        
        // Event Listener untuk Aksi Tombol Ubah
        btnUbah.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                ubahData();
            }
        });

        // Event Listener Klik Baris Tabel (Mengisi Form Otomatis)
        tabelData.addMouseListener(new java.awt.event.MouseAdapter() {
            @Override
            public void mouseClicked(java.awt.event.MouseEvent evt) {
                int barisTerpilih = tabelData.getSelectedRow();
                if (barisTerpilih != -1) {
                    int barisModel = tabelData.convertRowIndexToModel(barisTerpilih);
                    
                    String jenis = modelTabel.getValueAt(barisModel, 2).toString();
                    String jumlah = modelTabel.getValueAt(barisModel, 3).toString();
                    String keterangan = modelTabel.getValueAt(barisModel, 4).toString();
                    
                    cbJenis.setSelectedItem(jenis);
                    
                    if (jumlah.endsWith(".0")) {
                        jumlah = jumlah.substring(0, jumlah.length() - 2);
                    }
                    txtJumlah.setText(jumlah);
                    txtKeterangan.setText(keterangan);
                }
            }
        });

        // Logika Fitur Pencarian / Filter Otomatis pada Tabel (Real-time)
        javax.swing.table.TableRowSorter<DefaultTableModel> sorter = new javax.swing.table.TableRowSorter<>(modelTabel);
        tabelData.setRowSorter(sorter);

        txtCari.getDocument().addDocumentListener(new javax.swing.event.DocumentListener() {
            private void saringData() {
                String teks = txtCari.getText();
                if (teks.trim().length() == 0) {
                    sorter.setRowFilter(null);
                } else {
                    sorter.setRowFilter(javax.swing.RowFilter.regexFilter("(?i)" + teks));
                }
            }

            @Override
            public void insertUpdate(javax.swing.event.DocumentEvent e) { saringData(); }

            @Override
            public void removeUpdate(javax.swing.event.DocumentEvent e) { saringData(); }

            @Override
            public void changedUpdate(javax.swing.event.DocumentEvent e) { saringData(); }
        });
    }

    // ================= FITUR LOGIKA SUARA (SPEECH TO TEXT) =================

    private File rekamAudio(int durasiDetik) {
        File fileAudio = new File("audio_input.wav");
        AudioFormat format = new AudioFormat(16000, 16, 1, true, false);
        DataLine.Info info = new DataLine.Info(TargetDataLine.class, format);

        if (!AudioSystem.isLineSupported(info)) {
            JOptionPane.showMessageDialog(this, "Mikrofon hardware tidak terdeteksi!", "Error Hardware", JOptionPane.ERROR_MESSAGE);
            return null;
        }

        try {
            TargetDataLine line = (TargetDataLine) AudioSystem.getLine(info);
            line.open(format);
            line.start();

            Thread penghentiRekaman = new Thread(() -> {
                try {
                    Thread.sleep(durasiDetik * 1000);
                    line.stop();
                    line.close();
                } catch (InterruptedException ex) {
                    ex.printStackTrace();
                }
            });

            penghentiRekaman.start();
            AudioSystem.write(new AudioInputStream(line), AudioFileFormat.Type.WAVE, fileAudio);
            return fileAudio;

        } catch (Exception ex) {
            ex.printStackTrace();
            return null;
        }
    }

    private String kirimKeWitAI(File fileAudio) {
        try {
            String urlString = "https://api.wit.ai/speech?v=20260626"; 
            URL url = new URL(urlString);
            HttpURLConnection conn = (HttpURLConnection) url.openConnection();
            conn.setRequestMethod("POST");
            
            conn.setRequestProperty("Authorization", "Bearer " + WIT_AI_TOKEN);
            conn.setRequestProperty("Content-Type", "audio/wav");
            conn.setDoOutput(true);

            OutputStream os = conn.getOutputStream();
            FileInputStream fis = new FileInputStream(fileAudio);
            byte[] buffer = new byte[4096];
            int bytesRead;
            while ((bytesRead = fis.read(buffer)) != -1) {
                os.write(buffer, 0, bytesRead);
            }
            fis.close();
            os.close();

            BufferedReader br = new BufferedReader(new InputStreamReader(conn.getInputStream(), "UTF-8"));
            StringBuilder respon = new StringBuilder();
            String baris;
            while ((baris = br.readLine()) != null) {
                respon.append(baris);
            }
            br.close();

            return respon.toString();

        } catch (Exception ex) {
            ex.printStackTrace();
        }
        return "";
    }

    private void prosesTeksKeForm(String jsonResult) {
        if (jsonResult == null || jsonResult.trim().isEmpty()) {
            JOptionPane.showMessageDialog(this, "Suara tidak terdengar jernih atau Wit.ai gagal merespon.", "Proses Gagal", JOptionPane.WARNING_MESSAGE);
            return;
        }

        String kalimat = "";
        int textIdx = jsonResult.indexOf("\"text\"");
        if (textIdx != -1) {
            int quoteStart = jsonResult.indexOf("\"", jsonResult.indexOf(":", textIdx));
            int quoteEnd = jsonResult.indexOf("\"", quoteStart + 1);
            if (quoteStart != -1 && quoteEnd != -1) {
                kalimat = jsonResult.substring(quoteStart + 1, quoteEnd);
            }
        }

        if (kalimat.isEmpty()) {
            JOptionPane.showMessageDialog(this, "Gagal mengenali teks ucapan.", "Proses Gagal", JOptionPane.WARNING_MESSAGE);
            return;
        }

        String kalimatLower = kalimat.toLowerCase();
        
        if (kalimatLower.contains("pemasukan") || kalimatLower.contains("masuk")) {
            cbJenis.setSelectedItem("Pemasukan");
        } else if (kalimatLower.contains("pengeluaran") || kalimatLower.contains("keluar") || kalimatLower.contains("beli")) {
            cbJenis.setSelectedItem("Pengeluaran");
        }

        String angkaMurni = "";
        int valueIdx = jsonResult.indexOf("\"value\":");
        if (valueIdx != -1) {
            int startAngka = valueIdx + 8; 
            int endAngka = jsonResult.length();
            for (int i = startAngka; i < jsonResult.length(); i++) {
                char c = jsonResult.charAt(i);
                if (c == ',' || c == '}' || c == ']') {
                    endAngka = i;
                    break;
                }
            }
            angkaMurni = jsonResult.substring(startAngka, endAngka).trim();
        }

        if (!angkaMurni.isEmpty()) {
            txtJumlah.setText(angkaMurni);
        } else {
            txtJumlah.setText(""); 
        }

        String keterangan = kalimat;
        if (kalimatLower.contains("untuk ")) {
            keterangan = kalimat.substring(kalimatLower.indexOf("untuk ") + 6).trim();
        } else if (kalimatLower.contains("beli ")) {
            keterangan = kalimat.substring(kalimatLower.indexOf("beli ") + 5).trim();
        }
        txtKeterangan.setText(keterangan);
        
        JOptionPane.showMessageDialog(this, "Wit.ai Berhasil Memproses!\nTeks: \"" + kalimat + "\"\nNominal: Rp" + (angkaMurni.isEmpty() ? "0" : angkaMurni), "Voice Match Sukses", JOptionPane.INFORMATION_MESSAGE);
    }

    // ================= LOGIKA BARU: EKSPOR KE EXCEL =================
    private void eksporKeExcel() {
        if (modelTabel.getRowCount() == 0) {
            JOptionPane.showMessageDialog(this, "Tidak ada data di tabel untuk diekspor!", "Ekspor Gagal", JOptionPane.WARNING_MESSAGE);
            return;
        }

        JFileChooser fileChooser = new JFileChooser();
        fileChooser.setDialogTitle("Simpan Laporan Monetra");
        fileChooser.setSelectedFile(new File("Laporan_Keuangan_Monetra.xls"));

        int pilihanUser = fileChooser.showSaveDialog(this);
        if (pilihanUser == JFileChooser.APPROVE_OPTION) {
            File fileYangDipilih = fileChooser.getSelectedFile();
            String pathFile = fileYangDipilih.getAbsolutePath();

            // Memastikan agar nama file selalu berakhiran .xls
            if (!pathFile.toLowerCase().endsWith(".xls")) {
                fileYangDipilih = new File(pathFile + ".xls");
            }

            try (BufferedWriter bw = new BufferedWriter(new FileWriter(fileYangDipilih))) {
                // 1. Tulis Header Kolom Excel (Kita batasi sampai indeks ke-4 agar kolom ID_Asli tersembunyi tidak ikut diekspor)
                for (int i = 0; i < modelTabel.getColumnCount() - 1; i++) {
                    bw.write(modelTabel.getColumnName(i) + "\t");
                }
                bw.newLine();

                // 2. Tulis Isi Data Baris Tabel
                for (int i = 0; i < modelTabel.getRowCount(); i++) {
                    for (int j = 0; j < modelTabel.getColumnCount() - 1; j++) {
                        Object dataSel = modelTabel.getValueAt(i, j);
                        bw.write((dataSel != null ? dataSel.toString() : "") + "\t");
                    }
                    bw.newLine();
                }

                JOptionPane.showMessageDialog(this, "Data transaksi berhasil diekspor ke Excel!", "Ekspor Sukses", JOptionPane.INFORMATION_MESSAGE);

            } catch (IOException ex) {
                JOptionPane.showMessageDialog(this, "Terjadi kesalahan saat menulis file:\n" + ex.getMessage(), "Error File IO", JOptionPane.ERROR_MESSAGE);
            }
        }
    }

    // ================= LOGIKA OPERASI DATABASE & TABEL =================

    private void tampilkanDataTabel() {
        modelTabel.setRowCount(0);
        int bulanTerpilih = cbFilterBulan.getSelectedIndex(); 
        
        try {
            Connection conn = koneksi.getKoneksi();
            String sql;
            PreparedStatement ps;
            
            if (bulanTerpilih == 0) {
                sql = "SELECT * FROM transaksi ORDER BY id ASC";
                ps = conn.prepareStatement(sql);
            } else {
                sql = "SELECT * FROM transaksi WHERE MONTH(tanggal) = ? ORDER BY id ASC";
                ps = conn.prepareStatement(sql);
                ps.setInt(1, bulanTerpilih);
            }
            
            ResultSet rs = ps.executeQuery();

            int noUrut = 1; 
            while (rs.next()) {
                Object[] row = {
                    noUrut, 
                    rs.getString("tanggal"),
                    rs.getString("jenis"),
                    rs.getDouble("jumlah"),
                    rs.getString("keterangan"),
                    rs.getInt("id") 
                };
                modelTabel.addRow(row);
                noUrut++; 
            }
            
            hitungSisaSaldo();

        } catch (SQLException ex) {
            JOptionPane.showMessageDialog(this, "Gagal memuat data tabel: " + ex.getMessage(), "Database Error", JOptionPane.ERROR_MESSAGE);
        }
    }

    private void simpanData() {
        String jenis = cbJenis.getSelectedItem().toString();
        String jumlahStr = txtJumlah.getText().trim(); 
        String keterangan = txtKeterangan.getText().trim();
        String tanggalHariIni = new SimpleDateFormat("yyyy-MM-dd").format(new Date());

        if (jumlahStr.isEmpty() || keterangan.isEmpty()) {
            JOptionPane.showMessageDialog(this, "Semua kolom input (Jumlah & Keterangan) wajib diisi!", "Peringatan Input", JOptionPane.WARNING_MESSAGE);
            return;
        }

        if (jumlahStr.contains(".") || jumlahStr.contains(",")) {
            JOptionPane.showMessageDialog(this, "Gagal Simpan! Masukkan nominal angka bulat bersih tanpa karakter tanda titik (.) atau koma (,).\nContoh benar: 50000", "Format Angka Salah", JOptionPane.WARNING_MESSAGE);
            return;
        }

        try {
            double jumlah = Double.parseDouble(jumlahStr);
            
            if (jumlah <= 0) {
                JOptionPane.showMessageDialog(this, "Nominal jumlah harus lebih besar dari 0!", "Peringatan", JOptionPane.WARNING_MESSAGE);
                return;
            }
            
            if (jenis.equals("Pengeluaran")) {
                String saldoSekarangStr = lblSaldo.getText().replace("Sisa Saldo: Rp", "");
                double saldoSekarang = Double.parseDouble(saldoSekarangStr);
                
                if (jumlah > saldoSekarang) {
                    JOptionPane.showMessageDialog(this, "Transaksi ditolak! Saldo Anda tidak mencukupi untuk melakukan pengeluaran ini.", "Saldo Tidak Cukup", JOptionPane.WARNING_MESSAGE);
                    return; 
                }
            }
            
            Connection conn = koneksi.getKoneksi();
            String sql = "INSERT INTO transaksi (tanggal, jenis, jumlah, keterangan) VALUES (?, ?, ?, ?)";
            PreparedStatement ps = conn.prepareStatement(sql);
            ps.setString(1, tanggalHariIni);
            ps.setString(2, jenis);
            ps.setDouble(3, jumlah);
            ps.setString(4, keterangan);
            
            ps.executeUpdate();
            
            JOptionPane.showMessageDialog(this, "Data berhasil disimpan ke database!", "Sukses", JOptionPane.INFORMATION_MESSAGE);
            
            txtJumlah.setText("");
            txtKeterangan.setText("");
            tampilkanDataTabel();
            
        } catch (NumberFormatException ex) {
            JOptionPane.showMessageDialog(this, "Input Jumlah Gagal! Pastikan hanya mengetik karakter angka murni (tanpa huruf/simbol).", "Error Format Input", JOptionPane.ERROR_MESSAGE);
        } catch (SQLException ex) {
            JOptionPane.showMessageDialog(this, "Gagal simpan ke database: " + ex.getMessage(), "Database Error", JOptionPane.ERROR_MESSAGE);
        }
    }

    private void ubahData() {
        int barisTerpilih = tabelData.getSelectedRow();

        if (barisTerpilih == -1) {
            JOptionPane.showMessageDialog(this, "Silakan pilih baris data di tabel yang ingin diubah terlebih dahulu!", "Peringatan", JOptionPane.WARNING_MESSAGE);
            return;
        }

        int barisModel = tabelData.convertRowIndexToModel(barisTerpilih);
        int idData = Integer.parseInt(modelTabel.getValueAt(barisModel, 5).toString());
        
        String jenisBaru = cbJenis.getSelectedItem().toString();
        String jumlahStr = txtJumlah.getText().trim();
        String keteranganBaru = txtKeterangan.getText().trim();

        if (jumlahStr.isEmpty() || keteranganBaru.isEmpty()) {
            JOptionPane.showMessageDialog(this, "Seluruh kolom data harus terisi lengkap untuk memperbarui transaksi!", "Peringatan Input", JOptionPane.WARNING_MESSAGE);
            return;
        }

        if (jumlahStr.contains(".") || jumlahStr.contains(",")) {
            JOptionPane.showMessageDialog(this, "Gagal Update! Harap tidak memasukkan pemisah titik (.) atau koma (,) secara manual.\nContoh benar: 150000", "Format Angka Salah", JOptionPane.WARNING_MESSAGE);
            return;
        }

        try {
            double jumlahBaru = Double.parseDouble(jumlahStr);
            
            if (jumlahBaru <= 0) {
                JOptionPane.showMessageDialog(this, "Nominal jumlah harus lebih besar dari 0!", "Peringatan", JOptionPane.WARNING_MESSAGE);
                return;
            }

            if (jenisBaru.equals("Pengeluaran")) {
                String saldoSekarangStr = lblSaldo.getText().replace("Sisa Saldo: Rp", "");
                double saldoSekarang = Double.parseDouble(saldoSekarangStr);
                
                double jumlahLama = Double.parseDouble(modelTabel.getValueAt(barisModel, 3).toString());
                String jenisLama = modelTabel.getValueAt(barisModel, 2).toString();
                
                double simulasiSaldo = saldoSekarang;
                if (jenisLama.equals("Pengeluaran")) {
                    simulasiSaldo = saldoSekarang + jumlahLama - jumlahBaru;
                } else {
                    simulasiSaldo = saldoSekarang - jumlahLama - jumlahBaru;
                }
                
                if (simulasiSaldo < 0) {
                    JOptionPane.showMessageDialog(this, "Perubahan ditolak! Saldo Anda akan menjadi minus jika transaksi ini diubah.", "Saldo Tidak Cukup", JOptionPane.WARNING_MESSAGE);
                    return;
                }
            }

            Connection conn = koneksi.getKoneksi();
            String sql = "UPDATE transaksi SET jenis = ?, jumlah = ?, keterangan = ? WHERE id = ?";
            PreparedStatement ps = conn.prepareStatement(sql);
            ps.setString(1, jenisBaru);
            ps.setDouble(2, jumlahBaru);
            ps.setString(3, keteranganBaru);
            ps.setInt(4, idData);
            
            ps.executeUpdate();
            
            JOptionPane.showMessageDialog(this, "Data transaksi berhasil diperbarui!", "Sukses", JOptionPane.INFORMATION_MESSAGE);
            
            txtJumlah.setText("");
            txtKeterangan.setText("");
            tampilkanDataTabel();
            
        } catch (NumberFormatException ex) {
            JOptionPane.showMessageDialog(this, "Input Jumlah Gagal! Pastikan hanya mengetik karakter angka murni (tanpa huruf/simbol).", "Error Format Input", JOptionPane.ERROR_MESSAGE);
        } catch (SQLException ex) {
            JOptionPane.showMessageDialog(this, "Gagal memperbarui data: " + ex.getMessage(), "Database Error", JOptionPane.ERROR_MESSAGE);
        }
    }

    private void hapusData() {
        int barisTerpilih = tabelData.getSelectedRow();

        if (barisTerpilih == -1) {
            JOptionPane.showMessageDialog(this, "Silakan pilih baris data di tabel terlebih dahulu!", "Peringatan", JOptionPane.WARNING_MESSAGE);
            return;
        }

        int barisModel = tabelData.convertRowIndexToModel(barisTerpilih);
        int idData = Integer.parseInt(modelTabel.getValueAt(barisModel, 5).toString());
        
        int konfirmasi = JOptionPane.showConfirmDialog(this, "Apakah Anda yakin ingin menghapus transaksi ini?", "Konfirmasi Hapus", JOptionPane.YES_NO_OPTION);
        
        if (konfirmasi == JOptionPane.YES_OPTION) {
            try {
                Connection conn = koneksi.getKoneksi();
                String sql = "DELETE FROM transaksi WHERE id = ?";
                PreparedStatement ps = conn.prepareStatement(sql);
                ps.setInt(1, idData);
                
                ps.executeUpdate();
                JOptionPane.showMessageDialog(this, "Data berhasil dihapus!", "Sukses", JOptionPane.INFORMATION_MESSAGE);
                
                tampilkanDataTabel();
                
            } catch (SQLException ex) {
                JOptionPane.showMessageDialog(this, "Gagal menghapus data: " + ex.getMessage(), "Database Error", JOptionPane.ERROR_MESSAGE);
            }
        }
    }

    private void hitungSisaSaldo() {
        double totalPemasukan = 0;
        double totalPengeluaran = 0;

        for (int i = 0; i < modelTabel.getRowCount(); i++) {
            String jenis = modelTabel.getValueAt(i, 2).toString();
            double jumlah = Double.parseDouble(modelTabel.getValueAt(i, 3).toString());

            if (jenis.equals("Pemasukan")) {
                totalPemasukan += jumlah;
            } else if (jenis.equals("Pengeluaran")) {
                totalPengeluaran += jumlah;
            }
        }

        double sisaSaldo = totalPemasukan - totalPengeluaran;
        lblSaldo.setText("Sisa Saldo: Rp" + sisaSaldo);
    }
}