package urbanreport.actions;

import com.mendix.core.Core;
import com.mendix.core.CoreException;
import com.mendix.systemwideinterfaces.core.IContext;
import com.mendix.systemwideinterfaces.core.IMendixObject;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Date;
import java.util.List;
import java.util.Locale;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;
import urbanreport.proxies.Dinas;
import urbanreport.proxies.Laporan;
import urbanreport.proxies.Wilayah;

/**
 * Helper ekspor data Laporan UrbanReport ke format:
 * - CSV (.csv) dengan UTF-8 BOM dan pemisah koma RFC-4180 (terbaca rapi di Excel)
 * - Excel OOXML (.xlsx) murni via ZipOutputStream JDK standar (tanpa dependensi eksternal)
 * - Excel SpreadsheetML (.xls) sebagai kompatibilitas ekstensi .xls
 * - PDF 1.4 (.pdf) laporan tabel rekapitulasi A4 Landscape murni tanpa library eksternal
 *
 * Seluruh pembacaan atribut 100% null-safe agar bebas dari NullPointerException.
 */
public final class ReportExportHelper {

    private static final String[] HEADERS = {
        "No. Tiket",
        "Judul",
        "Kategori",
        "Wilayah/Kelurahan",
        "Prioritas",
        "Status",
        "Tanggal Lapor",
        "Petugas/Dinas",
        "Alamat Lokasi"
    };

    private ReportExportHelper() {
    }

    /**
     * Membuat objek System.FileDocument baru, mengisinya dengan hasil ekspor
     * sesuai format ("CSV", "XLSX", "XLS", atau "PDF"), lalu menyimpannya.
     */
    public static IMendixObject createExportFileDocument(IContext context, String format) throws Exception {
        IContext sudoCtx = context.createSudoClone();
        String fmt = format == null ? "CSV" : format.trim().toUpperCase(Locale.ROOT);
        String stamp = new SimpleDateFormat("yyyyMMdd_HHmm", Locale.ROOT).format(new Date());

        String fileName;
        byte[] bytes;
        switch (fmt) {
            case "XLSX":
            case "EXCEL":
                fileName = "Laporan_UrbanReport_" + stamp + ".xlsx";
                bytes = generateXlsxBytes(sudoCtx);
                break;
            case "XLS":
                fileName = "Laporan_UrbanReport_" + stamp + ".xls";
                bytes = generateExcelXmlBytes(sudoCtx);
                break;
            case "PDF":
                fileName = "Laporan_UrbanReport_" + stamp + ".pdf";
                bytes = generatePdfBytes(sudoCtx);
                break;
            case "CSV":
            default:
                fileName = "Laporan_UrbanReport_" + stamp + ".csv";
                bytes = generateCsvBytes(sudoCtx);
                break;
        }

        IMendixObject fileObj = Core.instantiate(sudoCtx, "UrbanReport.BerkasEkspor");
        fileObj.setValue(sudoCtx, "Name", fileName);
        try (ByteArrayInputStream in = new ByteArrayInputStream(bytes)) {
            Core.storeFileDocumentContent(sudoCtx, fileObj, fileName, in);
        }
        Core.commit(sudoCtx, fileObj);
        return fileObj;
    }

    /**
     * Menghasilkan byte CSV (UTF-8 BOM + pemisah koma RFC-4180 + CRLF).
     */
    public static byte[] generateCsvBytes(IContext sudoCtx) throws CoreException {
        List<String[]> rows = loadLaporanRows(sudoCtx);
        StringBuilder sb = new StringBuilder();
        // UTF-8 BOM agar Microsoft Excel membaca aksara dan pemisah UTF-8 dengan normal
        sb.append('\uFEFF');
        appendCsvRow(sb, HEADERS);
        for (String[] row : rows) {
            appendCsvRow(sb, row);
        }
        return sb.toString().getBytes(StandardCharsets.UTF_8);
    }

    /**
     * Menghasilkan file Excel OOXML (.xlsx) valid menggunakan ZipOutputStream JDK bawaan
     * (tanpa Apache POI atau JAR eksternal sehingga 100% bebas error classpath).
     */
    public static byte[] generateXlsxBytes(IContext sudoCtx) throws CoreException, IOException {
        List<String[]> rows = loadLaporanRows(sudoCtx);
        ByteArrayOutputStream baos = new ByteArrayOutputStream();
        try (ZipOutputStream zos = new ZipOutputStream(baos, StandardCharsets.UTF_8)) {
            writeZipEntry(zos, "[Content_Types].xml", buildContentTypesXml());
            writeZipEntry(zos, "_rels/.rels", buildRootRelsXml());
            writeZipEntry(zos, "xl/workbook.xml", buildWorkbookXml());
            writeZipEntry(zos, "xl/_rels/workbook.xml.rels", buildWorkbookRelsXml());
            writeZipEntry(zos, "xl/styles.xml", buildStylesXml());
            writeZipEntry(zos, "xl/worksheets/sheet1.xml", buildSheetXml(rows));
        }
        return baos.toByteArray();
    }

    /**
     * Menghasilkan file Excel SpreadsheetML (.xls) valid tanpa pustaka eksternal.
     */
    public static byte[] generateExcelXmlBytes(IContext sudoCtx) throws CoreException {
        List<String[]> rows = loadLaporanRows(sudoCtx);
        StringBuilder sb = new StringBuilder();
        sb.append("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\r\n");
        sb.append("<?mso-application progid=\"Excel.Sheet\"?>\r\n");
        sb.append("<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\" ")
          .append("xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\">\r\n");
        sb.append("  <Styles>\r\n");
        sb.append("    <Style ss:ID=\"Header\">\r\n");
        sb.append("      <Font ss:Bold=\"1\" ss:Color=\"#FFFFFF\" ss:Size=\"11\"/>\r\n");
        sb.append("      <Interior ss:Color=\"#1D4ED8\" ss:Pattern=\"Solid\"/>\r\n");
        sb.append("    </Style>\r\n");
        sb.append("    <Style ss:ID=\"Cell\">\r\n");
        sb.append("      <Font ss:Size=\"10\" ss:Color=\"#0F172A\"/>\r\n");
        sb.append("    </Style>\r\n");
        sb.append("  </Styles>\r\n");
        sb.append("  <Worksheet ss:Name=\"Laporan UrbanReport\">\r\n");
        sb.append("    <Table>\r\n");
        int[] widths = {85, 210, 115, 150, 85, 100, 125, 145, 220};
        for (int w : widths) {
            sb.append("      <Column ss:Width=\"").append(w).append("\"/>\r\n");
        }
        sb.append("      <Row>\r\n");
        for (String h : HEADERS) {
            sb.append("        <Cell ss:StyleID=\"Header\"><Data ss:Type=\"String\">")
              .append(escapeXml(h))
              .append("</Data></Cell>\r\n");
        }
        sb.append("      </Row>\r\n");
        for (String[] row : rows) {
            sb.append("      <Row>\r\n");
            for (String cell : row) {
                sb.append("        <Cell ss:StyleID=\"Cell\"><Data ss:Type=\"String\">")
                  .append(escapeXml(cell))
                  .append("</Data></Cell>\r\n");
            }
            sb.append("      </Row>\r\n");
        }
        sb.append("    </Table>\r\n");
        sb.append("  </Worksheet>\r\n");
        sb.append("</Workbook>\r\n");
        return sb.toString().getBytes(StandardCharsets.UTF_8);
    }

    /**
     * Menghasilkan dokumen PDF 1.4 valid (A4 Landscape, multi-halaman) dengan
     * banner header biru, tabel 7 kolom utama sejajar, dan nomor halaman.
     */
    public static byte[] generatePdfBytes(IContext sudoCtx) throws CoreException {
        List<String[]> rows = loadLaporanRows(sudoCtx);
        String generatedAt = new SimpleDateFormat("dd MMM yyyy HH:mm", Locale.ROOT).format(new Date());
        return buildTabularPdf(rows, generatedAt);
    }

    private static List<String[]> loadLaporanRows(IContext sudoCtx) throws CoreException {
        List<IMendixObject> rawList = Core.createXPathQuery("//UrbanReport.Laporan")
            .addSort("NomorTiket", true)
            .execute(sudoCtx);

        SimpleDateFormat dateFormat = new SimpleDateFormat("yyyy-MM-dd HH:mm", Locale.ROOT);
        List<String[]> rows = new ArrayList<>(rawList.size());

        for (IMendixObject obj : rawList) {
            Laporan item = Laporan.initialize(sudoCtx, obj);
            Long tiket = item.getNomorTiket(sudoCtx);
            String idStr = tiket == null ? "-" : String.format("#%03d", tiket);
            String judul = safeStr(item.getJudul(sudoCtx));
            String kategori = item.getKategori(sudoCtx) == null ? "-" : item.getKategori(sudoCtx).getCaption();
            String status = item.getStatus(sudoCtx) == null ? "-" : item.getStatus(sudoCtx).getCaption();
            String prioritas = item.getPrioritas(sudoCtx) == null ? "-" : item.getPrioritas(sudoCtx).getCaption();

            String wilayahNama = "-";
            try {
                Wilayah w = item.getLaporan_Wilayah(sudoCtx);
                if (w != null) {
                    String kel = safeStr(w.getNamaKelurahan(sudoCtx));
                    String kec = safeStr(w.getNamaKecamatan(sudoCtx));
                    if (!kel.isEmpty() && !kec.isEmpty()) {
                        wilayahNama = kel + ", " + kec;
                    } else if (!kel.isEmpty()) {
                        wilayahNama = kel;
                    } else if (!kec.isEmpty()) {
                        wilayahNama = kec;
                    }
                }
            } catch (Exception ignored) {
                wilayahNama = "-";
            }

            String dinasNama = "-";
            try {
                Dinas d = item.getLaporan_Dinas(sudoCtx);
                if (d != null && d.getNamaDinas(sudoCtx) != null && !d.getNamaDinas(sudoCtx).isBlank()) {
                    dinasNama = d.getNamaDinas(sudoCtx).trim();
                }
            } catch (Exception ignored) {
                dinasNama = "-";
            }

            String alamat = safeStr(item.getAlamatLokasi(sudoCtx));
            Date tgl = item.getTanggalLapor(sudoCtx);
            String tglStr = tgl == null ? "-" : dateFormat.format(tgl);

            // Urutan sesuai HEADERS:
            // No. Tiket, Judul, Kategori, Wilayah/Kelurahan, Prioritas, Status, Tanggal Lapor, Petugas/Dinas, Alamat Lokasi
            rows.add(new String[] {
                idStr,
                judul.isEmpty() ? "-" : judul,
                kategori,
                wilayahNama,
                prioritas,
                status,
                tglStr,
                dinasNama,
                alamat.isEmpty() ? "-" : alamat
            });
        }
        return rows;
    }

    // =========================================================================
    // Helper CSV
    // =========================================================================

    private static void appendCsvRow(StringBuilder sb, String[] cols) {
        for (int i = 0; i < cols.length; i++) {
            if (i > 0) {
                sb.append(',');
            }
            String v = cols[i] == null ? "" : cols[i];
            sb.append('"').append(v.replace("\"", "\"\"")).append('"');
        }
        sb.append("\r\n");
    }

    // =========================================================================
    // Helper OOXML (.xlsx) Murni
    // =========================================================================

    private static void writeZipEntry(ZipOutputStream zos, String name, String content) throws IOException {
        ZipEntry entry = new ZipEntry(name);
        zos.putNextEntry(entry);
        zos.write(content.getBytes(StandardCharsets.UTF_8));
        zos.closeEntry();
    }

    private static String buildContentTypesXml() {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\n"
            + "  <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\n"
            + "  <Default Extension=\"xml\" ContentType=\"application/xml\"/>\n"
            + "  <Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>\n"
            + "  <Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>\n"
            + "  <Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>\n"
            + "</Types>\n";
    }

    private static String buildRootRelsXml() {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n"
            + "  <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>\n"
            + "</Relationships>\n";
    }

    private static String buildWorkbookXml() {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
            + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n"
            + "  <sheets>\n"
            + "    <sheet name=\"Laporan UrbanReport\" sheetId=\"1\" r:id=\"rId1\"/>\n"
            + "  </sheets>\n"
            + "</workbook>\n";
    }

    private static String buildWorkbookRelsXml() {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n"
            + "  <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>\n"
            + "  <Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>\n"
            + "</Relationships>\n";
    }

    private static String buildStylesXml() {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            + "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n"
            + "  <fonts count=\"2\">\n"
            + "    <font><sz val=\"10\"/><color rgb=\"FF0F172A\"/><name val=\"Calibri\"/></font>\n"
            + "    <font><b/><sz val=\"11\"/><color rgb=\"FFFFFFFF\"/><name val=\"Calibri\"/></font>\n"
            + "  </fonts>\n"
            + "  <fills count=\"4\">\n"
            + "    <fill><patternFill patternType=\"none\"/></fill>\n"
            + "    <fill><patternFill patternType=\"gray125\"/></fill>\n"
            + "    <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF1D4ED8\"/><bgColor indexed=\"64\"/></patternFill></fill>\n"
            + "    <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFF8FAFC\"/><bgColor indexed=\"64\"/></patternFill></fill>\n"
            + "  </fills>\n"
            + "  <borders count=\"2\">\n"
            + "    <border><left/><right/><top/><bottom/><diagonal/></border>\n"
            + "    <border>\n"
            + "      <left style=\"thin\"><color rgb=\"FFE2E8F0\"/></left>\n"
            + "      <right style=\"thin\"><color rgb=\"FFE2E8F0\"/></right>\n"
            + "      <top style=\"thin\"><color rgb=\"FFE2E8F0\"/></top>\n"
            + "      <bottom style=\"thin\"><color rgb=\"FFE2E8F0\"/></bottom>\n"
            + "      <diagonal/>\n"
            + "    </border>\n"
            + "  </borders>\n"
            + "  <cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>\n"
            + "  <cellXfs count=\"3\">\n"
            + "    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment vertical=\"center\" wrapText=\"1\"/></xf>\n"
            + "    <xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment vertical=\"center\"/></xf>\n"
            + "    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"3\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment vertical=\"center\" wrapText=\"1\"/></xf>\n"
            + "  </cellXfs>\n"
            + "</styleSheet>\n";
    }

    private static String buildSheetXml(List<String[]> rows) {
        double[] colWidths = {13, 34, 18, 24, 13, 16, 20, 22, 36};
        StringBuilder sb = new StringBuilder();
        sb.append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
        sb.append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
        sb.append("  <cols>\n");
        for (int i = 0; i < colWidths.length; i++) {
            sb.append("    <col min=\"").append(i + 1).append("\" max=\"").append(i + 1)
              .append("\" width=\"").append(colWidths[i]).append("\" customWidth=\"1\"/>\n");
        }
        sb.append("  </cols>\n");
        sb.append("  <sheetData>\n");

        // Header row (style 1)
        sb.append("    <row r=\"1\" ht=\"24\" customHeight=\"1\">\n");
        for (int c = 0; c < HEADERS.length; c++) {
            sb.append("      <c r=\"").append(colLetter(c)).append("1\" t=\"inlineStr\" s=\"1\"><is><t>")
              .append(escapeXml(HEADERS[c]))
              .append("</t></is></c>\n");
        }
        sb.append("    </row>\n");

        // Data rows (style 0 / style 2 alternating zebra)
        for (int r = 0; r < rows.size(); r++) {
            int rowNum = r + 2;
            int styleIdx = (r % 2 == 1) ? 2 : 0;
            sb.append("    <row r=\"").append(rowNum).append("\" ht=\"20\" customHeight=\"1\">\n");
            String[] row = rows.get(r);
            for (int c = 0; c < row.length; c++) {
                sb.append("      <c r=\"").append(colLetter(c)).append(rowNum)
                  .append("\" t=\"inlineStr\" s=\"").append(styleIdx).append("\"><is><t>")
                  .append(escapeXml(row[c]))
                  .append("</t></is></c>\n");
            }
            sb.append("    </row>\n");
        }
        sb.append("  </sheetData>\n");
        sb.append("  <autoFilter ref=\"A1:").append(colLetter(HEADERS.length - 1))
          .append(rows.size() + 1).append("\"/>\n");
        sb.append("</worksheet>\n");
        return sb.toString();
    }

    private static String colLetter(int index) {
        StringBuilder col = new StringBuilder();
        int n = index;
        while (n >= 0) {
            col.insert(0, (char) ('A' + (n % 26)));
            n = (n / 26) - 1;
        }
        return col.toString();
    }

    // =========================================================================
    // Helper PDF 1.4 Native (A4 Landscape, Tabel 7 Kolom Utama + Header Visual)
    // =========================================================================

    private static byte[] buildTabularPdf(List<String[]> rows, String generatedAt) {
        int rowsPerPage = 24;
        int totalPages = Math.max(1, (int) Math.ceil(rows.size() / (double) rowsPerPage));

        List<String> objects = new ArrayList<>();
        // Obj 1: Catalog
        objects.add("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");

        // Obj 2: Pages
        int firstPageObj = 5;
        StringBuilder kids = new StringBuilder();
        for (int p = 0; p < totalPages; p++) {
            kids.append(firstPageObj + p * 2).append(" 0 R ");
        }
        objects.add("2 0 obj\n<< /Type /Pages /Kids [ " + kids + "] /Count " + totalPages + " >>\nendobj\n");

        // Obj 3: Helvetica-Bold, Obj 4: Helvetica
        objects.add("3 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>\nendobj\n");
        objects.add("4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n");

        // Kolom A4 Landscape (lebar 842pt, margin kiri/kanan 30pt -> konten 782pt)
        String[] pdfHeaders = {
            "No. Tiket", "Judul", "Kategori", "Wilayah/Kelurahan", "Prioritas", "Status", "Tanggal Lapor"
        };
        int[] colX = {36, 98, 304, 412, 558, 626, 712};
        int[] maxChars = {9, 36, 17, 24, 11, 14, 17};

        for (int p = 0; p < totalPages; p++) {
            int pageObjNum = firstPageObj + p * 2;
            int contentObjNum = pageObjNum + 1;

            StringBuilder s = new StringBuilder();

            // Header banner biru (#1D4ED8 -> RGB 0.114 0.306 0.847)
            s.append("0.114 0.306 0.847 rg\n30 525 782 44 re f\n");
            s.append("1 1 1 rg\nBT\n/F1 14 Tf\n42 549 Td\n")
             .append("(").append(escapePdfText("URBAN REPORT - REKAPITULASI DATA LAPORAN WARGA")).append(") Tj\nET\n");
            s.append("0.86 0.91 0.99 rg\nBT\n/F2 9 Tf\n42 533 Td\n")
             .append("(").append(escapePdfText("Dicetak: " + generatedAt + "  |  Total Laporan: " + rows.size() + "  |  Mendukung SDG 11")).append(") Tj\nET\n");

            // Header tabel latar biru muda (#EFF6FF) + garis bawah
            int headerY = 496;
            s.append("0.937 0.965 1.000 rg\n30 ").append(headerY).append(" 782 22 re f\n");
            s.append("0.796 0.835 0.882 RG\n0.7 w\n30 ").append(headerY).append(" m 812 ").append(headerY).append(" l S\n");
            s.append("0.059 0.090 0.165 rg\n");
            for (int c = 0; c < pdfHeaders.length; c++) {
                s.append("BT\n/F1 9 Tf\n").append(colX[c]).append(" ").append(headerY + 7).append(" Td\n")
                 .append("(").append(escapePdfText(pdfHeaders[c])).append(") Tj\nET\n");
            }

            // Isi baris data
            int start = p * rowsPerPage;
            int end = Math.min(start + rowsPerPage, rows.size());
            int y = headerY - 18;

            if (rows.isEmpty()) {
                s.append("0.392 0.455 0.545 rg\nBT\n/F2 10 Tf\n42 ").append(y).append(" Td\n")
                 .append("(Belum ada data laporan yang tersimpan.) Tj\nET\n");
            } else {
                for (int i = start; i < end; i++) {
                    String[] r = rows.get(i);
                    if ((i - start) % 2 == 1) {
                        s.append("0.973 0.980 0.988 rg\n30 ").append(y - 4).append(" 782 18 re f\n");
                    }
                    s.append("0.059 0.090 0.165 rg\n");
                    for (int c = 0; c < pdfHeaders.length; c++) {
                        String fontRef = (c == 0 || c == 1) ? "/F1" : "/F2";
                        String val = truncate(r[c], maxChars[c]);
                        s.append("BT\n").append(fontRef).append(" 8.5 Tf\n")
                         .append(colX[c]).append(" ").append(y).append(" Td\n")
                         .append("(").append(escapePdfText(val)).append(") Tj\nET\n");
                    }
                    // Garis tipis pemisah baris (#E2E8F0)
                    s.append("0.886 0.910 0.941 RG\n0.5 w\n30 ").append(y - 4).append(" m 812 ").append(y - 4).append(" l S\n");
                    y -= 18;
                }
            }

            // Footer nomor halaman
            s.append("0.392 0.455 0.545 rg\nBT\n/F2 8.5 Tf\n36 22 Td\n")
             .append("(").append(escapePdfText("UrbanReport - Portal Pengaduan Masyarakat")).append(") Tj\nET\n");
            s.append("BT\n/F2 8.5 Tf\n735 22 Td\n")
             .append("(").append(escapePdfText("Halaman " + (p + 1) + " dari " + totalPages)).append(") Tj\nET\n");

            byte[] streamBytes = s.toString().getBytes(StandardCharsets.ISO_8859_1);
            objects.add(pageObjNum + " 0 obj\n"
                + "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 842 595] "
                + "/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents " + contentObjNum + " 0 R >>\n"
                + "endobj\n");
            objects.add(contentObjNum + " 0 obj\n"
                + "<< /Length " + streamBytes.length + " >>\nstream\n"
                + s
                + "endstream\nendobj\n");
        }

        ByteArrayOutputStream baos = new ByteArrayOutputStream();
        try {
            baos.write("%PDF-1.4\n".getBytes(StandardCharsets.ISO_8859_1));
            List<Integer> offsets = new ArrayList<>();
            for (String obj : objects) {
                offsets.add(baos.size());
                baos.write(obj.getBytes(StandardCharsets.ISO_8859_1));
            }
            int xrefOffset = baos.size();
            StringBuilder xref = new StringBuilder();
            xref.append("xref\n0 ").append(objects.size() + 1).append("\n");
            xref.append("0000000000 65535 f \n");
            for (int off : offsets) {
                xref.append(String.format(Locale.ROOT, "%010d 00000 n \n", off));
            }
            xref.append("trailer\n<< /Size ").append(objects.size() + 1)
                .append(" /Root 1 0 R >>\nstartxref\n")
                .append(xrefOffset).append("\n%%EOF\n");
            baos.write(xref.toString().getBytes(StandardCharsets.ISO_8859_1));
        } catch (Exception ignored) {
        }
        return baos.toByteArray();
    }

    // =========================================================================
    // Helper Sanitasi String
    // =========================================================================

    private static String safeStr(String s) {
        return s == null ? "" : s.replace("\r", " ").replace("\n", " ").trim();
    }

    private static String escapeXml(String s) {
        if (s == null) return "";
        StringBuilder out = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            // Buang karakter kontrol XML tidak valid
            if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') {
                continue;
            }
            switch (c) {
                case '&': out.append("&amp;"); break;
                case '<': out.append("&lt;"); break;
                case '>': out.append("&gt;"); break;
                case '"': out.append("&quot;"); break;
                case '\'': out.append("&apos;"); break;
                default: out.append(c); break;
            }
        }
        return out.toString();
    }

    private static String truncate(String s, int max) {
        if (s == null) return "";
        String clean = toAscii(s);
        if (clean.length() <= max) return clean;
        return max > 3 ? clean.substring(0, max - 3) + "..." : clean.substring(0, max);
    }

    private static String toAscii(String s) {
        StringBuilder out = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            out.append(c >= 32 && c <= 126 ? c : ' ');
        }
        return out.toString();
    }

    private static String escapePdfText(String s) {
        return toAscii(s).replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)");
    }
}
