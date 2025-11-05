/*//GEN-FIRST:event_campoModalidadActionPerformed
 * Click nbfs://nbhost/SystemFileSystem/Templates/Licenses/license-default.txt to change this license//GEN-LAST:event_campoModalidadActionPerformed
 * Click nbfs://nbhost/SystemFileSystem/Templates/GUIForms/JFrame.java to edit this template
 */
package com.mycompany.appdeporte;

import javax.swing.*;
import java.awt.*;
import java.util.*;
import java.net.*;
import java.io.*;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.util.IOUtils;
import org.apache.poi.xddf.usermodel.*;
import org.apache.poi.xddf.usermodel.chart.*;
import java.lang.reflect.Field;

import org.jfree.chart.ChartFactory;
import org.jfree.chart.ChartUtils;
import org.jfree.chart.JFreeChart;
import org.jfree.data.category.DefaultCategoryDataset;

import com.itextpdf.kernel.pdf.PdfDocument;
import com.itextpdf.kernel.pdf.PdfWriter;
import com.itextpdf.layout.Document;
import com.itextpdf.layout.element.Table;
import com.itextpdf.layout.element.Paragraph;
import com.itextpdf.layout.element.Image;
import com.itextpdf.io.image.ImageDataFactory;
import java.nio.file.Files;
import java.nio.file.Paths;
/**
 *
 * @author Alejandro
 */
public class AppDeporte extends javax.swing.JFrame {
    
    private static final java.util.logging.Logger logger = java.util.logging.Logger.getLogger(AppDeporte.class.getName());

    /**
     * Creates new form Deporte
     */
    public AppDeporte() {
        initComponents();
        setLocationRelativeTo(null);
        setResizable(false);
        
        try {
            URL url = new URL("https://www.docline.com/wp-content/uploads/2019/10/Captura-de-pantalla-2019-10-07-a-las-14.06.04-1024x935.png");
            ImageIcon icon = new ImageIcon(url);
            java.awt.Image imagen = icon.getImage().getScaledInstance(288, 263, java.awt.Image.SCALE_SMOOTH);
            textoImagen.setIcon(new ImageIcon(imagen));
            textoImagen.setText("");
        } catch (Exception e) {
            textoImagen.setText("No se pudo cargar la imagen desde internet");
        }
    }
    
    private final ArrayList<String> entrenamientos = new ArrayList<>();
    
    private void ActualizarMostrar() {
        if (entrenamientos.isEmpty()) {
            campoMostrar.setText("No hay entrenamientos guardados aún");
        } else {
            StringBuilder sb = new StringBuilder();
            for (String e : entrenamientos) {
                sb.append(e).append("\n");
            }
            campoMostrar.setText(sb.toString());
        }
    }
    
    private static final String EXCEL_FILE = "Ejercicios.xlsx";
    
    private void EscribirDatosExcel(String fecha, String modalidad, String ejercicio, int duracion) {
        if (entrenamientos.isEmpty()) {
            JOptionPane.showMessageDialog(this, "No hay entrenamientos para guardar en Excel");
            return;
        }
        
        try {
            File file = new File(EXCEL_FILE);
            XSSFWorkbook libro;
            XSSFSheet hoja;

            if (file.exists()) {
                try (FileInputStream fis = new FileInputStream(file)) {
                    libro = new XSSFWorkbook(fis);
                }
                hoja = libro.getSheetAt(0);
            } else {
                libro = new XSSFWorkbook();
                hoja = libro.createSheet("Ejercicios");

                String[] headers = {"Fecha", "Modalidad", "Ejercicio", "Duración (min)"};
                Row headerRow = hoja.createRow(0);

                CellStyle headerStyle = libro.createCellStyle();
                org.apache.poi.ss.usermodel.Font headerFont = libro.createFont();
                headerFont.setBold(true);
                headerFont.setColor(IndexedColors.WHITE.getIndex());
                headerStyle.setFont(headerFont);
                headerStyle.setFillForegroundColor(IndexedColors.GREEN.getIndex());
                headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

                for (int i = 0; i < headers.length; i++) {
                    Cell cell = headerRow.createCell(i);
                    cell.setCellValue(headers[i]);
                    cell.setCellStyle(headerStyle);
                    hoja.setColumnWidth(i, 5300);
                }
            }

            int lastRow = hoja.getLastRowNum();
            Row newRow = hoja.createRow(lastRow + 1);

            newRow.createCell(0).setCellValue(fecha);
            newRow.createCell(1).setCellValue(modalidad);
            newRow.createCell(2).setCellValue(ejercicio);
            newRow.createCell(3).setCellValue(duracion);
            
            AgregarImagenExcel(libro, hoja, newRow.getRowNum());
            CrearGraficosExcel(libro, hoja);

            try (FileOutputStream fos = new FileOutputStream(EXCEL_FILE)) {
                libro.write(fos);
            }

            libro.close();

        } catch (IOException e) {
            JOptionPane.showMessageDialog(this, "Error al guardar en Excel: " + e.getMessage());
        }
    }
    
    private void LeerDatosExcel() {
        File file = new File(EXCEL_FILE);
        if (!file.exists()) {
            campoMostrar.setText("No hay entrenamientos guardados aún");
            return;
        }
        
        try (FileInputStream fis = new FileInputStream(file); XSSFWorkbook libro = new XSSFWorkbook(fis)) {
            XSSFSheet hoja = libro.getSheetAt(0);
            StringBuilder sb = new StringBuilder();

            for (int i = 1; i <= hoja.getLastRowNum(); i++) {
                Row row = hoja.getRow(i);
                if (row != null) {
                    String fecha = row.getCell(0).getStringCellValue();
                    String modalidad = row.getCell(1).getStringCellValue();
                    String ejercicio = row.getCell(2).getStringCellValue();
                    int duracion = (int) row.getCell(3).getNumericCellValue();

                    sb.append(String.format("Fecha: %s\nModalidad: %s\nEjercicio: %s\nDuración: %d min\n---------------------------------------------------------\n",
                           fecha, modalidad, ejercicio, duracion));
                }
            }

           campoMostrar.setText(sb.toString());

       } catch (IOException e) {
           JOptionPane.showMessageDialog(this, "Error al leer Excel: " + e.getMessage());
       }
    }
    
    private void AgregarImagenExcel(XSSFWorkbook libro, XSSFSheet hoja, int fila) {
        try {
            InputStream imagenLogo = getClass().getResourceAsStream("/imagenes/logo.png");
            
            byte[] bytes = IOUtils.toByteArray(imagenLogo);
            int insertarImagen = libro.addPicture(bytes, Workbook.PICTURE_TYPE_PNG);
            
            XSSFDrawing drawing = hoja.createDrawingPatriarch();
            XSSFClientAnchor anchor = new XSSFClientAnchor();

            anchor.setCol1(4);
            anchor.setRow1(fila);
            anchor.setCol2(5);
            anchor.setRow2(fila + 1);
            
            XSSFPicture imagen = drawing.createPicture(anchor, insertarImagen);
            imagen.resize(0.5, 1.2);
        } catch (Exception e) {
            System.err.println("No se pudo insertar la imagen: " + e.getMessage());
        }
    }
    
    private void CrearGraficosExcel(XSSFWorkbook libro, XSSFSheet hoja) {
        int lastRow = hoja.getLastRowNum();
        if (lastRow < 1) return;

        XSSFDrawing drawing = hoja.createDrawingPatriarch();
        XSSFClientAnchor anchor = drawing.createAnchor(0, 0, 0, 0, 6, 1, 16, 20);

        XSSFChart chart = drawing.createChart(anchor);
        chart.setTitleText("Duración de Entrenamientos");
        chart.setTitleOverlay(false);

        XDDFChartLegend legend = chart.getOrAddLegend();
        legend.setPosition(LegendPosition.BOTTOM);

        XDDFCategoryAxis bottomAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        bottomAxis.setTitle("Ejercicio");

        XDDFValueAxis leftAxis = chart.createValueAxis(AxisPosition.LEFT);
        leftAxis.setTitle("Duración (min)");
        leftAxis.setCrosses(AxisCrosses.AUTO_ZERO);

        XDDFDataSource<String> categorias = XDDFDataSourcesFactory.fromStringCellRange(
            hoja, new CellRangeAddress(1, lastRow, 2, 2)
        );
        XDDFNumericalDataSource<Double> valores = XDDFDataSourcesFactory.fromNumericCellRange(
                hoja, new CellRangeAddress(1, lastRow, 3, 3)
        );

        if (categorias == null || valores == null || categorias.getPointCount() == 0) {
            System.out.println("No hay suficientes datos para crear el gráfico");
            return;
        }

        XDDFChartData data = chart.createData(ChartTypes.BAR, bottomAxis, leftAxis);
        XDDFChartData.Series series = data.addSeries(categorias, valores);
        series.setTitle("Duración (min)", null);

        chart.plot(data);

        ((XDDFBarChartData) data).setBarDirection(BarDirection.COL);

        System.out.println("Gráfico de barras creado correctamente en Excel");
    }
    
    private void CrearGraficoBarrasJPG() {
        DefaultCategoryDataset dataset = new DefaultCategoryDataset();

        try (FileInputStream fis = new FileInputStream(EXCEL_FILE);
             XSSFWorkbook libro = new XSSFWorkbook(fis)) {
            XSSFSheet hoja = libro.getSheetAt(0);

            for (int i = 1; i <= hoja.getLastRowNum(); i++) {
                Row row = hoja.getRow(i);
                if (row != null) {
                    String ejercicio = row.getCell(2).getStringCellValue();
                    double duracion = row.getCell(3).getNumericCellValue();
                    dataset.addValue(duracion, "Duración", ejercicio);
                }
            }
        } catch (IOException e) {
            e.printStackTrace();
        }

        JFreeChart chart = ChartFactory.createBarChart(
            "Duración de Entrenamientos", "Ejercicio", "Minutos", dataset
        );

        try {
            ChartUtils.saveChartAsJPEG(new File("grafico_barras.jpg"), chart, 800, 600);
        } catch (IOException e) {
            e.printStackTrace();
        }
    }
    
    private void GenerarPDFInforme() {
        String pdfFile = "InformeEntrenamientos.pdf";

        try (FileInputStream fis = new FileInputStream(EXCEL_FILE);
             XSSFWorkbook libro = new XSSFWorkbook(fis);
             PdfWriter writer = new PdfWriter(pdfFile);
             PdfDocument pdf = new PdfDocument(writer);
             Document document = new Document(pdf)) {

            XSSFSheet hoja = libro.getSheetAt(0);

            document.add(new Paragraph("Informe de Entrenamientos").setBold().setFontSize(20));
            document.add(new Paragraph(" "));

            Table tabla = new Table(4);
            tabla.addCell("Fecha");
            tabla.addCell("Modalidad");
            tabla.addCell("Ejercicio");
            tabla.addCell("Duración (min)");

            for (int i = 1; i <= hoja.getLastRowNum(); i++) {
                Row row = hoja.getRow(i);
                tabla.addCell(row.getCell(0).getStringCellValue());
                tabla.addCell(row.getCell(1).getStringCellValue());
                tabla.addCell(row.getCell(2).getStringCellValue());
                tabla.addCell(String.valueOf((int) row.getCell(3).getNumericCellValue()));
            }
            document.add(tabla);
            document.add(new Paragraph(" "));

            if (Files.exists(Paths.get("grafico_barras.jpg"))) {
                Image img = new Image(ImageDataFactory.create("grafico_barras.jpg"));
                img.setAutoScale(true);
                document.add(img);
            }

            document.close();
            JOptionPane.showMessageDialog(this, "PDF generado correctamente");

        } catch (Exception e) {
            e.printStackTrace();
            JOptionPane.showMessageDialog(this, "Error al generar PDF: " + e.getMessage());
        }
    }

    /**
     * This method is called from within the constructor to initialize the form.
     * WARNING: Do NOT modify this code. The content of this method is always
     * regenerated by the Form Editor.
     */
    @SuppressWarnings("unchecked")
    // <editor-fold defaultstate="collapsed" desc="Generated Code">                          
    private void initComponents() {

        jPanel1 = new javax.swing.JPanel();
        textoInicio = new javax.swing.JLabel();
        textoElegir = new javax.swing.JLabel();
        textoLogo = new javax.swing.JLabel();
        textoImagen = new javax.swing.JLabel();
        textoFecha = new javax.swing.JLabel();
        campoFecha = new javax.swing.JTextField();
        textoModalidad = new javax.swing.JLabel();
        campoModalidad = new javax.swing.JComboBox<>();
        textoEjercicio = new javax.swing.JLabel();
        campoEjercicio = new javax.swing.JComboBox<>();
        textoDuracion = new javax.swing.JLabel();
        campoDuracion = new javax.swing.JSpinner();
        jScrollPane1 = new javax.swing.JScrollPane();
        campoMostrar = new javax.swing.JTextArea();
        botonAgregar = new javax.swing.JButton();
        botonMostrar = new javax.swing.JButton();

        setDefaultCloseOperation(javax.swing.WindowConstants.EXIT_ON_CLOSE);

        textoInicio.setFont(new java.awt.Font("Times New Roman", 0, 18)); // NOI18N
        textoInicio.setHorizontalAlignment(javax.swing.SwingConstants.CENTER);
        textoInicio.setText("Bienvenido a la app Fit");

        textoElegir.setFont(new java.awt.Font("Arial", 0, 14)); // NOI18N
        textoElegir.setHorizontalAlignment(javax.swing.SwingConstants.CENTER);
        textoElegir.setText("Elige tu entrenamiento");

        textoLogo.setHorizontalAlignment(javax.swing.SwingConstants.CENTER);
        textoLogo.setIcon(new javax.swing.ImageIcon(getClass().getResource("/imagenes/logo.png"))); // NOI18N

        textoImagen.setHorizontalAlignment(javax.swing.SwingConstants.CENTER);
        textoImagen.setText("*imagen*");

        textoFecha.setText("Fecha (dd/mm/aaaa):");

        textoModalidad.setText("Modalidad:");

        campoModalidad.setModel(new javax.swing.DefaultComboBoxModel<>(new String[] { "Cardio", "Fuerza", "Flexibilidad" }));
        campoModalidad.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                campoModalidadActionPerformed(evt);
            }
        });

        textoEjercicio.setText("Tipo de ejercicio:");

        textoDuracion.setText("Duración (min):");

        campoDuracion.setToolTipText("");
        campoDuracion.setCursor(new java.awt.Cursor(java.awt.Cursor.DEFAULT_CURSOR));
        campoDuracion.setRequestFocusEnabled(false);

        campoMostrar.setColumns(20);
        campoMostrar.setRows(5);
        campoMostrar.setText("Fecha:\nModalidad:\nTipo de ejercicio:\nDuración:");
        jScrollPane1.setViewportView(campoMostrar);

        botonAgregar.setFont(new java.awt.Font("Arial", 0, 12)); // NOI18N
        botonAgregar.setText("Agregar ejercicio");
        botonAgregar.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                botonAgregarActionPerformed(evt);
            }
        });

        botonMostrar.setFont(new java.awt.Font("Arial", 0, 12)); // NOI18N
        botonMostrar.setText("Mostrar");
        botonMostrar.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                botonMostrarActionPerformed(evt);
            }
        });

        javax.swing.GroupLayout jPanel1Layout = new javax.swing.GroupLayout(jPanel1);
        jPanel1.setLayout(jPanel1Layout);
        jPanel1Layout.setHorizontalGroup(
            jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jPanel1Layout.createSequentialGroup()
                .addContainerGap()
                .addGroup(jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addComponent(textoImagen, javax.swing.GroupLayout.Alignment.TRAILING, javax.swing.GroupLayout.PREFERRED_SIZE, 288, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(textoLogo, javax.swing.GroupLayout.PREFERRED_SIZE, 288, javax.swing.GroupLayout.PREFERRED_SIZE))
                .addGap(18, 18, 18)
                .addGroup(jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING, false)
                    .addComponent(textoElegir, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                    .addComponent(textoInicio, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                    .addGroup(jPanel1Layout.createSequentialGroup()
                        .addGroup(jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING, false)
                            .addGroup(jPanel1Layout.createSequentialGroup()
                                .addComponent(botonAgregar, javax.swing.GroupLayout.PREFERRED_SIZE, 137, javax.swing.GroupLayout.PREFERRED_SIZE)
                                .addGap(18, 18, 18)
                                .addComponent(botonMostrar, javax.swing.GroupLayout.DEFAULT_SIZE, 136, Short.MAX_VALUE))
                            .addGroup(jPanel1Layout.createSequentialGroup()
                                .addGroup(jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                                    .addComponent(textoFecha)
                                    .addComponent(textoModalidad)
                                    .addComponent(textoDuracion)
                                    .addComponent(textoEjercicio))
                                .addGap(18, 18, 18)
                                .addGroup(jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.TRAILING, false)
                                    .addComponent(campoModalidad, javax.swing.GroupLayout.Alignment.LEADING, 0, 158, Short.MAX_VALUE)
                                    .addComponent(campoDuracion)
                                    .addComponent(campoFecha, javax.swing.GroupLayout.Alignment.LEADING)
                                    .addComponent(campoEjercicio, javax.swing.GroupLayout.Alignment.LEADING, 0, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)))
                            .addComponent(jScrollPane1))
                        .addGap(15, 15, 15)))
                .addContainerGap(javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE))
        );
        jPanel1Layout.setVerticalGroup(
            jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jPanel1Layout.createSequentialGroup()
                .addGap(20, 20, 20)
                .addComponent(textoInicio)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addGroup(jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.TRAILING)
                    .addGroup(jPanel1Layout.createSequentialGroup()
                        .addComponent(textoElegir)
                        .addGap(18, 18, 18)
                        .addGroup(jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                            .addComponent(textoFecha)
                            .addComponent(campoFecha, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE))
                        .addGap(18, 18, 18)
                        .addGroup(jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                            .addComponent(campoModalidad, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addComponent(textoModalidad))
                        .addGap(18, 18, 18)
                        .addGroup(jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                            .addComponent(campoEjercicio, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addComponent(textoEjercicio))
                        .addGap(18, 18, 18)
                        .addGroup(jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                            .addComponent(campoDuracion, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addComponent(textoDuracion))
                        .addGap(18, 18, 18)
                        .addComponent(jScrollPane1, javax.swing.GroupLayout.PREFERRED_SIZE, 300, javax.swing.GroupLayout.PREFERRED_SIZE))
                    .addGroup(javax.swing.GroupLayout.Alignment.LEADING, jPanel1Layout.createSequentialGroup()
                        .addComponent(textoLogo)
                        .addGap(32, 32, 32)
                        .addComponent(textoImagen, javax.swing.GroupLayout.PREFERRED_SIZE, 263, javax.swing.GroupLayout.PREFERRED_SIZE)))
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.UNRELATED)
                .addGroup(jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.BASELINE)
                    .addComponent(botonMostrar)
                    .addComponent(botonAgregar))
                .addContainerGap(15, Short.MAX_VALUE))
        );

        javax.swing.GroupLayout layout = new javax.swing.GroupLayout(getContentPane());
        getContentPane().setLayout(layout);
        layout.setHorizontalGroup(
            layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addComponent(jPanel1, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
        );
        layout.setVerticalGroup(
            layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addComponent(jPanel1, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
        );

        pack();
    }// </editor-fold>                        

    private void campoModalidadActionPerformed(java.awt.event.ActionEvent evt) {                                               
        campoEjercicio.removeAllItems();

        String seleccion = (String) campoModalidad.getSelectedItem();
        if (seleccion == null) return;

        switch (seleccion) {
            case "Cardio":
                campoEjercicio.addItem("Caminar, correr o trotar");
                campoEjercicio.addItem("Nadar");
                campoEjercicio.addItem("Bailar");
                campoEjercicio.addItem("Ciclismo");
                break;
            case "Fuerza":
                campoEjercicio.addItem("Pesas");
                campoEjercicio.addItem("Calistenia");
                campoEjercicio.addItem("Crossfit");
                campoEjercicio.addItem("Bandas elásticas");
                break;
            case "Flexibilidad":
                campoEjercicio.addItem("Yoga");
                campoEjercicio.addItem("Pilates");
                campoEjercicio.addItem("Tai chi");
                campoEjercicio.addItem("Estiramientos");
                break;
        }
    }                                              

    private void botonAgregarActionPerformed(java.awt.event.ActionEvent evt) {                                             
        String fecha = campoFecha.getText();
        String modalidad = (String) campoModalidad.getSelectedItem();
        String ejercicio = (String) campoEjercicio.getSelectedItem();
        int duracion = (Integer) campoDuracion.getValue();
        
        String registro = String.format("Fecha: %s\nModalidad: %s\nEjercicio: %s\nDuración: %d min\n---------------------------------------------------------",
            fecha, modalidad, ejercicio, duracion);
    
        entrenamientos.add(registro);
        
        EscribirDatosExcel(fecha, modalidad, ejercicio, duracion);

        JOptionPane.showMessageDialog(this, "Entrenamiento guardado correctamente");

        campoFecha.setText("");
        campoDuracion.setValue(1);
    }                                            

    private void botonMostrarActionPerformed(java.awt.event.ActionEvent evt) {                                             
        ActualizarMostrar();
        LeerDatosExcel();
        CrearGraficoBarrasJPG();
        GenerarPDFInforme();
    }                                            

    /**
     * @param args the command line arguments
     */
    public static void main(String args[]) {
        /* Set the Nimbus look and feel */
        //<editor-fold defaultstate="collapsed" desc=" Look and feel setting code (optional) ">
        /* If Nimbus (introduced in Java SE 6) is not available, stay with the default look and feel.
         * For details see http://download.oracle.com/javase/tutorial/uiswing/lookandfeel/plaf.html 
         */
        try {
            for (javax.swing.UIManager.LookAndFeelInfo info : javax.swing.UIManager.getInstalledLookAndFeels()) {
                if ("Nimbus".equals(info.getName())) {
                    javax.swing.UIManager.setLookAndFeel(info.getClassName());
                    break;
                }
            }
        } catch (ReflectiveOperationException | javax.swing.UnsupportedLookAndFeelException ex) {
            logger.log(java.util.logging.Level.SEVERE, null, ex);
        }
        //</editor-fold>

        /* Create and display the form */
        java.awt.EventQueue.invokeLater(() -> new AppDeporte().setVisible(true));
    }

    // Variables declaration - do not modify                     
    private javax.swing.JButton botonAgregar;
    private javax.swing.JButton botonMostrar;
    private javax.swing.JSpinner campoDuracion;
    private javax.swing.JComboBox<String> campoEjercicio;
    private javax.swing.JTextField campoFecha;
    private javax.swing.JComboBox<String> campoModalidad;
    private javax.swing.JTextArea campoMostrar;
    private javax.swing.JPanel jPanel1;
    private javax.swing.JScrollPane jScrollPane1;
    private javax.swing.JLabel textoDuracion;
    private javax.swing.JLabel textoEjercicio;
    private javax.swing.JLabel textoElegir;
    private javax.swing.JLabel textoFecha;
    private javax.swing.JLabel textoImagen;
    private javax.swing.JLabel textoInicio;
    private javax.swing.JLabel textoLogo;
    private javax.swing.JLabel textoModalidad;
    // End of variables declaration                   
}
