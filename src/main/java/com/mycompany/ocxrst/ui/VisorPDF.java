package com.mycompany.ocxrst.ui;

import java.awt.BorderLayout;
import java.awt.Dimension;
import java.awt.Window;
import java.io.File;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.StandardCopyOption;
import javax.swing.JFileChooser;
import javax.swing.JDialog;
import javax.swing.JButton;
import javax.swing.JToolBar;
import javax.swing.JOptionPane;
import javax.swing.JPanel;
import javax.swing.filechooser.FileNameExtensionFilter;
import org.icepdf.ri.common.SwingController;
import org.icepdf.ri.common.SwingViewBuilder;

/**
 * Visor PDF integrado basado en ICEpdf. Conserva el texto y los vectores
 * del documento sin convertir cada página en una imagen de baja resolución.
 */
public final class VisorPDF extends JDialog {

    private final File archivo;
    private final SwingController controller;

    private VisorPDF(Window propietario, File archivo) throws IOException {
        super(propietario, "Visor PDF - " + archivo.getName(),
                ModalityType.MODELESS);
        this.archivo = archivo;
        controller = new SwingController();
        controller.setIsEmbeddedComponent(true);

        SwingViewBuilder builder = new SwingViewBuilder(controller);
        builder.buildViewerPanel();
        JToolBar barra = new JToolBar();
        barra.setFloatable(false);
        JButton disminuir = builder.buildZoomOutButton();
        JButton aumentar = builder.buildZoomInButton();
        JButton imprimir = builder.buildPrintButton();
        for (java.awt.event.ActionListener listener : imprimir.getActionListeners()) {
            imprimir.removeActionListener(listener);
        }
        imprimir.addActionListener(e -> guardarComo());
        imprimir.setText("Guardar PDF");
        disminuir.setToolTipText("Disminuir tamaño");
        aumentar.setToolTipText("Aumentar tamaño");
        imprimir.setToolTipText("Guardar una copia del PDF");
        barra.add(disminuir);
        barra.add(aumentar);
        barra.addSeparator();
        barra.add(imprimir);
        setLayout(new BorderLayout());
        add(barra, BorderLayout.NORTH);
        add(controller.getDocumentViewController().getViewContainer(),
                BorderLayout.CENTER);
        setDefaultCloseOperation(DISPOSE_ON_CLOSE);
        setMinimumSize(new Dimension(800, 600));
        setSize(new Dimension(1050, 800));
        setLocationRelativeTo(propietario);
        try {
            controller.openDocument(archivo.getAbsolutePath());
        } catch (RuntimeException ex) {
            controller.dispose();
            throw new IOException("No se pudo cargar el PDF en el visor.", ex);
        }
    }

    public static void mostrar(Window propietario, File archivo) throws IOException {
        if (archivo == null || !archivo.isFile()) {
            throw new IOException("No se encontró el archivo PDF.");
        }
        try {
            VisorPDF visor = new VisorPDF(propietario, archivo);
            visor.setVisible(true);
        } catch (RuntimeException ex) {
            JOptionPane.showMessageDialog(propietario,
                    "No se pudo iniciar el visor PDF:\n" + ex.getMessage(),
                    "Visor PDF", JOptionPane.ERROR_MESSAGE);
            throw new IOException("No se pudo iniciar el visor PDF.", ex);
        }
    }

    @Override
    public void dispose() {
        controller.dispose();
        super.dispose();
    }

    private void guardarComo() {
        JFileChooser selector = new JFileChooser();
        selector.setDialogTitle("Guardar PDF como");
        selector.setFileFilter(new FileNameExtensionFilter("Archivos PDF (*.pdf)", "pdf"));
        selector.setSelectedFile(new File(archivo.getName()));
        if (selector.showSaveDialog(this) != JFileChooser.APPROVE_OPTION) {
            return;
        }

        File destino = selector.getSelectedFile();
        if (!destino.getName().toLowerCase(java.util.Locale.ROOT).endsWith(".pdf")) {
            destino = new File(destino.getParentFile(), destino.getName() + ".pdf");
        }
        if (destino.exists()) {
            int respuesta = JOptionPane.showConfirmDialog(this,
                    "El archivo ya existe. ¿Deseas reemplazarlo?",
                    "Confirmar reemplazo", JOptionPane.YES_NO_OPTION,
                    JOptionPane.WARNING_MESSAGE);
            if (respuesta != JOptionPane.YES_OPTION) {
                return;
            }
        }
        try {
            Files.copy(archivo.toPath(), destino.toPath(),
                    StandardCopyOption.REPLACE_EXISTING);
            JOptionPane.showMessageDialog(this,
                    "PDF guardado en:\n" + destino.getAbsolutePath(),
                    "PDF guardado", JOptionPane.INFORMATION_MESSAGE);
        } catch (IOException ex) {
            JOptionPane.showMessageDialog(this,
                    "No se pudo guardar el PDF:\n" + ex.getMessage(),
                    "Error al guardar", JOptionPane.ERROR_MESSAGE);
        }
    }
}
