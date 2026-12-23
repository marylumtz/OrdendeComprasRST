/*
 * Click nbfs://nbhost/SystemFileSystem/Templates/Licenses/license-default.txt to change this license
 * Click nbfs://nbhost/SystemFileSystem/Templates/GUIForms/JFrame.java to edit this template
 */
package com.mycompany.ocxrst.ui;

import com.mycompany.ocxrst.util.IconoVentanaUtil;
import com.mycompany.ocxrst.util.EstiloAplicacion;
import com.mycompany.ocxrst.config.AppConfig;
import com.mycompany.ocxrst.repository.InventarioRepository;
import com.mycompany.ocxrst.service.InventarioService;
import java.io.File;
import java.io.IOException;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import javax.swing.JOptionPane;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

/**
 *
 * @author Maria Luisa Martinez
 */
public class INVENTARIOS extends javax.swing.JFrame {

    // =====================================================================
    // Estado, repositorios y configuracion del inventario
    // =====================================================================

    private static final java.util.logging.Logger logger = java.util.logging.Logger.getLogger(INVENTARIOS.class.getName());
    private final InventarioRepository inventarioRepository = new InventarioRepository();

    // Caché de productos existentes (código | descripción) para el autocompletado del campo CÓDIGO.
    



    // ===================== Paleta de colores (misma que PROVEEDORES) =====================
    private static final java.awt.Color COLOR_AZUL_OSCURO = new java.awt.Color(28, 82, 132);
    private static final java.awt.Color COLOR_AZUL = new java.awt.Color(31, 112, 184);
    private static final java.awt.Color COLOR_FONDO = EstiloAplicacion.FONDO_PANTALLA;
    private static final java.awt.Color COLOR_BORDE_CAMPO = new java.awt.Color(224, 232, 242);
    private static final java.awt.Color COLOR_BORDE_TABLA = new java.awt.Color(225, 232, 241);
    private static final java.awt.Color COLOR_TEXTO = new java.awt.Color(24, 58, 104);
    private static final java.awt.Color COLOR_TEXTO_SECUNDARIO = new java.awt.Color(93, 119, 153);
    private static final java.awt.Color COLOR_VERDE = new java.awt.Color(0, 130, 60);
    private static final java.awt.Color COLOR_ROJO = new java.awt.Color(190, 0, 0);
    private static final java.awt.Color COLOR_AZUL_CLARO = new java.awt.Color(225, 239, 255);
    private static final java.awt.Color COLOR_AMARILLO_PALIDO = new java.awt.Color(255, 242, 211);
    private static final java.awt.Color COLOR_VERDE_PALIDO = new java.awt.Color(224, 246, 231);
    private static final String FAMILIA_TIPOGRAFICA = "Segoe UI";
    private static final java.awt.Font FUENTE_TITULO = new java.awt.Font(FAMILIA_TIPOGRAFICA,
            java.awt.Font.BOLD, 20);
    private static final java.awt.Font FUENTE_SUBTITULO = new java.awt.Font(FAMILIA_TIPOGRAFICA,
            java.awt.Font.PLAIN, 11);
    private static final java.awt.Font FUENTE_BOTON = new java.awt.Font(FAMILIA_TIPOGRAFICA,
            java.awt.Font.BOLD, 11);
    private static final java.awt.Font FUENTE_ETIQUETA = new java.awt.Font(FAMILIA_TIPOGRAFICA,
            java.awt.Font.BOLD, 10);

    // ===================== Campos de la interfaz =====================
    private javax.swing.JPanel jPanel1;
    private javax.swing.JPanel panelDashboard;
    private javax.swing.table.DefaultTableModel modeloInventarioDashboard;
    private javax.swing.JTable tablaInventarioDashboard;
    private javax.swing.JTextField filtroInventario;
    private javax.swing.JComboBox<String> filtroCategoriaInventario;
    private javax.swing.JComboBox<String> filtroMarcaInventario;
    private javax.swing.JComboBox<String> filtroEstadoInventario;
    private javax.swing.JLabel totalProductosDashboard;
    private javax.swing.JLabel stockBajoDashboard;
    private javax.swing.JLabel sinExistenciaDashboard;
    private javax.swing.JLabel valorInventarioDashboard;
    private boolean actualizandoFiltrosInventario;

    // =====================================================================
    // Construccion y componentes del formulario
    // =====================================================================

    /** Inicializa la pantalla, archivos, eventos y autocompletado. */
    public INVENTARIOS() {
        EstiloAplicacion.aplicarTipografiaGlobal();
        initComponents();
        configurarDisenoVisual();
        IconoVentanaUtil.aplicar(this);
        setSize(1280, 820);
        setResizable(false);
        setLocationRelativeTo(null);
        asegurarArchivoInventarios();
        EstiloAplicacion.aplicarEstiloBotones(jPanel1);
        EstiloAplicacion.aplicarTipografia(jPanel1);
    }

    private void initComponents() {
        setDefaultCloseOperation(javax.swing.WindowConstants.EXIT_ON_CLOSE);
        setTitle("INVENTARIOS");

        jPanel1 = new javax.swing.JPanel();

        getContentPane().setLayout(new java.awt.BorderLayout());
        getContentPane().add(jPanel1, java.awt.BorderLayout.CENTER);


        pack();
    }

    public static void main(String args[]) {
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

        java.awt.EventQueue.invokeLater(() -> new INVENTARIOS().setVisible(true));
    }

    // =====================================================================
    // Diseño visual y eventos del inventario
    // =====================================================================

    // ===================== Diseño visual =====================
    private void configurarDisenoVisual() {
        jPanel1.setLayout(new java.awt.BorderLayout());
        jPanel1.setBackground(COLOR_FONDO);
        jPanel1.setBorder(javax.swing.BorderFactory.createEmptyBorder(18, 24, 18, 24));

        panelDashboard = crearDashboardInventario();
        EstiloAplicacion.aplicarEstiloBotones(panelDashboard);
        EstiloAplicacion.aplicarTipografia(panelDashboard);
        ajustarBotonesDashboard();
        jPanel1.add(panelDashboard, java.awt.BorderLayout.CENTER);
    }//configurarDisenoVisual

    private void ajustarBotonesDashboard() {
        javax.swing.JButton nuevo = buscarBotonDashboard("NUEVO PRODUCTO");
        javax.swing.JButton exportar = buscarBotonDashboard("EXPORTAR");
        javax.swing.JButton actualizar = buscarBotonDashboard("ACTUALIZAR");
        javax.swing.JButton limpiar = buscarBotonDashboard("LIMPIAR FILTROS");
        dimensionarBotonDashboard(nuevo, 175, 40);
        dimensionarBotonDashboard(exportar, 142, 40);
        dimensionarBotonDashboard(actualizar, 142, 40);
        dimensionarBotonDashboard(limpiar, 150, 34);
        dimensionarBotonDashboard(buscarBotonDashboard("SERIES POR PRODUCTO"), 190, 40);
        dimensionarBotonDashboard(buscarBotonDashboard("ENTRADA DE INVENTARIO"), 240, 40);
        dimensionarBotonDashboard(buscarBotonDashboard("SALIDA DE INVENTARIO"), 240, 40);
    }

    private javax.swing.JButton buscarBotonDashboard(String texto) {
        return buscarBotonDashboard(panelDashboard, texto);
    }

    private javax.swing.JButton buscarBotonDashboard(java.awt.Container contenedor, String texto) {
        for (java.awt.Component componente : contenedor.getComponents()) {
            if (componente instanceof javax.swing.JButton boton
                    && boton.getText().replace(" ", "").equals(texto.replace(" ", ""))) {
                return boton;
            }
            if (componente instanceof java.awt.Container hijo) {
                javax.swing.JButton encontrado = buscarBotonDashboard(hijo, texto);
                if (encontrado != null) {
                    return encontrado;
                }
            }
        }
        return null;
    }

    private void dimensionarBotonDashboard(javax.swing.JButton boton, int ancho, int alto) {
        if (boton == null) {
            return;
        }
        java.awt.Dimension dimension = new java.awt.Dimension(ancho, alto);
        boton.setPreferredSize(dimension);
        boton.setMinimumSize(dimension);
        boton.setMaximumSize(dimension);
        boton.setHorizontalAlignment(javax.swing.SwingConstants.CENTER);
        boton.setHorizontalTextPosition(javax.swing.SwingConstants.RIGHT);
        boton.setIconTextGap(7);
    }

    private javax.swing.JPanel crearDashboardInventario() {
        javax.swing.JPanel dashboard = new javax.swing.JPanel(new java.awt.BorderLayout(0, 12));
        dashboard.setOpaque(false);
        javax.swing.JPanel encabezado = new javax.swing.JPanel(new java.awt.BorderLayout(12, 0));
        encabezado.setOpaque(false);
        javax.swing.JLabel titulo = new javax.swing.JLabel("<html><b>Inventario de Productos</b><br>"
                + "<font size='3'>Administración, consulta y seguimiento de existencias.</font></html>");
        titulo.setForeground(COLOR_AZUL_OSCURO);
        titulo.setFont(FUENTE_TITULO);
        encabezado.add(titulo, java.awt.BorderLayout.CENTER);
        javax.swing.JPanel acciones = new javax.swing.JPanel(new java.awt.FlowLayout(java.awt.FlowLayout.RIGHT, 8, 0));
        acciones.setOpaque(false);
        javax.swing.JButton nuevo = new javax.swing.JButton("  NUEVO PRODUCTO", iconoMas(java.awt.Color.WHITE));
        nuevo.setBackground(COLOR_AZUL);
        nuevo.setForeground(java.awt.Color.WHITE);
        nuevo.setFont(FUENTE_BOTON);
        nuevo.addActionListener(e -> abrirAltaProducto());
        javax.swing.JButton exportar = new javax.swing.JButton("  EXPORTAR", iconoGuardar(COLOR_AZUL_OSCURO));
        exportar.setForeground(COLOR_AZUL_OSCURO);
        exportar.setFont(FUENTE_BOTON);
        exportar.setBackground(java.awt.Color.WHITE);
        exportar.addActionListener(e -> exportarInventarioDashboard());
        javax.swing.JButton actualizar = new javax.swing.JButton("  ACTUALIZAR", iconoLimpiar(COLOR_AZUL_OSCURO));
        actualizar.setForeground(COLOR_AZUL_OSCURO);
        actualizar.setFont(FUENTE_BOTON);
        actualizar.setBackground(java.awt.Color.WHITE);
        actualizar.addActionListener(e -> cargarTablaInventarioDashboard());
        javax.swing.JButton series = new javax.swing.JButton("  SERIES POR PRODUCTO",
                iconoOjo(COLOR_AZUL_OSCURO));
        series.setForeground(COLOR_AZUL_OSCURO);
        series.setFont(FUENTE_BOTON);
        series.setBackground(java.awt.Color.WHITE);
        series.setToolTipText("Consultar números de serie registrados");
        series.addActionListener(e -> mostrarSeriesPorProducto());
        acciones.add(nuevo);
        acciones.add(exportar);
        acciones.add(actualizar);
        acciones.add(series);
        encabezado.add(acciones, java.awt.BorderLayout.EAST);
        dashboard.add(encabezado, java.awt.BorderLayout.NORTH);

        javax.swing.JPanel tarjetas = new javax.swing.JPanel(new java.awt.GridLayout(1, 4, 10, 0));
        tarjetas.setOpaque(false);
        totalProductosDashboard = new javax.swing.JLabel("0");
        stockBajoDashboard = new javax.swing.JLabel("0");
        sinExistenciaDashboard = new javax.swing.JLabel("0");
        valorInventarioDashboard = new javax.swing.JLabel("$ 0.00");
        tarjetas.add(crearTarjetaResumenInventario("Total de productos", totalProductosDashboard,
                COLOR_AZUL, COLOR_AZUL_CLARO));
        tarjetas.add(crearTarjetaResumenInventario("Stock bajo", stockBajoDashboard,
                new java.awt.Color(190, 125, 0), COLOR_AMARILLO_PALIDO));
        tarjetas.add(crearTarjetaResumenInventario("Sin existencias", sinExistenciaDashboard,
                new java.awt.Color(190, 45, 55), new java.awt.Color(255, 232, 234)));
        tarjetas.add(crearTarjetaResumenInventario("Valor del inventario", valorInventarioDashboard,
                new java.awt.Color(0, 125, 70), COLOR_VERDE_PALIDO));

        javax.swing.JPanel accionesMovimiento = new javax.swing.JPanel(
                new java.awt.FlowLayout(java.awt.FlowLayout.LEFT, 8, 0));
        accionesMovimiento.setOpaque(false);
        javax.swing.JButton entrada = new javax.swing.JButton("  ENTRADA DE INVENTARIO",
                iconoCamion(COLOR_AZUL));
        entrada.setForeground(COLOR_AZUL_OSCURO);
        entrada.setFont(FUENTE_BOTON);
        entrada.setBackground(java.awt.Color.WHITE);
        entrada.setToolTipText("Consultar entradas de inventario");
        entrada.addActionListener(e -> mostrarFormularioEntradaInventario());
        javax.swing.JButton salida = new javax.swing.JButton("  SALIDA DE INVENTARIO",
                iconoBasura(COLOR_AZUL));
        salida.setForeground(COLOR_AZUL_OSCURO);
        salida.setFont(FUENTE_BOTON);
        salida.setBackground(java.awt.Color.WHITE);
        salida.setToolTipText("Registrar salida de inventario");
        salida.addActionListener(e -> mostrarFormularioSalidaInventario());
        accionesMovimiento.add(entrada);
        accionesMovimiento.add(salida);

        javax.swing.JPanel filtros = new javax.swing.JPanel(new java.awt.GridBagLayout());
        filtros.setOpaque(false);
        filtroInventario = new javax.swing.JTextField();
        filtroInventario.setBackground(java.awt.Color.WHITE);
        filtroInventario.setForeground(COLOR_TEXTO);
        filtroInventario.setFont(FUENTE_SUBTITULO);
        filtroInventario.setToolTipText("Buscar por código, descripción o marca");
        filtroCategoriaInventario = new javax.swing.JComboBox<>(new String[]{"Todas"});
        filtroMarcaInventario = new javax.swing.JComboBox<>(new String[]{"Todas"});
        filtroEstadoInventario = new javax.swing.JComboBox<>(new String[]{"Todos", "Disponible", "Stock bajo", "Agotado"});
        EstiloAplicacion.aplicarEstiloCamposTexto(filtroInventario);
        EstiloAplicacion.aplicarEstiloCamposTexto(filtroCategoriaInventario);
        EstiloAplicacion.aplicarEstiloCamposTexto(filtroMarcaInventario);
        EstiloAplicacion.aplicarEstiloCamposTexto(filtroEstadoInventario);
        agregarFiltroInventario(filtros, "Buscar por código, descripción o marca", filtroInventario, 0, 1.8);
        agregarFiltroInventario(filtros, "Categoría", filtroCategoriaInventario, 1, 0.8);
        agregarFiltroInventario(filtros, "Marca", filtroMarcaInventario, 2, 0.8);
        agregarFiltroInventario(filtros, "Estado de stock", filtroEstadoInventario, 3, 0.9);
        javax.swing.JButton limpiar = new javax.swing.JButton("  LIMPIAR FILTROS", iconoLimpiar(COLOR_AZUL));
        limpiar.addActionListener(e -> {
            filtroInventario.setText("");
            filtroCategoriaInventario.setSelectedIndex(0);
            filtroMarcaInventario.setSelectedIndex(0);
            filtroEstadoInventario.setSelectedIndex(0);
        });
        limpiar.setFont(FUENTE_BOTON);
        limpiar.setBackground(java.awt.Color.WHITE);
        limpiar.setPreferredSize(new java.awt.Dimension(0, 30));
        java.awt.GridBagConstraints limpiarGbc = new java.awt.GridBagConstraints();
        limpiarGbc.gridx = 4; limpiarGbc.gridy = 0; limpiarGbc.weightx = 0.7;
        limpiarGbc.fill = java.awt.GridBagConstraints.HORIZONTAL;
        limpiarGbc.insets = new java.awt.Insets(8, 5, 2, 0);
        filtros.add(limpiar, limpiarGbc);

        javax.swing.JPanel superior = new javax.swing.JPanel();
        superior.setLayout(new javax.swing.BoxLayout(superior, javax.swing.BoxLayout.Y_AXIS));
        superior.setOpaque(false);
        superior.add(encabezado);
        superior.add(javax.swing.Box.createVerticalStrut(10));
        superior.add(tarjetas);
        superior.add(javax.swing.Box.createVerticalStrut(8));
        superior.add(accionesMovimiento);
        superior.add(javax.swing.Box.createVerticalStrut(8));
        superior.add(filtros);
        dashboard.remove(encabezado);
        dashboard.add(superior, java.awt.BorderLayout.NORTH);

        modeloInventarioDashboard = new javax.swing.table.DefaultTableModel(
                new String[]{"CÓDIGO", "DESCRIPCIÓN", "CATEGORÍA", "MARCA",
                    "UNIDAD", "EXISTENCIA", "STOCK MÍN.", "PRECIO UNIT.", "ESTADO", "ACCIONES"}, 0) {
            @Override public boolean isCellEditable(int fila, int columna) { return false; }
        };
            tablaInventarioDashboard = new javax.swing.JTable(modeloInventarioDashboard) {
            @Override
            public String getToolTipText(java.awt.event.MouseEvent evento) {
                int fila = rowAtPoint(evento.getPoint());
                int columna = columnAtPoint(evento.getPoint());
                if (fila >= 0 && columna == 1) {
                    int filaModelo = convertRowIndexToModel(fila);
                    return String.valueOf(getModel().getValueAt(filaModelo, columna));
                }
                if (fila >= 0 && columna == 9) {
                    return "Visualizar, editar o desactivar producto";
                }
                return super.getToolTipText(evento);
            }
        };
            EstiloAplicacion.aplicarEstiloTabla(tablaInventarioDashboard);
        tablaInventarioDashboard.setSelectionMode(
                javax.swing.ListSelectionModel.MULTIPLE_INTERVAL_SELECTION);
        javax.swing.table.TableRowSorter<javax.swing.table.TableModel> ordenInventario =
                new javax.swing.table.TableRowSorter<>(modeloInventarioDashboard);
        java.util.Comparator<Object> comparadorNumerico = (primero, segundo) ->
                Double.compare(numero(String.valueOf(primero)), numero(String.valueOf(segundo)));
        ordenInventario.setComparator(5, comparadorNumerico);
        ordenInventario.setComparator(6, comparadorNumerico);
        ordenInventario.setComparator(7, comparadorNumerico);
        tablaInventarioDashboard.setRowSorter(ordenInventario);
        tablaInventarioDashboard.getColumnModel().getColumn(9).setMinWidth(132);
        tablaInventarioDashboard.getColumnModel().getColumn(9).setPreferredWidth(144);
        tablaInventarioDashboard.getColumnModel().getColumn(8).setCellRenderer(
                (tabla, valor, seleccionado, foco, fila, columna) -> {
                    String estado = String.valueOf(valor);
                    java.awt.Color textoEstado = "Disponible".equals(estado)
                            ? COLOR_VERDE : "Stock bajo".equals(estado)
                            ? new java.awt.Color(184, 116, 0) : COLOR_ROJO;
                    java.awt.Color fondoEstado = "Disponible".equals(estado)
                            ? COLOR_VERDE_PALIDO : "Stock bajo".equals(estado)
                            ? COLOR_AMARILLO_PALIDO : new java.awt.Color(255, 232, 234);
                    javax.swing.JPanel celdaEstado = new javax.swing.JPanel(
                            new java.awt.FlowLayout(java.awt.FlowLayout.CENTER, 0, 5));
                    celdaEstado.setOpaque(true);
                    celdaEstado.setBackground(seleccionado ? COLOR_AZUL_CLARO
                            : (fila % 2 == 0 ? java.awt.Color.WHITE : new java.awt.Color(242, 242, 242)));
                    javax.swing.JLabel etiquetaEstado = new javax.swing.JLabel(
                            ("Disponible".equals(estado) ? "\u2713 " : "\u26a0 ") + estado);
                    etiquetaEstado.setOpaque(true);
                    etiquetaEstado.setFont(FUENTE_ETIQUETA);
                    etiquetaEstado.setForeground(textoEstado);
                    etiquetaEstado.setBackground(fondoEstado);
                    etiquetaEstado.setBorder(javax.swing.BorderFactory.createCompoundBorder(
                            new BordeRedondeado(10, fondoEstado, 1f),
                            javax.swing.BorderFactory.createEmptyBorder(3, 8, 3, 8)));
                    celdaEstado.add(etiquetaEstado);
                    return celdaEstado;
                });
        tablaInventarioDashboard.getColumnModel().getColumn(9).setCellRenderer(
                (tabla, valor, seleccionado, foco, fila, columna) -> {
                    javax.swing.JPanel botonesAccion = new javax.swing.JPanel(
                            new java.awt.GridLayout(1, 3, 8, 0));
                    botonesAccion.setOpaque(true);
                    botonesAccion.setBackground(seleccionado ? COLOR_AZUL_CLARO : java.awt.Color.WHITE);
                    botonesAccion.setBorder(javax.swing.BorderFactory.createEmptyBorder(5, 6, 5, 6));
                    javax.swing.JLabel ver = new javax.swing.JLabel(iconoOjo(COLOR_AZUL));
                    ver.setHorizontalAlignment(javax.swing.SwingConstants.CENTER);
                    ver.setToolTipText("Ver movimientos");
                    javax.swing.JLabel editar = new javax.swing.JLabel(iconoEditar(COLOR_AZUL));
                    editar.setHorizontalAlignment(javax.swing.SwingConstants.CENTER);
                    editar.setToolTipText("Editar producto");
                    javax.swing.JLabel eliminar = new javax.swing.JLabel(iconoBasura(COLOR_ROJO));
                    eliminar.setHorizontalAlignment(javax.swing.SwingConstants.CENTER);
                    eliminar.setToolTipText("Desactivar producto");
                    botonesAccion.add(ver);
                    botonesAccion.add(editar);
                    botonesAccion.add(eliminar);
                    return botonesAccion;
                });
        tablaInventarioDashboard.addMouseListener(new java.awt.event.MouseAdapter() {
            @Override public void mouseClicked(java.awt.event.MouseEvent e) {
                int fila = tablaInventarioDashboard.rowAtPoint(e.getPoint());
                if (fila >= 0 && tablaInventarioDashboard.columnAtPoint(e.getPoint()) == 9) {
                    int filaModelo = tablaInventarioDashboard.convertRowIndexToModel(fila);
                    String codigo = String.valueOf(modeloInventarioDashboard.getValueAt(filaModelo, 0));
                    java.awt.Rectangle celdaAcciones = tablaInventarioDashboard.getCellRect(fila, 9, true);
                    int posicion = e.getX() - celdaAcciones.x;
                    int anchoBoton = Math.max(1, celdaAcciones.width / 3);
                    if (posicion < anchoBoton) {
                        verProductoDashboard(codigo);
                    } else if (posicion < anchoBoton * 2) {
                        mostrarFormularioProducto(codigo);
                    } else {
                        desactivarProducto(codigo);
                        mostrarDashboardInventario();
                    }
                }
            }

            @Override public void mousePressed(java.awt.event.MouseEvent evento) {
                mostrarMenuContextualInventario(evento);
            }

            @Override public void mouseReleased(java.awt.event.MouseEvent evento) {
                mostrarMenuContextualInventario(evento);
            }
        });
        javax.swing.JScrollPane scrollTabla = new javax.swing.JScrollPane(tablaInventarioDashboard);
        scrollTabla.setBorder(javax.swing.BorderFactory.createLineBorder(COLOR_BORDE_TABLA));
        dashboard.add(scrollTabla, java.awt.BorderLayout.CENTER);
        filtroInventario.getDocument().addDocumentListener(new javax.swing.event.DocumentListener() {
            public void insertUpdate(javax.swing.event.DocumentEvent e) { cargarTablaInventarioDashboard(); }
            public void removeUpdate(javax.swing.event.DocumentEvent e) { cargarTablaInventarioDashboard(); }
            public void changedUpdate(javax.swing.event.DocumentEvent e) { cargarTablaInventarioDashboard(); }
        });
        filtroCategoriaInventario.addActionListener(e -> cargarTablaInventarioDashboard());
        filtroMarcaInventario.addActionListener(e -> cargarTablaInventarioDashboard());
        filtroEstadoInventario.addActionListener(e -> cargarTablaInventarioDashboard());
        cargarTablaInventarioDashboard();
        return dashboard;
    }

    private javax.swing.JPanel crearTarjetaResumenInventario(String titulo,
            javax.swing.JLabel valor, java.awt.Color color, java.awt.Color fondoIcono) {
        javax.swing.JPanel tarjeta = new javax.swing.JPanel(new java.awt.BorderLayout(0, 3));
        tarjeta.setBackground(java.awt.Color.WHITE);
        tarjeta.setBorder(javax.swing.BorderFactory.createCompoundBorder(
                javax.swing.BorderFactory.createLineBorder(COLOR_BORDE_CAMPO),
                javax.swing.BorderFactory.createEmptyBorder(10, 14, 10, 14)));
        javax.swing.JLabel etiqueta = new javax.swing.JLabel(titulo);
        etiqueta.setForeground(COLOR_TEXTO_SECUNDARIO);
        etiqueta.setFont(FUENTE_SUBTITULO);
        valor.setForeground(color);
        valor.setFont(new java.awt.Font("Segoe UI", java.awt.Font.BOLD, 20));
        javax.swing.JPanel contenido = new javax.swing.JPanel(new java.awt.BorderLayout(10, 0));
        contenido.setOpaque(false);
        javax.swing.JLabel icono = new javax.swing.JLabel();
        icono.setIcon("Total de productos".equals(titulo) ? iconoCaja(color)
                : "Stock bajo".equals(titulo) ? iconoAdvertencia(color)
                : "Sin existencias".equals(titulo) ? iconoBasura(color) : iconoMonedas(color));
        icono.setOpaque(true);
        icono.setBackground(fondoIcono);
        icono.setHorizontalAlignment(javax.swing.SwingConstants.CENTER);
        icono.setPreferredSize(new java.awt.Dimension(48, 48));
        contenido.add(icono, java.awt.BorderLayout.WEST);
        javax.swing.JPanel textos = new javax.swing.JPanel(new java.awt.BorderLayout(0, 2));
        textos.setOpaque(false);
        textos.add(etiqueta, java.awt.BorderLayout.NORTH);
        textos.add(valor, java.awt.BorderLayout.CENTER);
        contenido.add(textos, java.awt.BorderLayout.CENTER);
        tarjeta.add(contenido, java.awt.BorderLayout.CENTER);
        return tarjeta;
    }

    private void agregarFiltroInventario(javax.swing.JPanel panel, String texto,
            java.awt.Component campo, int columna, double peso) {
        javax.swing.JPanel envoltura = new javax.swing.JPanel(new java.awt.BorderLayout(0, 3));
        envoltura.setOpaque(false);
        javax.swing.JLabel etiqueta = new javax.swing.JLabel(texto);
        etiqueta.setForeground(COLOR_AZUL_OSCURO);
        etiqueta.setFont(new java.awt.Font(FAMILIA_TIPOGRAFICA, java.awt.Font.BOLD, 11));
        envoltura.add(etiqueta, java.awt.BorderLayout.NORTH);
        envoltura.add(campo, java.awt.BorderLayout.CENTER);
        java.awt.GridBagConstraints gbc = new java.awt.GridBagConstraints();
        gbc.gridx = columna; gbc.gridy = 0; gbc.weightx = peso;
        gbc.fill = java.awt.GridBagConstraints.HORIZONTAL;
        gbc.insets = new java.awt.Insets(2, columna == 0 ? 0 : 5, 2, 0);
        panel.add(envoltura, gbc);
    }

    private void verProductoDashboard(String codigo) {
        try {
            File archivo = obtenerArchivoInventarios();
            try (Workbook libro = cargarLibro(archivo)) {
                Row fila = obtenerHojaInventarios(libro).getRow(buscarFilaPorCodigo(
                        obtenerHojaInventarios(libro), codigo));
                if (fila != null) {
                    mostrarMovimientosProducto(codigo, leerCelda(fila, 1));
                }
            }
        } catch (IOException ex) {
            mostrarError("No se pudo consultar el producto.", ex);
        }
    }

    private void mostrarMovimientosProducto(String codigo, String descripcion) {
        javax.swing.table.DefaultTableModel modelo = new javax.swing.table.DefaultTableModel(
                new String[]{"Fecha", "Tipo", "Documento", "Proveedor / Cliente",
                    "Cantidad", "Usuario", "Observaciones"}, 0) {
            @Override public boolean isCellEditable(int fila, int columna) {
                return false;
            }
        };
        try {
            agregarMovimientosRecepcion(modelo, codigo);
            agregarMovimientosEntradaManual(modelo, codigo);
            agregarMovimientosArchivo(modelo, AppConfig.resolveBaseFile("REGISTRODEVOLUCIONES.xlsx"),
                    codigo, "Salida", new String[]{"FECHA", "ORDENCOMPRA", "CANTIDAD",
                        "REGISTRADO_POR", "MOTIVO"});
            agregarMovimientosArchivo(modelo, AppConfig.resolveBaseFile("REGISTROINCIDENCIAS.xlsx"),
                    codigo, "Ajuste", new String[]{"FECHA", "ORDENCOMPRA", "CANTIDAD",
                        "REGISTRADO_POR", "DESCRIPCION"});

            if (modelo.getRowCount() == 0) {
                JOptionPane.showMessageDialog(this,
                        "No hay movimientos registrados para " + codigo + ".",
                        "Historial del producto", JOptionPane.PLAIN_MESSAGE);
                return;
            }
            javax.swing.JTable tabla = new javax.swing.JTable(modelo);
            EstiloAplicacion.aplicarEstiloTabla(tabla);
            tabla.setAutoResizeMode(javax.swing.JTable.AUTO_RESIZE_LAST_COLUMN);
            tabla.setCursor(java.awt.Cursor.getPredefinedCursor(java.awt.Cursor.HAND_CURSOR));
            tabla.addMouseListener(new java.awt.event.MouseAdapter() {
                @Override public void mousePressed(java.awt.event.MouseEvent evento) {
                    int fila = tabla.rowAtPoint(evento.getPoint());
                    if (fila >= 0) {
                        tabla.setRowSelectionInterval(fila, fila);
                        int filaModelo = tabla.convertRowIndexToModel(fila);
                        mostrarDetalleMovimiento(tabla, filaModelo);
                    }
                }
            });
            javax.swing.JScrollPane scroll = new javax.swing.JScrollPane(tabla);
            scroll.setPreferredSize(new java.awt.Dimension(850, 260));
            mostrarVentanaMovimiento("Movimientos de " + codigo + " - " + descripcion,
                    scroll, new java.awt.Dimension(900, 390), "Aceptar");
        } catch (IOException ex) {
            mostrarError("No se pudo cargar el historial del producto.", ex);
        }
    }

    private void mostrarSeriesPorProducto() {
        java.util.List<String[]> registros;
        try {
            registros = cargarSeriesRegistradas();
        } catch (IOException ex) {
            mostrarError("No se pudo cargar el listado de números de serie.", ex);
            return;
        }

        javax.swing.JTextField filtro = new javax.swing.JTextField();
        filtro.setToolTipText("Buscar por código, descripción, serie u orden de compra");
        javax.swing.table.DefaultTableModel modelo = new javax.swing.table.DefaultTableModel(
                new String[]{"CÓDIGO", "DESCRIPCIÓN", "NÚMERO DE SERIE",
                    "ORDEN DE COMPRA", "FECHA DE RECEPCIÓN", "VENCE GARANTÍA"}, 0) {
            @Override public boolean isCellEditable(int fila, int columna) {
                return false;
            }
        };
        javax.swing.JTable tabla = new javax.swing.JTable(modelo); 
        EstiloAplicacion.aplicarEstiloTabla(tabla);
        tabla.setAutoResizeMode(javax.swing.JTable.AUTO_RESIZE_LAST_COLUMN);
        tabla.setRowHeight(25);
        tabla.getColumnModel().getColumn(0).setPreferredWidth(110);
        tabla.getColumnModel().getColumn(1).setPreferredWidth(240);
        tabla.getColumnModel().getColumn(2).setPreferredWidth(210);
        tabla.getColumnModel().getColumn(3).setPreferredWidth(130);
        tabla.getColumnModel().getColumn(4).setPreferredWidth(130);
        tabla.getColumnModel().getColumn(5).setPreferredWidth(140);
        tabla.setToolTipText("Haz doble clic en una fila para editar el número de serie");
        tabla.addMouseListener(new java.awt.event.MouseAdapter() {
            @Override public void mouseClicked(java.awt.event.MouseEvent evento) {
                if (evento.getClickCount() != 2 || evento.getButton()
                        != java.awt.event.MouseEvent.BUTTON1) {
                    return;
                }
                int filaVista = tabla.rowAtPoint(evento.getPoint());
                if (filaVista < 0) {
                    return;
                }
                int filaModelo = tabla.convertRowIndexToModel(filaVista);
                String codigo = String.valueOf(modelo.getValueAt(filaModelo, 0));
                String serieAnterior = String.valueOf(modelo.getValueAt(filaModelo, 2));
                String ordenCompra = String.valueOf(modelo.getValueAt(filaModelo, 3));
                String nuevaSerie = JOptionPane.showInputDialog(INVENTARIOS.this,
                        "Editar número de serie:", serieAnterior);
                if (nuevaSerie == null) {
                    return;
                }
                nuevaSerie = nuevaSerie.trim();
                if (nuevaSerie.isEmpty() || nuevaSerie.equals(serieAnterior)) {
                    return;
                }
                try {
                    actualizarSerieRegistrada(codigo, ordenCompra, serieAnterior, nuevaSerie);
                    modelo.setValueAt(nuevaSerie, filaModelo, 2);
                } catch (IOException ex) {
                    mostrarError("No se pudo actualizar el número de serie.", ex);
                } catch (IllegalArgumentException ex) {
                    JOptionPane.showMessageDialog(INVENTARIOS.this, ex.getMessage(),
                            "Serie no válida", JOptionPane.WARNING_MESSAGE);
                }
            }
        });

        Runnable actualizar = () -> {
            String texto = filtro.getText().trim().toLowerCase(java.util.Locale.ROOT);
            modelo.setRowCount(0);
            for (String[] registro : registros) {
                String completo = String.join(" ", registro).toLowerCase(java.util.Locale.ROOT);
                if (texto.isEmpty() || completo.contains(texto)) {
                    modelo.addRow(registro);
                }
            }
        };
        filtro.getDocument().addDocumentListener(new javax.swing.event.DocumentListener() {
            @Override public void insertUpdate(javax.swing.event.DocumentEvent evento) {
                actualizar.run();
            }
            @Override public void removeUpdate(javax.swing.event.DocumentEvent evento) {
                actualizar.run();
            }
            @Override public void changedUpdate(javax.swing.event.DocumentEvent evento) {
                actualizar.run();
            }
        });
        actualizar.run();

        javax.swing.JPanel contenido = new javax.swing.JPanel(new java.awt.BorderLayout(0, 10));
        contenido.setBorder(javax.swing.BorderFactory.createEmptyBorder(14, 14, 12, 14));
        javax.swing.JLabel titulo = new javax.swing.JLabel(
                "<html><b>Series registradas por producto</b><br>"
                + "<font size='3'>Consulta los números de serie capturados durante las recepciones.</font></html>");
        titulo.setForeground(COLOR_AZUL_OSCURO);
        titulo.setFont(FUENTE_TITULO);
        javax.swing.JPanel busqueda = new javax.swing.JPanel(new java.awt.BorderLayout(8, 0));
        busqueda.add(new javax.swing.JLabel("Buscar:"), java.awt.BorderLayout.WEST);
        busqueda.add(filtro, java.awt.BorderLayout.CENTER);
        javax.swing.JPanel superior = new javax.swing.JPanel(new java.awt.BorderLayout(0, 8));
        superior.add(titulo, java.awt.BorderLayout.NORTH);
        superior.add(busqueda, java.awt.BorderLayout.SOUTH);
        contenido.add(superior, java.awt.BorderLayout.NORTH);
        contenido.add(new javax.swing.JScrollPane(tabla), java.awt.BorderLayout.CENTER);
        javax.swing.JLabel resumen = new javax.swing.JLabel();
        javax.swing.JPanel pie = new javax.swing.JPanel(new java.awt.BorderLayout());
        pie.add(resumen, java.awt.BorderLayout.WEST);
        javax.swing.JButton cerrar = new javax.swing.JButton("Cerrar");
        pie.add(cerrar, java.awt.BorderLayout.EAST);
        contenido.add(pie, java.awt.BorderLayout.SOUTH);

        javax.swing.JDialog dialogo = new javax.swing.JDialog(this,
                "Series por producto", true);
        cerrar.addActionListener(e -> dialogo.dispose());
        Runnable actualizarResumen = () -> resumen.setText(
                "Series visibles: " + modelo.getRowCount() + " de " + registros.size());
        filtro.getDocument().addDocumentListener(new javax.swing.event.DocumentListener() {
            @Override public void insertUpdate(javax.swing.event.DocumentEvent evento) {
                actualizarResumen.run();
            }
            @Override public void removeUpdate(javax.swing.event.DocumentEvent evento) {
                actualizarResumen.run();
            }
            @Override public void changedUpdate(javax.swing.event.DocumentEvent evento) {
                actualizarResumen.run();
            }
        });
        actualizarResumen.run();
        dialogo.add(contenido);
        dialogo.setSize(930, 560);
        dialogo.setLocationRelativeTo(this);
        dialogo.setVisible(true);
    }

    private java.util.List<String[]> cargarSeriesRegistradas() throws IOException {
        java.util.Map<String, String> descripciones = new java.util.HashMap<>();
        File archivoInventarios = obtenerArchivoInventarios();
        if (archivoInventarios.exists()) {
            try (Workbook libro = cargarLibro(archivoInventarios)) {
                Sheet hoja = obtenerHojaInventarios(libro);
                for (int indice = 1; indice <= hoja.getLastRowNum(); indice++) {
                    Row fila = hoja.getRow(indice);
                    String codigo = leerCelda(fila, 0);
                    if (!codigo.isBlank()) {
                        descripciones.put(codigo.toUpperCase(java.util.Locale.ROOT),
                                leerCelda(fila, 1));
                    }
                }
            }
        }

        java.util.List<String[]> registros = new java.util.ArrayList<>();
        File archivoRecepciones = AppConfig.resolveBaseFile("REGISTRORECIBIR.xlsx");
        if (!archivoRecepciones.exists() || archivoRecepciones.length() == 0) {
            return registros;
        }
        try (Workbook libro = cargarLibro(archivoRecepciones)) {
            Sheet hoja = libro.getSheet("SERIES_RECEPCION");
            if (hoja == null) {
                return registros;
            }
            for (int indice = 1; indice <= hoja.getLastRowNum(); indice++) {
                Row fila = hoja.getRow(indice);
                String codigo = leerCelda(fila, 2);
                String serie = leerCelda(fila, 3);
                if (codigo.isBlank() || serie.isBlank()) {
                    continue;
                }
                registros.add(new String[]{codigo,
                    descripciones.getOrDefault(codigo.toUpperCase(java.util.Locale.ROOT),
                            "Producto no identificado"),
                    serie, leerCelda(fila, 1), leerCelda(fila, 4), leerCelda(fila, 7)});
            }
        }
        return registros;
    }

    private void actualizarSerieRegistrada(String codigo, String ordenCompra,
            String serieAnterior, String nuevaSerie) throws IOException {
        File archivoRecepciones = AppConfig.resolveBaseFile("REGISTRORECIBIR.xlsx");
        if (!archivoRecepciones.exists() || archivoRecepciones.length() == 0) {
            throw new IOException("No existe el registro de recepciones.");
        }
        try (Workbook libro = cargarLibro(archivoRecepciones)) {
            Sheet hoja = libro.getSheet("SERIES_RECEPCION");
            if (hoja == null) {
                throw new IOException("No existe la hoja de series registradas.");
            }
            for (Row fila : hoja) {
                if (fila.getRowNum() == 0) {
                    continue;
                }
                if (nuevaSerie.equalsIgnoreCase(leerCelda(fila, 3))
                        && !(codigo.equalsIgnoreCase(leerCelda(fila, 2))
                        && ordenCompra.equalsIgnoreCase(leerCelda(fila, 1))
                        && serieAnterior.equalsIgnoreCase(leerCelda(fila, 3)))) {
                    throw new IllegalArgumentException(
                            "El número de serie ya está registrado para otro producto o recepción.");
                }
            }
            for (Row fila : hoja) {
                if (codigo.equalsIgnoreCase(leerCelda(fila, 2))
                        && ordenCompra.equalsIgnoreCase(leerCelda(fila, 1))
                        && serieAnterior.equalsIgnoreCase(leerCelda(fila, 3))) {
                    escribirCelda(fila, 3, nuevaSerie);
                    inventarioRepository.guardarLibro(libro, archivoRecepciones);
                    return;
                }
            }
        }
        throw new IOException("No se encontró el registro de la serie seleccionada.");
    }

    private void mostrarDetalleMovimiento(javax.swing.JTable tabla, int filaVista) {
        int filaModelo = filaVista;
        String tipo = String.valueOf(tabla.getModel().getValueAt(filaModelo, 1));
        String documento = String.valueOf(tabla.getModel().getValueAt(filaModelo, 2));
        String fecha = String.valueOf(tabla.getModel().getValueAt(filaModelo, 0));
        String usuario = String.valueOf(tabla.getModel().getValueAt(filaModelo, 5));
        String observaciones = String.valueOf(tabla.getModel().getValueAt(filaModelo, 6));
        java.util.List<String[]> productos = new java.util.ArrayList<>();
        try {
            cargarProductosMovimiento(productos, tipo, documento, fecha, usuario, observaciones);
        } catch (IOException ex) {
            mostrarError("No se pudo cargar el detalle del movimiento.", ex);
            return;
        }
        if (productos.isEmpty()) {
            productos.add(new String[]{"N/A", "No se encontró el detalle del movimiento.",
                "N/A", "N/A", String.valueOf(tabla.getModel().getValueAt(filaModelo, 4)),
                "N/A", "N/A"});
        }

        javax.swing.JPanel contenido = new javax.swing.JPanel(new java.awt.BorderLayout(0, 10));
        contenido.setBorder(javax.swing.BorderFactory.createEmptyBorder(10, 10, 10, 10));
        javax.swing.JPanel datos = new javax.swing.JPanel(new java.awt.GridLayout(1, 4, 8, 4));
        datos.add(crearDatoMovimiento("Tipo de movimiento", tipo));
        datos.add(crearDatoMovimiento("Documento / folio", documento));
        datos.add(crearDatoMovimiento("Fecha", fecha));
        datos.add(crearDatoMovimiento("Usuario", usuario));
        javax.swing.JPanel observacion = new javax.swing.JPanel(
                new java.awt.FlowLayout(java.awt.FlowLayout.LEFT, 4, 0));
        observacion.setOpaque(false);
        javax.swing.JLabel etiquetaObservacion = new javax.swing.JLabel("Observaciones:");
        etiquetaObservacion.setFont(etiquetaObservacion.getFont().deriveFont(java.awt.Font.BOLD));
        javax.swing.JLabel valorObservacion = new javax.swing.JLabel(
                textoUnaLinea(observaciones, 140));
        valorObservacion.setToolTipText(escaparHtml(observaciones));
        observacion.add(etiquetaObservacion);
        observacion.add(valorObservacion);
        javax.swing.JPanel encabezadoDatos = new javax.swing.JPanel(
                new java.awt.BorderLayout(0, 5));
        encabezadoDatos.setOpaque(false);
        encabezadoDatos.add(datos, java.awt.BorderLayout.NORTH);
        encabezadoDatos.add(observacion, java.awt.BorderLayout.CENTER);
        contenido.add(encabezadoDatos, java.awt.BorderLayout.NORTH);

        javax.swing.table.DefaultTableModel modeloDetalle = new javax.swing.table.DefaultTableModel(
                new String[]{"Código", "Descripción", "SKU", "UM", "Cantidad",
                    "Costo unitario", "Costo total"}, 0) {
            @Override public boolean isCellEditable(int fila, int columna) {
                return false;
            }
        };
        double total = 0;
        double cantidadTotal = 0;
        for (String[] producto : productos) {
            double cantidad = numeroSeguro(producto[4]);
            double costo = numeroSeguro(producto[5]);
            double costoTotal = cantidad * costo;
            cantidadTotal += cantidad;
            total += costoTotal;
            modeloDetalle.addRow(new Object[]{producto[0], producto[1], producto[2], producto[3],
                producto[4], producto[5], formatoMoneda(costoTotal)});
        }
        javax.swing.JTable tablaDetalle = new javax.swing.JTable(modeloDetalle);
        EstiloAplicacion.aplicarEstiloTabla(tablaDetalle);
        javax.swing.JScrollPane scrollDetalle = new javax.swing.JScrollPane(tablaDetalle);
        scrollDetalle.setPreferredSize(new java.awt.Dimension(850, 230));
        contenido.add(scrollDetalle, java.awt.BorderLayout.CENTER);

        javax.swing.JPanel pie = new javax.swing.JPanel(new java.awt.FlowLayout(
                java.awt.FlowLayout.RIGHT));
        pie.add(new javax.swing.JLabel("Total de productos: " + formatoNumero(cantidadTotal)));
        pie.add(new javax.swing.JLabel("    Total: " + formatoMoneda(total)));
        contenido.add(pie, java.awt.BorderLayout.SOUTH);

        mostrarVentanaMovimiento("Detalle de movimiento " + documento, contenido,
                new java.awt.Dimension(930, 470), "Cerrar");
    }

    private void mostrarVentanaMovimiento(String titulo, javax.swing.JComponent contenido,
            java.awt.Dimension dimension, String textoCerrar) {
        javax.swing.JDialog dialogo = new javax.swing.JDialog(this, true);
        dialogo.setUndecorated(true);
        dialogo.setLayout(new java.awt.BorderLayout());

        javax.swing.JPanel marco = new javax.swing.JPanel(new java.awt.BorderLayout());
        marco.setBorder(javax.swing.BorderFactory.createLineBorder(COLOR_AZUL_OSCURO, 1));
        marco.setBackground(java.awt.Color.WHITE);

        javax.swing.JPanel encabezado = new javax.swing.JPanel(new java.awt.BorderLayout());
        encabezado.setBackground(COLOR_AZUL_OSCURO);
        encabezado.setBorder(javax.swing.BorderFactory.createEmptyBorder(9, 14, 9, 8));
        javax.swing.JLabel etiquetaTitulo = new javax.swing.JLabel(titulo);
        etiquetaTitulo.setForeground(java.awt.Color.WHITE);
        etiquetaTitulo.setFont(new java.awt.Font(FAMILIA_TIPOGRAFICA,
                java.awt.Font.BOLD, 14));
        javax.swing.JButton cerrarVentana = new javax.swing.JButton("X");
        cerrarVentana.setForeground(java.awt.Color.WHITE);
        cerrarVentana.setBackground(COLOR_AZUL_OSCURO);
        cerrarVentana.setFont(new java.awt.Font(FAMILIA_TIPOGRAFICA,
                java.awt.Font.BOLD, 14));
        cerrarVentana.setBorderPainted(false);
        cerrarVentana.setFocusPainted(false);
        cerrarVentana.setContentAreaFilled(false);
        cerrarVentana.setToolTipText("Cerrar");
        cerrarVentana.addActionListener(evento -> dialogo.dispose());
        encabezado.add(etiquetaTitulo, java.awt.BorderLayout.CENTER);
        encabezado.add(cerrarVentana, java.awt.BorderLayout.EAST);
        marco.add(encabezado, java.awt.BorderLayout.NORTH);

        contenido.setBorder(javax.swing.BorderFactory.createEmptyBorder(10, 10, 6, 10));
        marco.add(contenido, java.awt.BorderLayout.CENTER);
        javax.swing.JPanel pie = new javax.swing.JPanel(
                new java.awt.FlowLayout(java.awt.FlowLayout.RIGHT, 8, 8));
        pie.setBackground(new java.awt.Color(238, 243, 250));
        javax.swing.JButton aceptar = new javax.swing.JButton(textoCerrar);
        aceptar.setPreferredSize(new java.awt.Dimension(90, 30));
        aceptar.addActionListener(evento -> dialogo.dispose());
        pie.add(aceptar);
        marco.add(pie, java.awt.BorderLayout.SOUTH);

        dialogo.add(marco, java.awt.BorderLayout.CENTER);
        dialogo.setSize(dimension);
        dialogo.setLocationRelativeTo(this);
        dialogo.setVisible(true);
    }

    private javax.swing.JLabel crearDatoMovimiento(String titulo, String valor) {
        javax.swing.JLabel dato = new javax.swing.JLabel("<html><b>" + titulo
                + ":</b> " + escaparHtml(valor) + "</html>");
        dato.setBorder(javax.swing.BorderFactory.createEmptyBorder(2, 4, 2, 4));
        return dato;
    }

    private String escaparHtml(String valor) {
        return valor.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;");
    }

    private String textoUnaLinea(String valor, int maximo) {
        String texto = valor == null ? "" : valor.replaceAll("\\s+", " ").trim();
        return texto.length() > maximo ? texto.substring(0, maximo - 3) + "..." : texto;
    }

    private void cargarProductosMovimiento(java.util.List<String[]> productos, String tipo,
            String documento, String fecha, String usuario, String observaciones) throws IOException {
        File archivo = AppConfig.resolveBaseFile("MOVIMIENTOSINVENTARIO.xlsx");
        if (archivo.exists()) {
            try (Workbook libro = cargarLibro(archivo)) {
                Sheet hoja = obtenerHojaInventarios(libro);
                for (int indice = 1; indice <= hoja.getLastRowNum(); indice++) {
                    Row fila = hoja.getRow(indice);
                    if (documento.equalsIgnoreCase(leerCelda(fila, 0))
                            && tipo.equalsIgnoreCase(leerCelda(fila, 0).startsWith("SI")
                                    ? "Salida" : "Entrada")) {
                        String codigo = leerCelda(fila, 2);
                        productos.add(crearDetalleProducto(codigo, leerCelda(fila, 3),
                                leerCelda(fila, 4), leerCelda(fila, 5)));
                    }
                }
            }
        }
        if (!productos.isEmpty()) {
            return;
        }
        File recepciones = AppConfig.resolveBaseFile("REGISTRORECIBIR.xlsx");
        if (recepciones.exists() && "Entrada".equalsIgnoreCase(tipo)) {
            try (Workbook libro = cargarLibro(recepciones)) {
                Sheet hoja = obtenerHojaInventarios(libro);
                for (int indice = 1; indice <= hoja.getLastRowNum(); indice++) {
                    Row fila = hoja.getRow(indice);
                    if (documento.equalsIgnoreCase(leerCelda(fila, 0))) {
                        String codigo = leerCelda(fila, 6);
                        productos.add(crearDetalleProducto(codigo, "", leerCelda(fila, 7), ""));
                    }
                }
            }
        }
    }

    private String[] crearDetalleProducto(String codigo, String sku, String cantidad, String costo)
            throws IOException {
        String descripcion = "";
        String unidad = "";
        File inventarios = AppConfig.resolveBaseFile("INVENTARIOS.xlsx");
        if (inventarios.exists()) {
            try (Workbook libro = cargarLibro(inventarios)) {
                Sheet hoja = obtenerHojaInventarios(libro);
                for (int indice = 1; indice <= hoja.getLastRowNum(); indice++) {
                    Row fila = hoja.getRow(indice);
                    if (codigo.equalsIgnoreCase(leerCelda(fila, 0))) {
                        descripcion = leerCelda(fila, 1);
                        unidad = leerCelda(fila, 2);
                        if (sku.isBlank()) {
                            sku = leerCelda(fila, 11);
                        }
                        break;
                    }
                }
            }
        }
        return new String[]{valorONa(codigo), valorONa(descripcion, "Producto no identificado"),
            valorONa(sku), valorONa(unidad), valorONa(cantidad, "0"), valorONa(costo, "0")};
    }

    private double numeroSeguro(String valor) {
        try {
            return Double.parseDouble(valor.replace(",", "").replace("$", "").trim());
        } catch (NumberFormatException ex) {
            return 0;
        }
    }

    private String formatoNumero(double valor) {
        return valor == Math.rint(valor) ? String.valueOf((long) valor)
                : String.format(java.util.Locale.ROOT, "%.2f", valor);
    }

    private String formatoMoneda(double valor) {
        return String.format(java.util.Locale.ROOT, "$%,.2f", valor);
    }

    private void mostrarFormularioEntradaInventario() {
        ENTRADAINVENTARIO formulario = new ENTRADAINVENTARIO(this::mostrarDashboardInventario);
        jPanel1.removeAll();
        jPanel1.add(formulario, java.awt.BorderLayout.CENTER);
        jPanel1.revalidate();
        jPanel1.repaint();
    }

    private void mostrarFormularioEntradaInventario(java.util.List<String[]> productos) {
        ENTRADAINVENTARIO formulario = new ENTRADAINVENTARIO(
                this::mostrarDashboardInventario, productos);
        jPanel1.removeAll();
        jPanel1.add(formulario, java.awt.BorderLayout.CENTER);
        jPanel1.revalidate();
        jPanel1.repaint();
    }

    private void mostrarFormularioSalidaInventario() {
        SALIDAINVENTARIO formulario = new SALIDAINVENTARIO(this::mostrarDashboardInventario);
        jPanel1.removeAll();
        jPanel1.add(formulario, java.awt.BorderLayout.CENTER);
        jPanel1.revalidate();
        jPanel1.repaint();
    }

    private void mostrarFormularioSalidaInventario(java.util.List<String[]> productos) {
        SALIDAINVENTARIO formulario = new SALIDAINVENTARIO(
                this::mostrarDashboardInventario, productos);
        jPanel1.removeAll();
        jPanel1.add(formulario, java.awt.BorderLayout.CENTER);
        jPanel1.revalidate();
        jPanel1.repaint();
    }

    private void mostrarMenuContextualInventario(java.awt.event.MouseEvent evento) {
        if (!evento.isPopupTrigger()) {
            return;
        }
        int fila = tablaInventarioDashboard.rowAtPoint(evento.getPoint());
        if (fila < 0) {
            return;
        }
        if (!tablaInventarioDashboard.isRowSelected(fila)) {
            tablaInventarioDashboard.setRowSelectionInterval(fila, fila);
        }
        int filaModelo = tablaInventarioDashboard.convertRowIndexToModel(fila);
        String codigo = String.valueOf(modeloInventarioDashboard.getValueAt(filaModelo, 0));
        java.util.List<String[]> productos = obtenerProductosSeleccionados();
        if (productos.isEmpty()) {
            return;
        }

        javax.swing.JPopupMenu menu = new javax.swing.JPopupMenu();
        javax.swing.JMenuItem visualizar = new javax.swing.JMenuItem(
                "Ver movimientos", iconoOjo(COLOR_AZUL));
        visualizar.addActionListener(e -> verProductoDashboard(codigo));
        javax.swing.JMenuItem editar = new javax.swing.JMenuItem(
                "Editar producto", iconoEditar(COLOR_AZUL));
        editar.addActionListener(e -> mostrarFormularioProducto(codigo));
        javax.swing.JMenuItem desactivar = new javax.swing.JMenuItem(
                "Desactivar producto", iconoBasura(COLOR_ROJO));
        desactivar.addActionListener(e -> {
            desactivarProducto(codigo);
            mostrarDashboardInventario();
        });
        menu.add(visualizar);
        javax.swing.JMenuItem compras = new javax.swing.JMenuItem(
                "Compras del producto", iconoCamion(COLOR_AZUL));
        compras.addActionListener(e -> mostrarComprasProducto(codigo,
                String.valueOf(modeloInventarioDashboard.getValueAt(filaModelo, 1))));
        menu.add(compras);
        menu.add(editar);
        menu.add(desactivar);
        menu.addSeparator();

        javax.swing.JMenuItem entrada = new javax.swing.JMenuItem("Crear entrada de inventario");
        entrada.addActionListener(e -> mostrarFormularioEntradaInventario(productos));
        javax.swing.JMenuItem salida = new javax.swing.JMenuItem("Crear salida de inventario");
        salida.addActionListener(e -> mostrarFormularioSalidaInventario(productos));
        javax.swing.JMenuItem orden = new javax.swing.JMenuItem("Crear orden de compra");
        orden.addActionListener(e -> crearOrdenCompra(productos));
        menu.add(entrada);
        menu.add(salida);
        menu.addSeparator();
        menu.add(orden);
        menu.show(evento.getComponent(), evento.getX(), evento.getY());
    }

    private void mostrarComprasProducto(String codigo, String descripcion) {
        try {
            List<CompraProducto> compras = cargarHistorialCompras(codigo);
            if (compras.isEmpty()) {
                JOptionPane.showMessageDialog(this,
                        "No hay compras recibidas para " + codigo + ".",
                        "Compras del producto", JOptionPane.INFORMATION_MESSAGE);
                return;
            }

            CompraProducto resumen = resumirCompras(compras);
            javax.swing.JDialog dialogo = new javax.swing.JDialog(this,
                    "Historial de Compras del Producto", false);
            dialogo.setDefaultCloseOperation(javax.swing.WindowConstants.DISPOSE_ON_CLOSE);

            javax.swing.JPanel contenido = new javax.swing.JPanel(
                    new java.awt.BorderLayout(0, 12));
            contenido.setBorder(javax.swing.BorderFactory.createEmptyBorder(14, 14, 12, 14));
            javax.swing.JLabel encabezado = new javax.swing.JLabel(
                    "<html><b>" + escaparHtml(codigo) + "</b><br>"
                    + escaparHtml(descripcion) + "</html>");
            encabezado.setFont(FUENTE_SUBTITULO);
            contenido.add(encabezado, java.awt.BorderLayout.NORTH);

            javax.swing.table.DefaultTableModel modelo = new javax.swing.table.DefaultTableModel(
                    new String[]{"Proveedor", "Órdenes de compra", "Compras",
                        "Última compra", "Precio unit. (últ.)", "Total comprado"}, 0) {
                @Override public boolean isCellEditable(int fila, int columna) {
                    return false;
                }
            };
            for (CompraProducto compra : resumirPorProveedor(compras).values()) {
                modelo.addRow(new Object[]{compra.proveedor, compra.ordenes,
                    formatoNumero(compra.cantidad), compra.fecha,
                    formatoMoneda(compra.precio), formatoMoneda(compra.total)});
            }
            javax.swing.JTable tabla = new javax.swing.JTable(modelo);
            EstiloAplicacion.aplicarEstiloTabla(tabla);
            tabla.setAutoResizeMode(javax.swing.JTable.AUTO_RESIZE_LAST_COLUMN);
            contenido.add(new javax.swing.JScrollPane(tabla), java.awt.BorderLayout.CENTER);

            javax.swing.JPanel resumenPanel = new javax.swing.JPanel(
                    new java.awt.GridLayout(1, 3, 8, 0));
            resumenPanel.add(crearDatoCompra("Total de compras", formatoNumero(compras.size())));
            resumenPanel.add(crearDatoCompra("Unidades recibidas",
                    formatoNumero(resumen.cantidad)));
            resumenPanel.add(crearDatoCompra("Monto total",
                    formatoMoneda(resumen.total)));
            contenido.add(resumenPanel, java.awt.BorderLayout.SOUTH);

            dialogo.add(contenido);
            dialogo.setSize(900, 430);
            dialogo.setLocationRelativeTo(this);
            dialogo.setVisible(true);
        } catch (IOException ex) {
            mostrarError("No se pudo cargar el historial de compras.", ex);
        }
    }

    private javax.swing.JComponent crearDatoCompra(String titulo, String valor) {
        javax.swing.JPanel panel = new javax.swing.JPanel(new java.awt.BorderLayout(0, 2));
        panel.setBorder(javax.swing.BorderFactory.createCompoundBorder(
                javax.swing.BorderFactory.createLineBorder(COLOR_BORDE_CAMPO),
                javax.swing.BorderFactory.createEmptyBorder(7, 9, 7, 9)));
        javax.swing.JLabel etiqueta = new javax.swing.JLabel(titulo);
        etiqueta.setForeground(COLOR_TEXTO_SECUNDARIO);
        javax.swing.JLabel dato = new javax.swing.JLabel(valor);
        dato.setForeground(COLOR_VERDE);
        dato.setFont(FUENTE_BOTON);
        panel.add(etiqueta, java.awt.BorderLayout.NORTH);
        panel.add(dato, java.awt.BorderLayout.CENTER);
        return panel;
    }

    private List<CompraProducto> cargarHistorialCompras(String codigo) throws IOException {
        Map<String, Double> precios = new HashMap<>();
        File detalle = AppConfig.intOrdenCompraFile();
        if (detalle.exists()) {
            try (Workbook libro = cargarLibro(detalle)) {
                for (Row fila : obtenerHojaInventarios(libro)) {
                    if (fila.getRowNum() == 0) {
                        continue;
                    }
                    precios.put(leerCelda(fila, 0) + "|" + leerCelda(fila, 1),
                            numero(leerCelda(fila, 5)));
                }
            }
        }

        List<CompraProducto> resultado = new ArrayList<>();
        File recepciones = AppConfig.resolveBaseFile("REGISTRORECIBIR.xlsx");
        if (!recepciones.exists()) {
            return resultado;
        }
        try (Workbook libro = cargarLibro(recepciones)) {
            for (Row fila : obtenerHojaInventarios(libro)) {
                if (fila.getRowNum() == 0 || !codigo.equalsIgnoreCase(leerCelda(fila, 6))) {
                    continue;
                }
                String orden = leerCelda(fila, 0);
                double cantidad = numero(leerCelda(fila, 7));
                double precio = precios.getOrDefault(orden + "|" + codigo, 0d);
                resultado.add(new CompraProducto(
                        resolverNombreProveedor(leerCelda(fila, 1)), orden,
                        leerCelda(fila, 2), cantidad, precio, cantidad * precio));
            }
        }
        return resultado;
    }

    private Map<String, CompraProducto> resumirPorProveedor(List<CompraProducto> compras) {
        Map<String, CompraProducto> resumen = new LinkedHashMap<>();
        for (CompraProducto compra : compras) {
            CompraProducto actual = resumen.get(compra.proveedor);
            if (actual == null) {
                actual = compra;
            } else {
                boolean esMasReciente = fechaCompra(compra.fecha)
                        .isAfter(fechaCompra(actual.fecha));
                actual = new CompraProducto(actual.proveedor,
                        actual.ordenes + ", " + compra.ordenes,
                        esMasReciente ? compra.fecha : actual.fecha,
                        actual.cantidad + compra.cantidad,
                        esMasReciente ? compra.precio : actual.precio,
                        actual.total + compra.total);
            }
            resumen.put(compra.proveedor, actual);
        }
        return resumen;
    }

    private CompraProducto resumirCompras(List<CompraProducto> compras) {
        double cantidad = 0;
        double total = 0;
        for (CompraProducto compra : compras) {
            cantidad += compra.cantidad;
            total += compra.total;
        }
        return new CompraProducto("", "", "", cantidad, 0, total);
    }

    private String resolverNombreProveedor(String id) throws IOException {
        File archivo = AppConfig.proveedoresFile();
        if (!archivo.exists()) {
            return id;
        }
        try (Workbook libro = cargarLibro(archivo)) {
            for (Row fila : obtenerHojaInventarios(libro)) {
                if (fila.getRowNum() > 0 && id.equalsIgnoreCase(leerCelda(fila, 0))) {
                    return valorONa(leerCelda(fila, 1), id);
                }
            }
        }
        return valorONa(id, "Proveedor no identificado");
    }

    private java.time.LocalDate fechaCompra(String fecha) {
        try {
            return java.time.LocalDate.parse(fecha,
                    java.time.format.DateTimeFormatter.ofPattern("dd/MM/yyyy"));
        } catch (java.time.format.DateTimeParseException ex) {
            return java.time.LocalDate.MIN;
        }
    }

    private static final class CompraProducto {
        private final String proveedor;
        private final String ordenes;
        private final String fecha;
        private final double cantidad;
        private final double precio;
        private final double total;

        private CompraProducto(String proveedor, String ordenes, String fecha,
                double cantidad, double precio, double total) {
            this.proveedor = proveedor;
            this.ordenes = ordenes;
            this.fecha = fecha;
            this.cantidad = cantidad;
            this.precio = precio;
            this.total = total;
        }
    }

    private java.util.List<String[]> obtenerProductosSeleccionados() {
        java.util.List<String[]> productos = new java.util.ArrayList<>();
        for (int filaVista : tablaInventarioDashboard.getSelectedRows()) {
            int filaModelo = tablaInventarioDashboard.convertRowIndexToModel(filaVista);
            productos.add(new String[]{
                String.valueOf(modeloInventarioDashboard.getValueAt(filaModelo, 0)),
                String.valueOf(modeloInventarioDashboard.getValueAt(filaModelo, 1)),
                String.valueOf(modeloInventarioDashboard.getValueAt(filaModelo, 4)),
                String.valueOf(modeloInventarioDashboard.getValueAt(filaModelo, 5)),
                limpiarPrecio(String.valueOf(modeloInventarioDashboard.getValueAt(filaModelo, 7)))
            });
        }
        return productos;
    }

    private String limpiarPrecio(String precio) {
        return precio.replace("$", "").trim();
    }

    private void crearOrdenCompra(java.util.List<String[]> productos) {
        ORDENCOMPRA orden = new ORDENCOMPRA(productos);
        orden.setLocationRelativeTo(this);
        orden.setVisible(true);
    }

    private void agregarMovimientosRecepcion(javax.swing.table.DefaultTableModel modelo,
            String codigo) throws IOException {
        File archivo = AppConfig.resolveBaseFile("REGISTRORECIBIR.xlsx");
        if (!archivo.exists()) {
            return;
        }
        try (Workbook libro = cargarLibro(archivo)) {
            Sheet hoja = obtenerHojaInventarios(libro);
            for (int indice = 1; indice <= hoja.getLastRowNum(); indice++) {
                Row fila = hoja.getRow(indice);
                if (codigo == null || codigo.equalsIgnoreCase(leerCelda(fila, 6))) {
                    modelo.addRow(new Object[]{leerCelda(fila, 2), "Entrada",
                        leerCelda(fila, 0), valorONa(leerCelda(fila, 1)), leerCelda(fila, 7),
                        valorONa(leerCelda(fila, 5), "Usuario no identificado"),
                        "Recepción de mercancía"});
                }
            }
        }
    }

    private void agregarMovimientosEntradaManual(javax.swing.table.DefaultTableModel modelo,
            String codigo) throws IOException {
        agregarMovimientosManuales(modelo, codigo, AppConfig.resolveBaseFile("MOVIMIENTOSINVENTARIO.xlsx"),
                inventarioRepository);
    }

    static void agregarMovimientosManuales(javax.swing.table.DefaultTableModel modelo,
            String codigo, File archivo, InventarioRepository repository) throws IOException {
        agregarMovimientosManuales(modelo, codigo, archivo, repository, AppConfig.actividadesFile());
    }

    static void agregarMovimientosManuales(javax.swing.table.DefaultTableModel modelo,
            String codigo, File archivo, InventarioRepository repository, File archivoActividades)
            throws IOException {
        if (!archivo.exists()) {
            return;
        }
        Map<String, String> usuariosPorFolio = cargarUsuariosMovimientos(archivoActividades, repository);
        try (Workbook libro = repository.cargarLibro(archivo)) {
            Sheet hoja = repository.obtenerHojaInventarios(libro);
            for (int indice = 1; indice <= hoja.getLastRowNum(); indice++) {
                Row fila = hoja.getRow(indice);
                if (fila == null || (codigo != null
                        && !codigo.equalsIgnoreCase(repository.leerCelda(fila, 2)))) {
                    continue;
                }
                String folio = repository.leerCelda(fila, 0);
                boolean salida = folio.startsWith("SI");
                String usuario = repository.leerCelda(fila, 6);
                if (usuario.isBlank()) {
                    usuario = usuariosPorFolio.getOrDefault(folio, "Usuario no identificado");
                }
                String observaciones = repository.leerCelda(fila, 7);
                if (observaciones.isBlank()) {
                    observaciones = salida ? "Salida manual de inventario"
                            : "Entrada manual de inventario";
                }
                modelo.addRow(new Object[]{repository.leerCelda(fila, 1), salida ? "Salida" : "Entrada",
                    folio, "N/A", repository.leerCelda(fila, 4), usuario,
                    observaciones});
            }
        }
    }

    private static Map<String, String> cargarUsuariosMovimientos(File archivoActividades,
            InventarioRepository repository) throws IOException {
        Map<String, String> usuariosPorFolio = new HashMap<>();
        if (!archivoActividades.exists()) {
            return usuariosPorFolio;
        }
        try (Workbook libro = repository.cargarLibro(archivoActividades)) {
            Sheet hoja = repository.obtenerHojaInventarios(libro);
            for (int indice = 1; indice <= hoja.getLastRowNum(); indice++) {
                Row fila = hoja.getRow(indice);
                if (!"Inventarios".equalsIgnoreCase(repository.leerCelda(fila, 1))) {
                    continue;
                }
                String folio = repository.leerCelda(fila, 3);
                String usuario = repository.leerCelda(fila, 4);
                if (!folio.isBlank() && !usuario.isBlank()) {
                    usuariosPorFolio.put(folio, usuario);
                }
            }
        }
        return usuariosPorFolio;
    }

    private void agregarMovimientosArchivo(javax.swing.table.DefaultTableModel modelo,
            File archivo, String codigo, String tipo, String[] columnas) throws IOException {
        if (!archivo.exists()) {
            return;
        }
        try (Workbook libro = cargarLibro(archivo)) {
            Sheet hoja = obtenerHojaInventarios(libro);
            for (int indice = 1; indice <= hoja.getLastRowNum(); indice++) {
                Row fila = hoja.getRow(indice);
                if (codigo == null || codigo.equalsIgnoreCase(leerCelda(fila, 2))) {
                    modelo.addRow(new Object[]{leerCelda(fila, indiceColumna(hoja, columnas[0])),
                        tipo, leerCelda(fila, indiceColumna(hoja, columnas[1])), "N/A",
                        leerCelda(fila, indiceColumna(hoja, columnas[2])),
                        valorONa(leerCelda(fila, indiceColumna(hoja, columnas[3])),
                                "Usuario no identificado"),
                        leerCelda(fila, indiceColumna(hoja, columnas[4]))});
                }
            }
        }
    }

    private static String valorONa(String valor) {
        return valorONa(valor, "N/A");
    }

    private static String valorONa(String valor, String valorAlternativo) {
        return valor == null || valor.isBlank() ? valorAlternativo : valor;
    }

    private int indiceColumna(Sheet hoja, String encabezado) {
        Row fila = hoja.getRow(0);
        for (int indice = 0; indice < fila.getLastCellNum(); indice++) {
            if (encabezado.equalsIgnoreCase(leerCelda(fila, indice))) {
                return indice;
            }
        }
        return -1;
    }

    private void abrirAltaProducto() {
        mostrarFormularioProducto(null);
    }

    private void mostrarFormularioProducto(String codigoExistente) {
        ALTAPRODUCTO formulario = new ALTAPRODUCTO(this::mostrarDashboardInventario,
                codigoExistente);
        jPanel1.removeAll();
        jPanel1.add(formulario, java.awt.BorderLayout.CENTER);
        jPanel1.revalidate();
        jPanel1.repaint();
    }

    private void mostrarDashboardInventario() {
        cargarTablaInventarioDashboard();
        jPanel1.removeAll();
        jPanel1.add(panelDashboard, java.awt.BorderLayout.CENTER);
        jPanel1.revalidate();
        jPanel1.repaint();
    }

    private void cargarTablaInventarioDashboard() {
        if (modeloInventarioDashboard == null || actualizandoFiltrosInventario) {
            return;
        }
        java.util.List<String[]> productos = new java.util.ArrayList<>();
        java.util.Set<String> categorias = new java.util.TreeSet<>(String.CASE_INSENSITIVE_ORDER);
        java.util.Set<String> marcas = new java.util.TreeSet<>(String.CASE_INSENSITIVE_ORDER);
        int[] totales = {0, 0, 0};
        double[] valor = {0};
        try {
            File archivo = obtenerArchivoInventarios();
            if (archivo.exists()) {
                try (Workbook libro = cargarLibro(archivo)) {
                    Sheet hoja = obtenerHojaInventarios(libro);
                    for (int indice = 1; indice <= hoja.getLastRowNum(); indice++) {
                        Row fila = hoja.getRow(indice);
                        if (fila == null) {
                            continue;
                        }
                        String codigo = leerCelda(fila, 0);
                        if (codigo.isBlank()) {
                            continue;
                        }
                        String descripcion = leerCelda(fila, 1);
                        String categoria = leerCelda(fila, 6);
                        String marca = leerCelda(fila, 7);
                        String unidad = leerCelda(fila, 2);
                        String existencia = leerCelda(fila, 4);
                        String minimo = leerCelda(fila, 8);
                        String precio = leerCelda(fila, 3);
                        boolean activo = "1".equals(normalizarEstado(leerCelda(fila, 5)));
                        if (!activo) {
                            continue;
                        }
                        categorias.add(categoria);
                        marcas.add(marca);
                        double cantidad = numero(existencia);
                        double minimoNumero = numero(minimo);
                        double precioNumero = numero(precio);
                        String estado = cantidad <= 0 ? "Agotado"
                                : cantidad <= minimoNumero ? "Stock bajo" : "Disponible";
                        totales[0]++;
                        if (cantidad <= minimoNumero && cantidad > 0) {
                            totales[1]++;
                        }
                        if (cantidad <= 0) {
                            totales[2]++;
                        }
                        valor[0] += cantidad * precioNumero;
                        productos.add(new String[]{codigo, descripcion, categoria, marca, unidad,
                            existencia, minimo, precio, estado});
                    }
                }
            }
        } catch (IOException ex) {
            logger.log(java.util.logging.Level.WARNING, "No se pudo cargar el tablero de inventario.", ex);
        }
        actualizandoFiltrosInventario = true;
        actualizarOpcionesFiltro(filtroCategoriaInventario, categorias);
        actualizarOpcionesFiltro(filtroMarcaInventario, marcas);
        actualizandoFiltrosInventario = false;
        String texto = filtroInventario.getText().trim().toLowerCase(java.util.Locale.ROOT);
        String categoriaSeleccionada = String.valueOf(filtroCategoriaInventario.getSelectedItem());
        String marcaSeleccionada = String.valueOf(filtroMarcaInventario.getSelectedItem());
        String estadoSeleccionado = String.valueOf(filtroEstadoInventario.getSelectedItem());
        java.util.List<String[]> filtrados = new java.util.ArrayList<>();
        for (String[] producto : productos) {
            boolean coincideTexto = texto.isBlank()
                    || String.join(" ", producto).toLowerCase(java.util.Locale.ROOT).contains(texto);
            boolean coincideCategoria = "Todas".equals(categoriaSeleccionada)
                    || categoriaSeleccionada.equals(producto[2]);
            boolean coincideMarca = "Todas".equals(marcaSeleccionada)
                    || marcaSeleccionada.equals(producto[3]);
            boolean coincideEstado = "Todos".equals(estadoSeleccionado)
                    || estadoSeleccionado.equals(producto[8]);
            if (coincideTexto && coincideCategoria && coincideMarca && coincideEstado) {
                filtrados.add(producto);
            }
        }
        modeloInventarioDashboard.setRowCount(0);
        for (String[] producto : filtrados) {
            modeloInventarioDashboard.addRow(new Object[]{producto[0], producto[1], producto[2],
                producto[3], producto[4], producto[5], producto[6], "$ " + producto[7], producto[8], "ACCIONES"});
        }
        totalProductosDashboard.setText(String.valueOf(totales[0]));
        stockBajoDashboard.setText(String.valueOf(totales[1]));
        sinExistenciaDashboard.setText(String.valueOf(totales[2]));
        valorInventarioDashboard.setText(String.format(java.util.Locale.ROOT, "$ %,.2f", valor[0]));
    }

    private void actualizarOpcionesFiltro(javax.swing.JComboBox<String> combo,
            java.util.Set<String> valores) {
        String seleccionado = String.valueOf(combo.getSelectedItem());
        combo.removeAllItems();
        combo.addItem(combo == filtroEstadoInventario ? "Todos" : "Todas");
        for (String valor : valores) {
            if (!valor.isBlank()) {
                combo.addItem(valor);
            }
        }
        combo.setSelectedItem(seleccionado);
        if (combo.getSelectedIndex() < 0) {
            combo.setSelectedIndex(0);
        }
    }

    private double numero(String valor) {
        try {
            return Double.parseDouble(valor.replace(",", "").replace("$", "").trim());
        } catch (NumberFormatException ex) {
            return 0;
        }
    }

    private void exportarInventarioDashboard() {
        javax.swing.JFileChooser selector = new javax.swing.JFileChooser();
        selector.setSelectedFile(new File("inventario_productos.csv"));
        if (selector.showSaveDialog(this) != javax.swing.JFileChooser.APPROVE_OPTION) {
            return;
        }
        File destino = selector.getSelectedFile();
        try (java.io.BufferedWriter escritor = java.nio.file.Files.newBufferedWriter(
                destino.toPath(), java.nio.charset.StandardCharsets.UTF_8)) {
            for (int columna = 0; columna < modeloInventarioDashboard.getColumnCount() - 1; columna++) {
                if (columna > 0) {
                    escritor.write(",");
                }
                escritor.write("\"" + modeloInventarioDashboard.getColumnName(columna) + "\"");
            }
            escritor.newLine();
            for (int fila = 0; fila < modeloInventarioDashboard.getRowCount(); fila++) {
                for (int columna = 0; columna < modeloInventarioDashboard.getColumnCount() - 1; columna++) {
                    if (columna > 0) {
                        escritor.write(",");
                    }
                    String dato = String.valueOf(modeloInventarioDashboard.getValueAt(fila, columna))
                            .replace("\"", "\"\"");
                    escritor.write("\"" + dato + "\"");
                }
                escritor.newLine();
            }
            JOptionPane.showMessageDialog(this, "Inventario exportado correctamente.");
        } catch (IOException ex) {
            mostrarError("No se pudo exportar el inventario.", ex);
        }
    }

    private void desactivarProducto(String codigo) {
        int confirmacion = JOptionPane.showConfirmDialog(this,
                "¿Deseas desactivar el producto " + codigo + "?",
                "Confirmar cambio de estado", JOptionPane.YES_NO_OPTION);
        if (confirmacion != JOptionPane.YES_OPTION) {
            return;
        }
        try {
            File archivo = obtenerArchivoInventarios();
            try (Workbook libro = cargarLibro(archivo)) {
                Sheet hoja = obtenerHojaInventarios(libro);
                int filaIndice = buscarFilaPorCodigo(hoja, codigo);
                if (filaIndice < 0) {
                    throw new IOException("El producto ya no existe.");
                }
                escribirCelda(hoja.getRow(filaIndice), 5, "0");
                guardarLibro(libro, archivo);
            }
            JOptionPane.showMessageDialog(this, "Producto desactivado correctamente.");
        } catch (IOException ex) {
            mostrarError("No se pudo desactivar el producto.", ex);
        }
    }

    private void asegurarArchivoInventarios() {
        try {
            inventarioRepository.asegurarArchivoInventarios();
        } catch (IllegalStateException ex) {
            mostrarError("No se pudo preparar el archivo de inventarios.", ex);
        }
    }//asegurarArchivoInventarios

    private int buscarFilaPorCodigo(Sheet hoja, String codigo) {
        for (int fila = 1; fila <= hoja.getLastRowNum(); fila++) {
            Row row = hoja.getRow(fila);
            if (row == null) {
                continue;
            }
            if (codigo.equalsIgnoreCase(leerCelda(row, 0))) {
                return fila;
            }
        }
        return -1;
    }//buscarFilaPorCodigo

    private Sheet obtenerHojaInventarios(Workbook libro) {
        return inventarioRepository.obtenerHojaInventarios(libro);
    }//obtenerHojaInventarios

    private Workbook cargarLibro(File archivo) throws IOException {
        return inventarioRepository.cargarLibro(archivo);
    }//cargarLibro

    private void guardarLibro(Workbook libro, File archivo) throws IOException {
        inventarioRepository.guardarLibro(libro, archivo);
    }//guardarLibro

    private File obtenerArchivoInventarios() {
        return inventarioRepository.obtenerArchivoInventarios();
    }//obtenerArchivoInventarios

    private String leerCelda(Row fila, int columna) {
        return inventarioRepository.leerCelda(fila, columna);
    }//leerCelda

    private void escribirCelda(Row fila, int columna, String valor) {
        inventarioRepository.escribirCelda(fila, columna, valor);
    }//escribirCelda

    private String normalizarEstado(String valor) {
        return InventarioService.normalizarEstado(valor);
    }//normalizarEstado

    private void mostrarError(String mensajeUsuario, Exception ex) {
        logger.log(java.util.logging.Level.SEVERE, mensajeUsuario, ex);
        JOptionPane.showMessageDialog(this, mensajeUsuario + "\nDetalle t\u00e9cnico: " + ex.getMessage());
    }//mostrarError

    private static final class BordeRedondeado extends javax.swing.border.AbstractBorder {
        private final int radio;
        private final java.awt.Color color;
        private final float grosor;

        BordeRedondeado(int radio, java.awt.Color color, float grosor) {
            this.radio = radio;
            this.color = color;
            this.grosor = grosor;
        }

        @Override
        public void paintBorder(java.awt.Component c, java.awt.Graphics g, int x, int y, int w, int h) {
            if (color == null) {
                return;
            }
            java.awt.Graphics2D g2 = (java.awt.Graphics2D) g.create();
            g2.setRenderingHint(java.awt.RenderingHints.KEY_ANTIALIASING,
                    java.awt.RenderingHints.VALUE_ANTIALIAS_ON);
            g2.setColor(color);
            g2.setStroke(new java.awt.BasicStroke(grosor));
            int mitad = Math.round(grosor / 2);
            int grosorEntero = Math.round(grosor);
            g2.drawRoundRect(x + mitad, y + mitad, w - grosorEntero - 1, h - grosorEntero - 1, radio, radio);
            g2.dispose();
        }

        @Override
        public java.awt.Insets getBorderInsets(java.awt.Component c) {
            return new java.awt.Insets(2, 2, 2, 2);
        }

        @Override
        public boolean isBorderOpaque() {
            return false;
        }
    }

    @FunctionalInterface
    private interface DibujoIcono {
        void dibujar(java.awt.Graphics2D g2, int tamano);
    }

    private static final class VectorIcon implements javax.swing.Icon {
        private final int tamano;
        private final java.awt.Color color;
        private final DibujoIcono dibujo;

        VectorIcon(int tamano, java.awt.Color color, DibujoIcono dibujo) {
            this.tamano = tamano;
            this.color = color;
            this.dibujo = dibujo;
        }

        @Override
        public void paintIcon(java.awt.Component c, java.awt.Graphics g, int x, int y) {
            java.awt.Graphics2D g2 = (java.awt.Graphics2D) g.create();
            g2.translate(x, y);
            g2.setRenderingHint(java.awt.RenderingHints.KEY_ANTIALIASING,
                    java.awt.RenderingHints.VALUE_ANTIALIAS_ON);
            g2.setColor(color);
            g2.setStroke(new java.awt.BasicStroke(1.6f,
                    java.awt.BasicStroke.CAP_ROUND, java.awt.BasicStroke.JOIN_ROUND));
            dibujo.dibujar(g2, tamano);
            g2.dispose();
        }

        @Override
        public int getIconWidth() {
            return tamano;
        }

        @Override
        public int getIconHeight() {
            return tamano;
        }
    }

    // ===================== Iconos vectoriales (Java2D) =====================
    private static javax.swing.Icon iconoCaja(java.awt.Color color) {
        return new VectorIcon(18, color, (g2, t) -> {
            g2.drawRect(2, 5, t - 4, t - 7);
            g2.drawLine(2, 5, t / 2, 1);
            g2.drawLine(t - 2, 5, t / 2, 1);
            g2.drawLine(t / 2, 1, t / 2, t - 2);
        });
    }//iconoCaja

    private static javax.swing.Icon iconoOjo(java.awt.Color color) {
        return new VectorIcon(16, color, (g2, t) -> {
            g2.drawOval(1, 4, t - 2, t - 8);
            g2.fillOval(t / 2 - 2, t / 2 - 2, 4, 4);
        });
    }

    private static javax.swing.Icon iconoAdvertencia(java.awt.Color color) {
        return new VectorIcon(18, color, (g2, t) -> {
            java.awt.Polygon triangulo = new java.awt.Polygon(
                    new int[]{t / 2, 1, t - 2, t - 2, 2, t - 2},
                    new int[]{1, t - 2, t - 2}, 3);
            g2.drawPolygon(triangulo);
            g2.drawLine(t / 2, 5, t / 2, t - 6);
            g2.drawLine(t / 2, t - 4, t / 2, t - 3);
        });
    }

    private static javax.swing.Icon iconoMonedas(java.awt.Color color) {
        return new VectorIcon(18, color, (g2, t) -> {
            g2.drawOval(2, 7, t - 6, 8);
            g2.drawOval(5, 3, t - 6, 8);
            g2.drawLine(2, 11, 2, 15);
            g2.drawLine(5, 7, 5, 11);
        });
    }

    private static javax.swing.Icon iconoCamion(java.awt.Color color) {
        return new VectorIcon(18, color, (g2, t) -> {
            g2.drawRect(1, 5, 9, 7);
            g2.drawRect(10, 8, 6, 4);
            g2.drawOval(3, t - 4, 3, 3);
            g2.drawOval(11, t - 4, 3, 3);
        });
    }//iconoCamion

    private static javax.swing.Icon iconoLimpiar(java.awt.Color color) {
        return new VectorIcon(16, color, (g2, t) -> {
            g2.drawLine(2, t - 2, t - 6, 4);
            g2.drawRect(t - 8, 2, 6, 6);
            g2.drawLine(2, t - 2, t - 2, t - 2);
        });
    }//iconoLimpiar

    private static javax.swing.Icon iconoGuardar(java.awt.Color color) {
        return new VectorIcon(16, color, (g2, t) -> {
            g2.drawRoundRect(1, 1, t - 2, t - 2, 2, 2);
            g2.drawRect(4, 1, t - 8, 5);
            g2.drawRect(4, t - 6, t - 8, 5);
        });
    }//iconoGuardar

    private static javax.swing.Icon iconoBasura(java.awt.Color color) {
        return new VectorIcon(16, color, (g2, t) -> {
            g2.drawLine(3, 4, t - 3, 4);
            g2.drawRect(4, 4, t - 8, t - 5);
            g2.drawLine(6, 1, t - 6, 1);
            g2.drawLine(6, 7, 6, t - 4);
            g2.drawLine(t / 2, 7, t / 2, t - 4);
            g2.drawLine(t - 6, 7, t - 6, t - 4);
        });
    }//iconoBasura

    private static javax.swing.Icon iconoMas(java.awt.Color color) {
        return new VectorIcon(14, color, (g2, t) -> {
            g2.drawLine(t / 2, 1, t / 2, t - 1);
            g2.drawLine(1, t / 2, t - 1, t / 2);
        });
    }

    private static javax.swing.Icon iconoEditar(java.awt.Color color) {
        return new VectorIcon(15, color, (g2, t) -> {
            java.awt.geom.GeneralPath lapiz = new java.awt.geom.GeneralPath();
            lapiz.moveTo(3, t - 2);
            lapiz.lineTo(2, t - 4);
            lapiz.lineTo(t - 5, 2);
            lapiz.lineTo(t - 2, 5);
            lapiz.lineTo(5, t - 1);
            lapiz.closePath();
            g2.draw(lapiz);
        });
    }//iconoEditar

}
