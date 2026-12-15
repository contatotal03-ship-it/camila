import os
from PyQt6.QtWidgets import (  # type: ignore
    QWidget, QVBoxLayout, QHBoxLayout, QPushButton, QLabel,
    QLineEdit, QTextEdit, QFileDialog, QMessageBox, QFrame,
    QGraphicsDropShadowEffect, QDialog, QListWidget, QGroupBox,
    QTableWidget, QTableWidgetItem, QHeaderView, QProgressBar,
    QComboBox, QCheckBox, QTabWidget, QInputDialog
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QSize  # type: ignore
from PyQt6.QtGui import QFont, QColor  # type: ignore

try:
    from core.vendedores_logic import (  # type: ignore
        procesar_dashboard_vendedores,
        procesar_dashboard_nc_asiento,
        procesar_informe_ventas_asiento,
        procesar_informe_solo_balance,
        procesar_comparativo_multi_mes,
        auto_detectar_meses_en_carpeta,
        extraer_metricas_periodo,
        extraer_cuentas_raw_trial_balance,
        analizar_cuentas_balance_preview,
        REGLAS_BALANCE_OPCIONES,
        REGLAS_BALANCE_LABELS,
        _leer_excel_inteligente,
        cargar_config_vendedores,
        guardar_config_vendedores
    )
except ImportError:
    import sys
    sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    from core.vendedores_logic import (  # type: ignore
        procesar_dashboard_vendedores,
        procesar_dashboard_nc_asiento,
        procesar_informe_ventas_asiento,
        procesar_informe_solo_balance,
        procesar_comparativo_multi_mes,
        auto_detectar_meses_en_carpeta,
        extraer_metricas_periodo,
        extraer_cuentas_raw_trial_balance,
        analizar_cuentas_balance_preview,
        REGLAS_BALANCE_OPCIONES,
        REGLAS_BALANCE_LABELS,
        _leer_excel_inteligente,
        cargar_config_vendedores,
        guardar_config_vendedores
    )


CARD_STYLE = (
    "QFrame {"
    "  background-color: #111d29;"
    "  border: 1px solid #1a2736;"
    "  border-radius: 12px;"
    "  padding: 0px;"
    "}"
)

SECTION_HEADER_STYLE = (
    "color: #4fc3f7;"
    "font-size: 11px;"
    "font-weight: 700;"
    "letter-spacing: 2px;"
    "text-transform: uppercase;"
    "padding: 0px;"
    "margin-bottom: 2px;"
)

FILE_ICON_STYLE = (
    "color: #1976d2;"
    "font-size: 20px;"
    "padding: 0px;"
)

STATUS_DOT_GREEN = (
    "display: inline-block;"
    "width: 8px; height: 8px;"
    "border-radius: 4px;"
    "background-color: #4caf50;"
)

INFO_STYLE = (
    "color: #4a6572;"
    "font-size: 11px;"
    "font-style: italic;"
)

PLACEHOLDER_STYLE = (
    "color: #2d4050;"
    "font-size: 12px;"
)


class ConfigVendedoresDialog(QDialog):
    """Diálogo modal para configurar qué vendedores pertenecen a Repuestos y a Vehículos Jaime en tiempo real."""
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Configuración de Reglas (Vendedores y Cuentas de Gastos)")
        self.setMinimumSize(1020, 560)
        self.setStyleSheet("""
            QDialog {
                background-color: #0b131b;
                color: #e2e8f0;
            }
            QGroupBox {
                border: 1px solid #1e293b;
                border-radius: 8px;
                margin-top: 14px;
                font-weight: bold;
                color: #38bdf8;
                padding: 10px;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 12px;
                padding: 0 4px;
            }
            QListWidget {
                background-color: #111d29;
                border: 1px solid #1e293b;
                border-radius: 6px;
                color: #f1f5f9;
                font-size: 12px;
                padding: 4px;
            }
            QListWidget::item {
                padding: 6px;
                border-radius: 4px;
            }
            QListWidget::item:selected {
                background-color: #0284c7;
                color: #ffffff;
            }
            QLineEdit {
                background-color: #111d29;
                border: 1px solid #334155;
                border-radius: 6px;
                color: #ffffff;
                padding: 6px 10px;
                font-size: 12px;
            }
            QLineEdit:focus {
                border: 1px solid #38bdf8;
            }
            QPushButton {
                background-color: #1e293b;
                border: 1px solid #334155;
                color: #e2e8f0;
                border-radius: 6px;
                padding: 6px 14px;
                font-size: 12px;
                font-weight: 600;
            }
            QPushButton:hover {
                background-color: #334155;
                color: #38bdf8;
            }
            QPushButton#btnGuardar {
                background-color: #059669;
                border: 1px solid #10b981;
                color: #ffffff;
                font-weight: bold;
            }
            QPushButton#btnGuardar:hover {
                background-color: #10b981;
            }
            QPushButton#btnEliminar {
                background-color: #450a0a;
                border: 1px solid #991b1b;
                color: #fca5a5;
            }
            QPushButton#btnEliminar:hover {
                background-color: #991b1b;
                color: #ffffff;
            }
        """)
        self.init_ui()
        self.cargar_datos()

    def init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 20, 22, 20)
        layout.setSpacing(14)

        header_lbl = QLabel("⚙️ Reglas de Clasificación (Vendedores, Gastos y Cuentas del Balance)")
        header_lbl.setStyleSheet("font-size: 15px; font-weight: bold; color: #38bdf8;")
        sub_lbl = QLabel(
            "Configura qué vendedores se agrupan en REPUESTOS o VEHÍCULOS JAIME, qué cuentas PUC (Clase 5) se excluyen de Gastos CC,\n"
            "y qué cuentas del Balance (ej. 42354001, 42957101, 41*, 5*, 61*) se agregan, quitan o reasignan en los cálculos."
        )
        sub_lbl.setStyleSheet("color: #94a3b8; font-size: 12px;")
        sub_lbl.setWordWrap(True)
        layout.addWidget(header_lbl)
        layout.addWidget(sub_lbl)

        tabs = QTabWidget()
        tabs.setStyleSheet(
            "QTabWidget::pane { border: 1px solid #1e3246; border-radius: 8px; background: #0d1620; }"
            "QTabBar::tab { background: #132232; color: #94a3b8; padding: 8px 16px; border-top-left-radius: 6px; border-top-right-radius: 6px; margin-right: 4px; font-weight: 600; }"
            "QTabBar::tab:selected { background: #1e3a5f; color: #ffffff; }"
        )

        # TAB 1: Vendedores y Gastos Excluidos (estructura original 100% intacta)
        tab1 = QWidget()
        tab1_layout = QVBoxLayout(tab1)
        tab1_layout.setContentsMargins(12, 12, 12, 12)

        cols_layout = QHBoxLayout()
        cols_layout.setSpacing(16)

        # Columna 1: REPUESTOS
        grp_rep = QGroupBox("🛠️ Vendedores de REPUESTOS")
        rep_layout = QVBoxLayout(grp_rep)
        self.list_rep = QListWidget()
        rep_layout.addWidget(self.list_rep)

        add_rep_layout = QHBoxLayout()
        self.txt_rep = QLineEdit()
        self.txt_rep.setPlaceholderText("Nombre del vendedor...")
        btn_add_rep = QPushButton("➕ Agregar")
        btn_add_rep.clicked.connect(self.agregar_repuesto)
        self.txt_rep.returnPressed.connect(self.agregar_repuesto)
        add_rep_layout.addWidget(self.txt_rep)
        add_rep_layout.addWidget(btn_add_rep)
        rep_layout.addLayout(add_rep_layout)

        btn_del_rep = QPushButton("🗑️ Eliminar Seleccionado")
        btn_del_rep.setObjectName("btnEliminar")
        btn_del_rep.clicked.connect(lambda: self.eliminar_item(self.list_rep))
        rep_layout.addWidget(btn_del_rep)
        cols_layout.addWidget(grp_rep)

        # Columna 2: VEHÍCULOS JAIME
        grp_jaime = QGroupBox("🚗 Vendedores VEHÍCULOS JAIME")
        jaime_layout = QVBoxLayout(grp_jaime)
        self.list_jaime = QListWidget()
        jaime_layout.addWidget(self.list_jaime)

        add_jaime_layout = QHBoxLayout()
        self.txt_jaime = QLineEdit()
        self.txt_jaime.setPlaceholderText("Nombre del vendedor...")
        btn_add_jaime = QPushButton("➕ Agregar")
        btn_add_jaime.clicked.connect(self.agregar_jaime)
        self.txt_jaime.returnPressed.connect(self.agregar_jaime)
        add_jaime_layout.addWidget(self.txt_jaime)
        add_jaime_layout.addWidget(btn_add_jaime)
        jaime_layout.addLayout(add_jaime_layout)

        btn_del_jaime = QPushButton("🗑️ Eliminar Seleccionado")
        btn_del_jaime.setObjectName("btnEliminar")
        btn_del_jaime.clicked.connect(lambda: self.eliminar_item(self.list_jaime))
        jaime_layout.addWidget(btn_del_jaime)
        cols_layout.addWidget(grp_jaime)

        # Columna 3: CUENTAS EXCLUIDAS DE GASTOS
        grp_gastos = QGroupBox("🚫 Excluir de 'Gastos por CC'")
        gastos_layout = QVBoxLayout(grp_gastos)
        self.list_gastos = QListWidget()
        gastos_layout.addWidget(self.list_gastos)

        add_gastos_layout = QHBoxLayout()
        self.txt_gastos = QLineEdit()
        self.txt_gastos.setPlaceholderText("Cuenta PUC (ej: 53152001)...")
        btn_add_gastos = QPushButton("➕ Agregar")
        btn_add_gastos.clicked.connect(self.agregar_cuenta_gasto)
        self.txt_gastos.returnPressed.connect(self.agregar_cuenta_gasto)
        add_gastos_layout.addWidget(self.txt_gastos)
        add_gastos_layout.addWidget(btn_add_gastos)
        gastos_layout.addLayout(add_gastos_layout)

        btn_del_gastos = QPushButton("🗑️ Eliminar Seleccionado")
        btn_del_gastos.setObjectName("btnEliminar")
        btn_del_gastos.clicked.connect(lambda: self.eliminar_item(self.list_gastos))
        gastos_layout.addWidget(btn_del_gastos)
        cols_layout.addWidget(grp_gastos)

        tab1_layout.addLayout(cols_layout)
        tabs.addTab(tab1, "👥 Vendedores y Gastos Excluidos")

        # TAB 2: Reglas de Cuentas del Balance (agregar/quitar/reasignar cuentas en cálculos)
        tab2 = QWidget()
        tab2_layout = QVBoxLayout(tab2)
        tab2_layout.setContentsMargins(14, 14, 14, 14)
        tab2_layout.setSpacing(10)

        lbl_t2 = QLabel(
            "📌 Aquí puedes agregar, quitar o reasignar cualquier cuenta PUC del Balance (por ejemplo 42354001 -> Otros Ingresos (+), "
            "42957101 -> Otros Ingresos (+), o Excluir una cuenta). Si no hay reglas aquí, todo corre en modo Auto (original)."
        )
        lbl_t2.setStyleSheet("color: #94a3b8; font-size: 11px;")
        lbl_t2.setWordWrap(True)
        tab2_layout.addWidget(lbl_t2)

        add_reg_row = QHBoxLayout()
        add_reg_row.setSpacing(8)
        self.txt_cta_regla = QLineEdit()
        self.txt_cta_regla.setPlaceholderText("Cuenta PUC (ej: 42354001)...")
        self.txt_cta_regla.setMaximumWidth(220)
        self.cmb_cta_regla = QComboBox()
        for r_code, r_lbl in REGLAS_BALANCE_OPCIONES:
            if r_code != "AUTO":
                self.cmb_cta_regla.addItem(r_lbl, r_code)
        self.cmb_cta_regla.setStyleSheet(
            "QComboBox { background-color: #0b121b; border: 1px solid #263a4f; border-radius: 6px; padding: 6px 10px; color: #f8fafc; }"
            "QComboBox QAbstractItemView { background-color: #0f172a; color: #f8fafc; selection-background-color: #0284c7; }"
        )
        btn_add_regla = QPushButton("➕ Agregar / Actualizar Regla")
        btn_add_regla.clicked.connect(self.agregar_regla_balance)
        self.txt_cta_regla.returnPressed.connect(self.agregar_regla_balance)

        btn_del_regla = QPushButton("🗑️ Quitar Seleccionada")
        btn_del_regla.setObjectName("btnEliminar")
        btn_del_regla.clicked.connect(self.eliminar_regla_balance)

        add_reg_row.addWidget(self.txt_cta_regla)
        add_reg_row.addWidget(self.cmb_cta_regla, 1)
        add_reg_row.addWidget(btn_add_regla)
        add_reg_row.addWidget(btn_del_regla)
        tab2_layout.addLayout(add_reg_row)

        self.tbl_reglas_bal = QTableWidget(0, 2)
        self.tbl_reglas_bal.setHorizontalHeaderLabels(["Cuenta PUC", "Acción / Rubro en Cálculo"])
        self.tbl_reglas_bal.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl_reglas_bal.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.tbl_reglas_bal.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.tbl_reglas_bal.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.tbl_reglas_bal.setStyleSheet(
            "QTableWidget { background-color: #0b121b; border: 1px solid #1e3246; border-radius: 6px; gridline-color: #1e293b; color: #e2e8f0; }"
            "QHeaderView::section { background-color: #132232; color: #38bdf8; padding: 6px; border: none; font-weight: bold; }"
        )
        tab2_layout.addWidget(self.tbl_reglas_bal)
        tabs.addTab(tab2, "🧾 Reglas de Cuentas del Balance")

        layout.addWidget(tabs)

        # Botonera Inferior
        bottom_layout = QHBoxLayout()
        btn_reset = QPushButton("🔄 Restaurar Predeterminados")
        btn_reset.setToolTip("Restaurar lista por defecto (Mailyn y Liliana en Repuestos; Jaime Orozco en Vehículos Jaime; 53152001 en Gastos Excluidos; Reglas Balance en Auto)")
        btn_reset.clicked.connect(self.restaurar_defaults)
        bottom_layout.addWidget(btn_reset)

        bottom_layout.addStretch()

        btn_cancelar = QPushButton("Cancelar")
        btn_cancelar.clicked.connect(self.reject)
        bottom_layout.addWidget(btn_cancelar)

        btn_guardar = QPushButton("💾 Guardar y Aplicar")
        btn_guardar.setObjectName("btnGuardar")
        btn_guardar.clicked.connect(self.guardar)
        bottom_layout.addWidget(btn_guardar)

        layout.addLayout(bottom_layout)

    def cargar_datos(self):
        cfg = cargar_config_vendedores()
        self.list_rep.clear()
        for v in cfg.get("vendedores_repuestos", []):
            self.list_rep.addItem(v.strip().upper())

        self.list_jaime.clear()
        for v in cfg.get("vendedores_vehiculos_jaime", []):
            self.list_jaime.addItem(v.strip().upper())

        self.list_gastos.clear()
        for c in cfg.get("cuentas_excluidas_gastos", ["53152001"]):
            self.list_gastos.addItem(str(c).strip())

        self._reglas_bal_map = dict(cfg.get("reglas_cuentas_balance", {}))
        self._refrescar_tabla_reglas_bal()

    def _refrescar_tabla_reglas_bal(self):
        self.tbl_reglas_bal.setRowCount(0)
        for cta, r_code in sorted(self._reglas_bal_map.items()):
            row = self.tbl_reglas_bal.rowCount()
            self.tbl_reglas_bal.insertRow(row)
            it_c = QTableWidgetItem(cta)
            it_c.setFont(QFont("Consolas", 10, QFont.Weight.Bold))
            it_r = QTableWidgetItem(REGLAS_BALANCE_LABELS.get(r_code, r_code))
            it_r.setData(Qt.ItemDataRole.UserRole, r_code)
            self.tbl_reglas_bal.setItem(row, 0, it_c)
            self.tbl_reglas_bal.setItem(row, 1, it_r)

    def agregar_regla_balance(self):
        cta = self.txt_cta_regla.text().strip()
        if not cta:
            return
        r_code = self.cmb_cta_regla.currentData()
        if cta == "53052001" and r_code == "EXCLUIR":
            QMessageBox.warning(
                self, "Cuenta Protegida",
                "La cuenta 53052001 (Intereses de Deuda) es indispensable para el Estado de Resultados y no puede excluirse."
            )
            return
        self._reglas_bal_map[cta] = r_code
        self.txt_cta_regla.clear()
        self._refrescar_tabla_reglas_bal()

    def eliminar_regla_balance(self):
        rows = sorted({idx.row() for idx in self.tbl_reglas_bal.selectedIndexes()}, reverse=True)
        for r in rows:
            it = self.tbl_reglas_bal.item(r, 0)
            if it:
                self._reglas_bal_map.pop(it.text().strip(), None)
        self._refrescar_tabla_reglas_bal()

    def agregar_repuesto(self):
        nom = self.txt_rep.text().strip().upper()
        if nom:
            items = [self.list_rep.item(i).text() for i in range(self.list_rep.count())]
            if nom not in items:
                self.list_rep.addItem(nom)
            self.txt_rep.clear()

    def agregar_jaime(self):
        nom = self.txt_jaime.text().strip().upper()
        if nom:
            items = [self.list_jaime.item(i).text() for i in range(self.list_jaime.count())]
            if nom not in items:
                self.list_jaime.addItem(nom)
            self.txt_jaime.clear()

    def agregar_cuenta_gasto(self):
        c_code = self.txt_gastos.text().strip()
        if c_code:
            if c_code == "53052001":
                QMessageBox.warning(
                    self, "Cuenta Protegida",
                    "La cuenta 53052001 (Intereses de Deuda) es indispensable para el cálculo del Estado de Resultados y no puede ser excluida."
                )
                return
            items = [self.list_gastos.item(i).text().strip() for i in range(self.list_gastos.count())]
            if c_code not in items:
                self.list_gastos.addItem(c_code)
            self.txt_gastos.clear()

    def eliminar_item(self, list_widget):
        for item in list_widget.selectedItems():
            list_widget.takeItem(list_widget.row(item))

    def restaurar_defaults(self):
        res = QMessageBox.question(
            self, "Confirmar restauración",
            "¿Desea restaurar los valores predeterminados?\n\n"
            "• Repuestos: MAILYN YORGELY CONTRERAS CARDENAS, LILIANA DEL PILAR MENDOZA GUEVARA\n"
            "• Vehículos Jaime: JAIME EDUARDO  OROZCO CHAVARRO\n"
            "• Cuentas Excluidas: 53152001\n"
            "• Reglas de Cuentas del Balance: Todas en Auto (lógica original)",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if res == QMessageBox.StandardButton.Yes:
            self.list_rep.clear()
            self.list_rep.addItem("MAILYN YORGELY CONTRERAS CARDENAS")
            self.list_rep.addItem("LILIANA DEL PILAR MENDOZA GUEVARA")

            self.list_jaime.clear()
            self.list_jaime.addItem("JAIME EDUARDO  OROZCO CHAVARRO")

            self.list_gastos.clear()
            self.list_gastos.addItem("53152001")

            self._reglas_bal_map = {}
            self._refrescar_tabla_reglas_bal()

    def guardar(self):
        reps = [self.list_rep.item(i).text().strip().upper() for i in range(self.list_rep.count()) if self.list_rep.item(i).text().strip()]
        jaimes = [self.list_jaime.item(i).text().strip().upper() for i in range(self.list_jaime.count()) if self.list_jaime.item(i).text().strip()]
        c_gastos = [self.list_gastos.item(i).text().strip() for i in range(self.list_gastos.count()) if self.list_gastos.item(i).text().strip()]

        nueva_cfg = {
            "vendedores_repuestos": reps,
            "vendedores_vehiculos_jaime": jaimes,
            "cuentas_excluidas_gastos": c_gastos,
            "reglas_cuentas_balance": dict(self._reglas_bal_map)
        }
        if guardar_config_vendedores(nueva_cfg):
            QMessageBox.information(
                self, "Configuración Guardada",
                "Las reglas de vendedores, cuentas excluidas de gastos y cuentas del Balance se han guardado y aplicado correctamente."
            )
            self.accept()
        else:
            QMessageBox.warning(self, "Error", "No se pudo guardar la configuración.")


class VistaPreviaBalanceDialog(QDialog):
    """
    Vista Previa Interactiva en Tiempo Real ANTES de generar el Excel.
    Permite revisar qué cuentas entran en cada cálculo (ej. 42354001, 42957101, 53152001, 61*),
    activar/desactivar o cambiar el rubro de cualquier cuenta viendo el recálculo al instante,
    inspeccionar terceros de cada cuenta y confirmar para generar el Excel sin tener que repetir procesos.
    """
    def __init__(self, cuentas_raw, nombre_archivo="", modo_confirmacion=False, titulo_accion="Generar Excel", parent=None):
        super().__init__(parent)
        self.cuentas_raw = cuentas_raw or {}
        self.nombre_archivo = nombre_archivo
        self.modo_confirmacion = modo_confirmacion
        self.titulo_accion = titulo_accion
        self._bloqueando_eventos = False

        cfg = cargar_config_vendedores()
        self.reglas_trabajo = dict(cfg.get("reglas_cuentas_balance", {}))
        self.excl_gastos_trabajo = list(cfg.get("cuentas_excluidas_gastos", ["53152001"]))
        self.ultimo_analisis = None
        self._filas_filtradas = []

        self.setWindowTitle(
            f"👁️ Vista Previa en Tiempo Real — {os.path.basename(nombre_archivo) if nombre_archivo else 'Balance Odoo'}"
        )
        self.setMinimumSize(1240, 740)
        self.setStyleSheet("""
            QDialog {
                background-color: #0d1620;
                color: #e2e8f0;
                font-family: 'Segoe UI';
            }
            QLineEdit, QComboBox {
                background-color: #0b121b;
                border: 1px solid #263a4f;
                border-radius: 6px;
                padding: 6px 10px;
                color: #f8fafc;
                font-size: 12px;
            }
            QLineEdit:focus, QComboBox:focus { border: 1px solid #38bdf8; }
            QComboBox QAbstractItemView {
                background-color: #0f172a;
                color: #f8fafc;
                selection-background-color: #0284c7;
            }
            QTableWidget {
                background-color: #0b121b;
                border: 1px solid #1e3246;
                border-radius: 8px;
                gridline-color: #162436;
                color: #e2e8f0;
                font-size: 12px;
                alternate-background-color: #0f1a28;
            }
            QTableWidget::item:selected {
                background-color: #1e3a5f;
                color: #ffffff;
            }
            QHeaderView::section {
                background-color: #132232;
                color: #38bdf8;
                padding: 7px 6px;
                border: none;
                border-bottom: 1px solid #1e3246;
                font-weight: bold;
                font-size: 11px;
            }
            QPushButton {
                background-color: #1e293b;
                color: #e2e8f0;
                border: 1px solid #334155;
                border-radius: 6px;
                padding: 7px 14px;
                font-weight: 600;
                font-size: 12px;
            }
            QPushButton:hover { background-color: #334155; }
            QPushButton#btnConfirmar {
                background-color: #059669;
                border: 1px solid #10b981;
                color: #ffffff;
                font-size: 13px;
                padding: 9px 18px;
            }
            QPushButton#btnConfirmar:hover { background-color: #10b981; }
            QPushButton#btnGuardarSolo {
                background-color: #0369a1;
                border: 1px solid #0ea5e9;
                color: #ffffff;
            }
            QPushButton#btnGuardarSolo:hover { background-color: #0284c7; }
            QFrame#KpiCard {
                background-color: #111d29;
                border: 1px solid #1e3246;
                border-radius: 10px;
            }
            QFrame#KpiCard QLabel { border: none; background: transparent; }
            QFrame#KpiCardHighlight {
                background-color: #102536;
                border: 1px solid #0ea5e9;
                border-radius: 10px;
            }
            QFrame#KpiCardHighlight QLabel { border: none; background: transparent; }
        """)
        self._init_ui()
        self._recalcular_y_renderizar()

    def _crear_kpi(self, titulo, color_valor, highlight=False):
        card = QFrame()
        card.setObjectName("KpiCardHighlight" if highlight else "KpiCard")
        lay = QVBoxLayout(card)
        lay.setContentsMargins(12, 8, 12, 8)
        lay.setSpacing(2)
        lbl_t = QLabel(titulo)
        lbl_t.setStyleSheet("color: #94a3b8; font-size: 10px; font-weight: 700; text-transform: uppercase;")
        lbl_v = QLabel("$0")
        lbl_v.setStyleSheet(f"color: {color_valor}; font-size: 15px; font-weight: 800;")
        lay.addWidget(lbl_t)
        lay.addWidget(lbl_v)
        return card, lbl_v

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 14, 18, 14)
        layout.setSpacing(10)

        # Encabezado
        hdr = QHBoxLayout()
        hdr_l = QVBoxLayout()
        hdr_l.setSpacing(2)
        t_lbl = QLabel("👁️ Vista Previa en Tiempo Real y Control de Cuentas del Balance")
        t_lbl.setStyleSheet("font-size: 16px; font-weight: 800; color: #38bdf8;")
        s_lbl = QLabel(
            "Revisa exactamente qué cuentas entran en cada cálculo ANTES de generar el Excel. "
            "Activa, quita o cambia el rubro de cualquier cuenta y observa el recálculo al instante."
        )
        s_lbl.setStyleSheet("color: #94a3b8; font-size: 11px;")
        hdr_l.addWidget(t_lbl)
        hdr_l.addWidget(s_lbl)
        hdr.addLayout(hdr_l)
        hdr.addStretch()
        layout.addLayout(hdr)

        # Banner de diagnóstico dinámico (avisa si 42354001 está parcial o hay cuentas 42* fuera)
        self.lbl_alerta = QLabel("")
        self.lbl_alerta.setWordWrap(True)
        self.lbl_alerta.setStyleSheet(
            "background-color: #291d0a; color: #fbbf24; border: 1px solid #92400e; "
            "border-radius: 8px; padding: 8px 12px; font-size: 11px; font-weight: 600;"
        )
        self.lbl_alerta.setVisible(False)
        layout.addWidget(self.lbl_alerta)

        # 6 Tarjetas KPI en tiempo real
        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(10)
        c1, self.kpi_ing = self._crear_kpi("Ingresos Op. Netos (41)", "#38bdf8")
        c2, self.kpi_cto = self._crear_kpi("Costo de Ventas (61)", "#f97316")
        c3, self.kpi_ub = self._crear_kpi("Utilidad Bruta", "#34d399")
        c4, self.kpi_oi = self._crear_kpi("Otros Ingresos (Audit.)", "#facc15", highlight=True)
        c5, self.kpi_gas = self._crear_kpi("Gastos (51 + 52 + 53)", "#f87171")
        c6, self.kpi_net = self._crear_kpi("Utilidad Neta Período", "#4ade80", highlight=True)
        for card in (c1, c2, c3, c4, c5, c6):
            kpi_row.addWidget(card, 1)
        layout.addLayout(kpi_row)

        # Barra de búsqueda, filtros y acciones rápidas
        flt_row = QHBoxLayout()
        flt_row.setSpacing(8)
        self.txt_buscar = QLineEdit()
        self.txt_buscar.setPlaceholderText("🔎 Buscar cuenta PUC o nombre (ej: 42354001, TALLER, UMA, 5315)...")
        self.txt_buscar.textChanged.connect(self._renderizar_tabla_cuentas)

        self.cmb_filtro = QComboBox()
        self.cmb_filtro.addItem("Todas las cuentas P&G", "ALL")
        self.cmb_filtro.addItem("⚠️ Parciales / No incluidas (Revisar)", "ALERTAS")
        self.cmb_filtro.addItem("✏️ Modificadas manualmente", "MANUAL")
        self.cmb_filtro.addItem("41 - Ingresos / Devoluciones", "41")
        self.cmb_filtro.addItem("42 / 4180 - Otros Ingresos", "42")
        self.cmb_filtro.addItem("5 - Gastos (51 / 52 / 53)", "5")
        self.cmb_filtro.addItem("61 - Costos de Ventas", "61")
        self.cmb_filtro.addItem("🚫 Excluidas", "EXCL")
        self.cmb_filtro.currentIndexChanged.connect(self._renderizar_tabla_cuentas)

        btn_add_manual = QPushButton("➕ Agregar Cuenta PUC")
        btn_add_manual.setToolTip("Agrega manualmente una cuenta PUC (aunque no aparezca este mes) y asígnale su rubro.")
        btn_add_manual.clicked.connect(self._agregar_cuenta_manual)

        btn_reset_auto = QPushButton("🔄 Todo a Auto")
        btn_reset_auto.setToolTip("Restaura todas las cuentas a la lógica original automática sin perder tus archivos cargados.")
        btn_reset_auto.clicked.connect(self._restaurar_todo_auto)

        flt_row.addWidget(self.txt_buscar, 2)
        flt_row.addWidget(self.cmb_filtro, 1)
        flt_row.addWidget(btn_add_manual)
        flt_row.addWidget(btn_reset_auto)
        layout.addLayout(flt_row)

        # Pestañas principales
        self.tabs = QTabWidget()
        self.tabs.setStyleSheet(
            "QTabWidget::pane { border: 1px solid #1e3246; border-radius: 8px; background: #0d1620; }"
            "QTabBar::tab { background: #132232; color: #94a3b8; padding: 8px 16px; border-top-left-radius: 6px; border-top-right-radius: 6px; margin-right: 4px; font-weight: 600; }"
            "QTabBar::tab:selected { background: #1e3a5f; color: #ffffff; }"
        )

        # TAB 1: Tabla interactiva de cuentas del Balance
        t1 = QWidget()
        t1_lay = QVBoxLayout(t1)
        t1_lay.setContentsMargins(8, 8, 8, 8)
        t1_lay.setSpacing(6)

        self.tbl_cuentas = QTableWidget(0, 8)
        self.tbl_cuentas.setHorizontalHeaderLabels([
            "Incluir", "Cuenta PUC", "Nombre de la Cuenta", "Débito ($)", "Crédito ($)",
            "Valor en Cálculo ($)", "Rubro / Destino (Editable)", "Estado / Diagnóstico"
        ])
        self.tbl_cuentas.setAlternatingRowColors(True)
        self.tbl_cuentas.verticalHeader().setVisible(False)
        self.tbl_cuentas.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        hh = self.tbl_cuentas.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed); self.tbl_cuentas.setColumnWidth(0, 58)
        hh.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(2, QHeaderView.ResizeMode.Interactive); self.tbl_cuentas.setColumnWidth(2, 240)
        hh.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(5, QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(6, QHeaderView.ResizeMode.Fixed); self.tbl_cuentas.setColumnWidth(6, 200)
        hh.setSectionResizeMode(7, QHeaderView.ResizeMode.Stretch)
        self.tbl_cuentas.itemSelectionChanged.connect(self._mostrar_terceros_fila)
        t1_lay.addWidget(self.tbl_cuentas)

        # Visor de terceros de la cuenta seleccionada
        self.lbl_terceros = QLabel("💡 Haz clic en cualquier cuenta (ej. 42354001) para ver sus terceros/partners y valores exactos del Balance.")
        self.lbl_terceros.setWordWrap(True)
        self.lbl_terceros.setStyleSheet(
            "background-color: #111d29; color: #cbd5e1; border: 1px solid #1e3246; "
            "border-radius: 6px; padding: 7px 10px; font-size: 11px;"
        )
        t1_lay.addWidget(self.lbl_terceros)
        self.tabs.addTab(t1, "📊 Cuentas del Balance (Ajuste en Tiempo Real)")

        # TAB 2: Vista previa exacta de Otros Ingresos y Costos 61 tal como salen en Excel
        t2 = QWidget()
        t2_lay = QVBoxLayout(t2)
        t2_lay.setContentsMargins(10, 10, 10, 10)
        t2_lay.setSpacing(8)

        lbl_oi_t = QLabel("1. OTROS INGRESOS AUDITADOS (EXACTAMENTE COMO SALDRÁN EN EL EXCEL)")
        lbl_oi_t.setStyleSheet("color: #facc15; font-weight: bold; font-size: 11px;")
        t2_lay.addWidget(lbl_oi_t)

        self.tbl_otros = QTableWidget(0, 6)
        self.tbl_otros.setHorizontalHeaderLabels(["Concepto", "Cuentas PUC", "Débito ($)", "Crédito ($)", "Valor Neto ($)", "Detalle"])
        self.tbl_otros.verticalHeader().setVisible(False)
        self.tbl_otros.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        h_oi = self.tbl_otros.horizontalHeader()
        h_oi.setSectionResizeMode(0, QHeaderView.ResizeMode.Interactive); self.tbl_otros.setColumnWidth(0, 260)
        h_oi.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        h_oi.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        h_oi.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        h_oi.setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        h_oi.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        t2_lay.addWidget(self.tbl_otros, 3)

        lbl_c61_t = QLabel("2. COSTO DE VENTAS (GRUPO 61 — EXACTAMENTE COMO SALDRÁ EN EL EXCEL)")
        lbl_c61_t.setStyleSheet("color: #f97316; font-weight: bold; font-size: 11px;")
        t2_lay.addWidget(lbl_c61_t)

        self.tbl_costos = QTableWidget(0, 6)
        self.tbl_costos.setHorizontalHeaderLabels(["Cuenta PUC", "Nombre", "Débito ($)", "Crédito ($)", "Costo Neto ($)", "Clasificación"])
        self.tbl_costos.verticalHeader().setVisible(False)
        self.tbl_costos.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        h_c6 = self.tbl_costos.horizontalHeader()
        h_c6.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        h_c6.setSectionResizeMode(1, QHeaderView.ResizeMode.Interactive); self.tbl_costos.setColumnWidth(1, 280)
        h_c6.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        h_c6.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        h_c6.setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        h_c6.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        t2_lay.addWidget(self.tbl_costos, 2)

        self.tabs.addTab(t2, "🧾 Vista Previa Exacta (Otros Ingresos y Costos 61)")
        layout.addWidget(self.tabs, 1)

        # Botonera inferior
        bot = QHBoxLayout()
        bot.setSpacing(10)
        self.lbl_resumen_reglas = QLabel("")
        self.lbl_resumen_reglas.setStyleSheet("color: #94a3b8; font-size: 11px;")
        bot.addWidget(self.lbl_resumen_reglas)
        bot.addStretch()

        btn_guardar_solo = QPushButton("💾 Guardar Reglas (sin generar Excel)")
        btn_guardar_solo.setObjectName("btnGuardarSolo")
        btn_guardar_solo.setToolTip("Guarda tus cambios de cuentas en vendedores_config.json y sigue revisando sin generar ningún archivo todavía.")
        btn_guardar_solo.clicked.connect(self._guardar_reglas_sin_cerrar)
        bot.addWidget(btn_guardar_solo)

        btn_cancel = QPushButton("❌ Cancelar")
        btn_cancel.clicked.connect(self.reject)
        bot.addWidget(btn_cancel)

        btn_ok_text = f"✅ Confirmar y {self.titulo_accion}" if self.modo_confirmacion else "✅ Guardar y Cerrar"
        btn_ok = QPushButton(btn_ok_text)
        btn_ok.setObjectName("btnConfirmar")
        btn_ok.clicked.connect(self._confirmar_y_guardar)
        bot.addWidget(btn_ok)

        layout.addLayout(bot)

    def _recalcular_y_renderizar(self):
        self.ultimo_analisis = analizar_cuentas_balance_preview(
            self.cuentas_raw,
            reglas_override=self.reglas_trabajo,
            cuentas_excluidas_gastos=self.excl_gastos_trabajo
        )
        k = self.ultimo_analisis["kpis"]
        self.kpi_ing.setText(f"${k['ing_op_netos']:,.0f}")
        self.kpi_cto.setText(f"${k['costo_61']:,.0f}")
        self.kpi_ub.setText(f"${k['utilidad_bruta']:,.0f}")
        self.kpi_oi.setText(f"${k['otros_ingresos']:,.0f}")
        self.kpi_gas.setText(f"${k['gastos_total']:,.0f}")
        self.kpi_net.setText(f"${k['utilidad_neta']:,.0f}")

        alertas_txt = []
        if k["parciales_count"] > 0:
            parcs = [f["codigo"] for f in self.ultimo_analisis["filas_cuentas"] if f["parcial"]]
            alertas_txt.append(f"{k['parciales_count']} cuenta(s) PARCIAL(ES) en modo Auto ({', '.join(parcs)})")
        if k["no_incluidas_count"] > 0:
            no_inc = [f["codigo"] for f in self.ultimo_analisis["filas_cuentas"] if not f["incluida"] and f["regla_actual"] == "AUTO" and f["codigo"].startswith(("42", "4180"))]
            alertas_txt.append(f"{k['no_incluidas_count']} cuenta(s) 42*/4180 fuera de Otros Ingresos ({', '.join(no_inc[:5])})")
        if alertas_txt:
            self.lbl_alerta.setText(
                "⚠️ Revisión sugerida antes de generar Excel: " + "  |  ".join(alertas_txt) +
                "  → Usa el filtro '⚠️ Parciales / No incluidas' para ajustarlas en un clic."
            )
            self.lbl_alerta.setVisible(True)
        else:
            self.lbl_alerta.setVisible(False)

        self.lbl_resumen_reglas.setText(
            f"Reglas manuales activas: {k['manuales_count']}   |   Excluidas: {k['excluidas_count']}   |   Total cuentas P&G: {len(self.ultimo_analisis['filas_cuentas'])}"
        )

        self._renderizar_tabla_cuentas()
        self._renderizar_tab_excel_preview()

    def _renderizar_tabla_cuentas(self):
        if not self.ultimo_analisis:
            return
        self._bloqueando_eventos = True
        try:
            q = self.txt_buscar.text().strip().lower()
            flt = self.cmb_filtro.currentData()
            filas = []
            for f in self.ultimo_analisis["filas_cuentas"]:
                if q and (q not in f["codigo"].lower() and q not in f["nombre"].lower() and q not in f["diagnostico"].lower()):
                    continue
                if flt == "ALERTAS" and not (f["parcial"] or (not f["incluida"] and f["regla_actual"] == "AUTO")):
                    continue
                elif flt == "MANUAL" and f["regla_actual"] == "AUTO":
                    continue
                elif flt == "41" and not f["codigo"].startswith("41"):
                    continue
                elif flt == "42" and not (f["codigo"].startswith("42") or f["codigo"].startswith("4180")):
                    continue
                elif flt == "5" and not f["codigo"].startswith("5"):
                    continue
                elif flt == "61" and not f["codigo"].startswith("61"):
                    continue
                elif flt == "EXCL" and f["incluida"]:
                    continue
                filas.append(f)

            self._filas_filtradas = filas
            self.tbl_cuentas.setRowCount(len(filas))

            for r_idx, f in enumerate(filas):
                self.tbl_cuentas.setRowHeight(r_idx, 32)
                code = f["codigo"]

                # Col 0: Checkbox Incluir
                chk_wrap = QWidget()
                chk_lay = QHBoxLayout(chk_wrap)
                chk_lay.setContentsMargins(0, 0, 0, 0)
                chk_lay.setAlignment(Qt.AlignmentFlag.AlignCenter)
                chk = QCheckBox()
                chk.setChecked(bool(f["incluida"]) and not bool(f["parcial"]))
                if f["parcial"]:
                    chk.setToolTip("Cuenta PARCIAL en Auto: marca esta casilla para incluir el 100% en Otros Ingresos, o cambia el rubro en el desplegable.")
                else:
                    chk.setToolTip("Activa o desactiva esta cuenta del cálculo en tiempo real.")
                chk.stateChanged.connect(lambda state, c=code, p=f["parcial"], inc=f["incluida"]: self._on_toggle_check(c, state, p, inc))
                chk_lay.addWidget(chk)
                self.tbl_cuentas.setCellWidget(r_idx, 0, chk_wrap)

                # Col 1: Código
                it_c = QTableWidgetItem(code)
                it_c.setFont(QFont("Consolas", 10, QFont.Weight.Bold))
                it_c.setFlags(it_c.flags() & ~Qt.ItemFlag.ItemIsEditable)
                it_c.setForeground(QColor("#38bdf8" if f["regla_actual"] != "AUTO" else "#e2e8f0"))
                self.tbl_cuentas.setItem(r_idx, 1, it_c)

                # Col 2: Nombre
                it_n = QTableWidgetItem(f["nombre"])
                it_n.setFlags(it_n.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.tbl_cuentas.setItem(r_idx, 2, it_n)

                # Col 3, 4, 5: Débito, Crédito, Valor en Cálculo
                for col_i, val in [(3, f["debito"]), (4, f["credito"]), (5, f["valor_en_calculo"])]:
                    it_v = QTableWidgetItem(f"${val:,.2f}")
                    it_v.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                    it_v.setFlags(it_v.flags() & ~Qt.ItemFlag.ItemIsEditable)
                    if col_i == 5:
                        it_v.setFont(QFont("Segoe UI", 10, QFont.Weight.Bold))
                        if not f["incluida"]:
                            it_v.setForeground(QColor("#64748b"))
                        elif f["parcial"]:
                            it_v.setForeground(QColor("#fbbf24"))
                        else:
                            it_v.setForeground(QColor("#4ade80" if val >= 0 else "#f87171"))
                    self.tbl_cuentas.setItem(r_idx, col_i, it_v)

                # Col 6: ComboBox Rubro
                cmb = QComboBox()
                cmb.setStyleSheet("padding: 2px 6px; font-size: 11px;")
                cur_idx = 0
                for opt_i, (r_code, r_lbl) in enumerate(REGLAS_BALANCE_OPCIONES):
                    cmb.addItem(r_lbl, r_code)
                    if r_code == f["regla_actual"]:
                        cur_idx = opt_i
                cmb.setCurrentIndex(cur_idx)
                cmb.currentIndexChanged.connect(lambda _idx, c=code, cb=cmb: self._on_change_rubro(c, cb.currentData()))
                self.tbl_cuentas.setCellWidget(r_idx, 6, cmb)

                # Col 7: Diagnóstico
                it_d = QTableWidgetItem(f["diagnostico"])
                it_d.setFlags(it_d.flags() & ~Qt.ItemFlag.ItemIsEditable)
                it_d.setToolTip(f["diagnostico"])
                if not f["incluida"] and f["regla_actual"] == "EXCLUIR":
                    it_d.setForeground(QColor("#fca5a5"))
                elif f["parcial"] or not f["incluida"]:
                    it_d.setForeground(QColor("#fbbf24"))
                elif f["regla_actual"] != "AUTO":
                    it_d.setForeground(QColor("#38bdf8"))
                else:
                    it_d.setForeground(QColor("#86efac"))
                self.tbl_cuentas.setItem(r_idx, 7, it_d)
        finally:
            self._bloqueando_eventos = False

    def _renderizar_tab_excel_preview(self):
        if not self.ultimo_analisis:
            return
        tb = self.ultimo_analisis["tb_data"]
        oi_list = tb.get("otros_ingresos", [])
        self.tbl_otros.setRowCount(len(oi_list) + 1)
        tot_d = tot_c = tot_v = 0.0
        for r_i, item in enumerate(oi_list):
            d = float(item.get("debito", 0.0))
            c = float(item.get("credito", 0.0))
            v = float(item.get("valor", 0.0))
            tot_d += d; tot_c += c; tot_v += v
            vals = [item.get("concepto", ""), item.get("cuentas", ""), f"${d:,.2f}", f"${c:,.2f}", f"${v:,.2f}", item.get("detalle", "")]
            for col_i, txt in enumerate(vals):
                it = QTableWidgetItem(str(txt))
                if col_i in (2, 3, 4):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                if col_i == 4:
                    it.setFont(QFont("Segoe UI", 10, QFont.Weight.Bold))
                    it.setForeground(QColor("#4ade80" if v >= 0 else "#f87171"))
                self.tbl_otros.setItem(r_i, col_i, it)
        # Fila total Otros Ingresos
        tr = len(oi_list)
        tot_vals = ["TOTAL OTROS INGRESOS AUDITADOS", "-", f"${tot_d:,.2f}", f"${tot_c:,.2f}", f"${tot_v:,.2f}", f"Taller Auteco+Autotécnica: ${tb.get('liq_taller_total', 0.0):,.2f}"]
        for col_i, txt in enumerate(tot_vals):
            it = QTableWidgetItem(txt)
            it.setFont(QFont("Segoe UI", 10, QFont.Weight.Bold))
            it.setBackground(QColor("#1e3a5f"))
            it.setForeground(QColor("#facc15"))
            if col_i in (2, 3, 4):
                it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            self.tbl_otros.setItem(tr, col_i, it)

        # Tabla Costos 61
        c61_list = tb.get("costos_cuentas", [])
        self.tbl_costos.setRowCount(len(c61_list) + 1)
        cd = cc = cn = 0.0
        for r_i, item in enumerate(c61_list):
            d = float(item.get("debito", 0.0))
            c = float(item.get("credito", 0.0))
            n = float(item.get("costo_neto", 0.0))
            cd += d; cc += c; cn += n
            vals = [item.get("cuenta", ""), item.get("nombre", ""), f"${d:,.2f}", f"${c:,.2f}", f"${n:,.2f}", item.get("detalle", "")]
            for col_i, txt in enumerate(vals):
                it = QTableWidgetItem(str(txt))
                if col_i in (2, 3, 4):
                    it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                self.tbl_costos.setItem(r_i, col_i, it)
        trc = len(c61_list)
        tot_c6 = ["TOTAL", "COSTO DE VENTAS (GRUPO 61)", f"${cd:,.2f}", f"${cc:,.2f}", f"${cn:,.2f}", f"{len(c61_list)} cuentas activas"]
        for col_i, txt in enumerate(tot_c6):
            it = QTableWidgetItem(txt)
            it.setFont(QFont("Segoe UI", 10, QFont.Weight.Bold))
            it.setBackground(QColor("#1e3a5f"))
            it.setForeground(QColor("#fb923c"))
            if col_i in (2, 3, 4):
                it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            self.tbl_costos.setItem(trc, col_i, it)

    def _mostrar_terceros_fila(self):
        rows = self.tbl_cuentas.selectionModel().selectedRows()
        if not rows:
            return
        idx = rows[0].row()
        if idx < 0 or idx >= len(self._filas_filtradas):
            return
        f = self._filas_filtradas[idx]
        partners = f.get("partners") or {}
        if not partners:
            self.lbl_terceros.setText(f"🔎 Cuenta {f['codigo']} — {f['nombre']}: sin desglose de terceros individual en el archivo.")
            return
        ordenados = sorted(partners.items(), key=lambda kv: abs(float(kv[1].get("net", 0.0))), reverse=True)
        top_txt = "   |   ".join(
            f"{p_nom}: ${abs(float(p_d.get('credit', 0.0) - p_d.get('debit', 0.0))):,.2f}"
            for p_nom, p_d in ordenados[:8]
        )
        extra = f"   (+{len(ordenados) - 8} más)" if len(ordenados) > 8 else ""
        self.lbl_terceros.setText(f"👥 Terceros en {f['codigo']} ({len(ordenados)}):  {top_txt}{extra}")

    def _on_toggle_check(self, code, state, era_parcial, era_incluida):
        if self._bloqueando_eventos:
            return
        checked = (state == Qt.CheckState.Checked.value)
        if checked:
            # Activar cuenta: si era parcial (42354001) o 42*/4180 no incluida -> Otros Ingresos (+); si estaba excluida de gastos -> quitar de excluidas y volver a AUTO
            if era_parcial or (not era_incluida and (code.startswith("42") or code.startswith("4180"))):
                self.reglas_trabajo[code] = "OTROS_INGRESOS"
            else:
                self.reglas_trabajo.pop(code, None)
                if code in self.excl_gastos_trabajo:
                    self.excl_gastos_trabajo = [x for x in self.excl_gastos_trabajo if x != code]
        else:
            if code == "53052001":
                QMessageBox.warning(
                    self, "Cuenta Protegida",
                    "La cuenta 53052001 (Intereses de Deuda) es indispensable para el Estado de Resultados y no puede excluirse."
                )
                self._recalcular_y_renderizar()
                return
            self.reglas_trabajo[code] = "EXCLUIR"
        self._recalcular_y_renderizar()

    def _on_change_rubro(self, code, nueva_regla):
        if self._bloqueando_eventos:
            return
        if code == "53052001" and nueva_regla == "EXCLUIR":
            QMessageBox.warning(
                self, "Cuenta Protegida",
                "La cuenta 53052001 (Intereses de Deuda) es indispensable para el Estado de Resultados y no puede excluirse."
            )
            self._recalcular_y_renderizar()
            return
        if nueva_regla == "AUTO":
            self.reglas_trabajo.pop(code, None)
        else:
            self.reglas_trabajo[code] = nueva_regla
            if nueva_regla in ("GASTOS_51", "GASTOS_52", "GASTOS_53") and code in self.excl_gastos_trabajo:
                self.excl_gastos_trabajo = [x for x in self.excl_gastos_trabajo if x != code]
        self._recalcular_y_renderizar()

    def _agregar_cuenta_manual(self):
        cta, ok = QInputDialog.getText(
            self, "Agregar Cuenta PUC Manual",
            "Escribe el código de la cuenta PUC que deseas configurar (ej: 42354001, 42957101, 51959501):"
        )
        if not ok or not cta.strip():
            return
        code = cta.strip()
        opciones_lbl = [lbl for rc, lbl in REGLAS_BALANCE_OPCIONES if rc != "AUTO"]
        opciones_cod = [rc for rc, lbl in REGLAS_BALANCE_OPCIONES if rc != "AUTO"]
        sel, ok2 = QInputDialog.getItem(
            self, f"Rubro para cuenta {code}",
            f"Selecciona en qué cálculo deseas incluir o excluir la cuenta {code}:",
            opciones_lbl, 0, False
        )
        if not ok2:
            return
        r_code = opciones_cod[opciones_lbl.index(sel)]
        if code == "53052001" and r_code == "EXCLUIR":
            QMessageBox.warning(self, "Cuenta Protegida", "La cuenta 53052001 no puede excluirse.")
            return
        self.reglas_trabajo[code] = r_code
        self._recalcular_y_renderizar()
        self.txt_buscar.setText(code)

    def _restaurar_todo_auto(self):
        res = QMessageBox.question(
            self, "Restaurar todo a Auto",
            "¿Volver todas las cuentas del Balance a la lógica original automática?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if res == QMessageBox.StandardButton.Yes:
            self.reglas_trabajo = {}
            self.excl_gastos_trabajo = ["53152001"]
            self._recalcular_y_renderizar()

    def _persistir_reglas(self):
        # Sincronizar cuentas 5* marcadas como EXCLUIR con cuentas_excluidas_gastos
        excl_sync = [x for x in self.excl_gastos_trabajo if self.reglas_trabajo.get(x) not in ("GASTOS_51", "GASTOS_52", "GASTOS_53")]
        for c_code, r_val in self.reglas_trabajo.items():
            if r_val == "EXCLUIR" and c_code.startswith("5") and c_code != "53052001" and c_code not in excl_sync:
                excl_sync.append(c_code)
        return guardar_config_vendedores({
            "reglas_cuentas_balance": dict(self.reglas_trabajo),
            "cuentas_excluidas_gastos": excl_sync
        })

    def _guardar_reglas_sin_cerrar(self):
        if self._persistir_reglas():
            QMessageBox.information(
                self, "Reglas Guardadas",
                "✅ Tus reglas de cuentas se guardaron correctamente.\n"
                "Puedes seguir ajustando la vista previa o pulsar 'Confirmar' cuando estés listo para generar el Excel."
            )

    def _confirmar_y_guardar(self):
        self._persistir_reglas()
        self.accept()


class VendedorWorker(QThread):
    finished = pyqtSignal(dict)
    error = pyqtSignal(str)

    def __init__(self, ruta_archivo, ruta_salida, ruta_asiento_nc=None, ruta_dian=None):
        super().__init__()
        self.ruta_archivo = ruta_archivo
        self.ruta_salida = ruta_salida
        self.ruta_asiento_nc = ruta_asiento_nc
        self.ruta_dian = ruta_dian

    def run(self):
        try:
            stats = procesar_dashboard_vendedores(self.ruta_archivo, self.ruta_salida,
                                                  ruta_asiento_nc=self.ruta_asiento_nc,
                                                  ruta_dian=self.ruta_dian)
            self.finished.emit(stats)
        except Exception as e:
            self.error.emit(str(e))


class NotasCreditoWorker(QThread):
    finished = pyqtSignal(dict)
    error = pyqtSignal(str)

    def __init__(self, ruta_asiento, ruta_salida):
        super().__init__()
        self.ruta_asiento = ruta_asiento
        self.ruta_salida = ruta_salida

    def run(self):
        try:
            stats = procesar_dashboard_nc_asiento(self.ruta_asiento, self.ruta_salida)
            self.finished.emit(stats)
        except Exception as e:
            self.error.emit(str(e))


class InformeVentasWorker(QThread):
    finished = pyqtSignal(dict)
    error = pyqtSignal(str)

    def __init__(self, ruta_archivo, ruta_salida, ruta_asiento_nc=None, ruta_tb=None, ruta_gastos=None):
        super().__init__()
        self.ruta_archivo = ruta_archivo
        self.ruta_salida = ruta_salida
        self.ruta_asiento_nc = ruta_asiento_nc
        self.ruta_tb = ruta_tb
        self.ruta_gastos = ruta_gastos

    def run(self):
        try:
            stats = procesar_informe_ventas_asiento(
                self.ruta_archivo, self.ruta_salida,
                ruta_asiento_nc=self.ruta_asiento_nc,
                ruta_tb=self.ruta_tb,
                ruta_gastos=self.ruta_gastos
            )
            self.finished.emit(stats)
        except Exception as e:
            self.error.emit(str(e))


class SoloBalanceWorker(QThread):
    finished = pyqtSignal(dict)
    error = pyqtSignal(str)

    def __init__(self, ruta_tb, ruta_salida, ruta_gastos=None):
        super().__init__()
        self.ruta_tb = ruta_tb
        self.ruta_salida = ruta_salida
        self.ruta_gastos = ruta_gastos

    def run(self):
        try:
            stats = procesar_informe_solo_balance(
                self.ruta_tb, self.ruta_salida, ruta_gastos=self.ruta_gastos
            )
            self.finished.emit(stats)
        except Exception as e:
            self.error.emit(str(e))


class MultiMesWorker(QThread):
    finished = pyqtSignal(dict)
    error = pyqtSignal(str)

    def __init__(self, lista_periodos, ruta_salida):
        super().__init__()
        self.lista_periodos = lista_periodos
        self.ruta_salida = ruta_salida

    def run(self):
        try:
            stats = procesar_comparativo_multi_mes(self.lista_periodos, self.ruta_salida)
            self.finished.emit(stats)
        except Exception as e:
            self.error.emit(str(e))


class DialogoComparativoMultiMes(QDialog):
    """
    Diálogo para consolidar y comparar múltiples períodos contables (Estado de Resultados
    y análisis por sede continuo), permitiendo carga automática por carpetas o manual.
    """
    def __init__(self, parent=None, periodo_inicial=None):
        super().__init__(parent)
        self.setWindowTitle("Consolidador y Comparativo Multi-Mes — Camila Conciliador")
        self.setMinimumSize(920, 580)
        self.worker = None

        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 20, 22, 20)
        layout.setSpacing(12)

        # Encabezado
        lbl_title = QLabel("📊 Comparativo Multi-Mes Gerencial (Estado de Resultados y Sedes)")
        lbl_title.setFont(QFont("Segoe UI", 13, QFont.Weight.Bold))
        lbl_title.setStyleSheet("color: #38bdf8;")
        layout.addWidget(lbl_title)

        lbl_desc = QLabel(
            "Carga una carpeta principal con subcarpetas mensuales (ej: 08_AGOSTO, 10_OCTUBRE) "
            "o agrega períodos manualmente para generar un comparativo continuo sin alterar ningún dato original."
        )
        lbl_desc.setStyleSheet("color: #94a3b8; font-size: 11px;")
        lbl_desc.setWordWrap(True)
        layout.addWidget(lbl_desc)

        # Botonera de carga
        btn_bar = QHBoxLayout()
        btn_bar.setSpacing(10)

        self.btn_carpeta = QPushButton("📁 Cargar Carpeta Principal con Meses")
        self.btn_carpeta.setProperty("class", "SecondaryButton")
        self.btn_carpeta.setMinimumHeight(36)
        self.btn_carpeta.setStyleSheet("background-color: #4f46e5; color: #ffffff; font-weight: bold; border-radius: 6px; padding: 6px 14px;")
        self.btn_carpeta.clicked.connect(self.cargar_carpeta)
        btn_bar.addWidget(self.btn_carpeta)

        self.btn_agregar = QPushButton("➕ Agregar Período Manual")
        self.btn_agregar.setProperty("class", "SecondaryButton")
        self.btn_agregar.setMinimumHeight(36)
        self.btn_agregar.clicked.connect(self.agregar_fila_vacia)
        btn_bar.addWidget(self.btn_agregar)

        self.btn_limpiar = QPushButton("🧹 Limpiar Todo")
        self.btn_limpiar.setProperty("class", "DangerButton")
        self.btn_limpiar.setMinimumHeight(36)
        self.btn_limpiar.clicked.connect(self.limpiar_tabla)
        btn_bar.addWidget(self.btn_limpiar)

        btn_bar.addStretch()
        layout.addLayout(btn_bar)

        # Tabla de Períodos
        self.table = QTableWidget()
        self.table.setColumnCount(5)
        self.table.setHorizontalHeaderLabels([
            "Período / Mes", "Archivo Ventas", "Balance Odoo", "Gastos CC", "Acción"
        ])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Interactive)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.Fixed)
        self.table.setColumnWidth(0, 140)
        self.table.setColumnWidth(4, 90)
        self.table.verticalHeader().setVisible(False)
        self.table.setStyleSheet("""
            QTableWidget {
                background-color: #0f172a;
                border: 1px solid #1e293b;
                border-radius: 6px;
                color: #f8fafc;
                gridline-color: #1e293b;
            }
            QHeaderView::section {
                background-color: #1e293b;
                color: #94a3b8;
                font-weight: bold;
                padding: 6px;
                border: 1px solid #0f172a;
            }
        """)
        layout.addWidget(self.table)

        # Destino de salida
        out_box = QHBoxLayout()
        out_lbl = QLabel("Guardar En:")
        out_lbl.setStyleSheet("color: #94a3b8; font-weight: bold; font-size: 11px;")
        self.out_path = QLineEdit()
        self.out_path.setPlaceholderText("Ruta del informe Excel comparativo resultante...")
        self.out_btn = QPushButton("Examinar Destino...")
        self.out_btn.setProperty("class", "SecondaryButton")
        self.out_btn.setMinimumHeight(32)
        self.out_btn.clicked.connect(self.examinar_destino)

        out_box.addWidget(out_lbl)
        out_box.addWidget(self.out_path)
        out_box.addWidget(self.out_btn)
        layout.addLayout(out_box)

        # Estado y progreso
        self.status_lbl = QLabel("Listo. Carga una carpeta o agrega períodos para comparar.")
        self.status_lbl.setStyleSheet("color: #64748b; font-size: 11px; font-style: italic;")
        layout.addWidget(self.status_lbl)

        # Botón Ejecutar
        bot_bar = QHBoxLayout()
        self.btn_ejecutar = QPushButton("   🚀 Generar Informe Comparativo Multi-Mes   ")
        self.btn_ejecutar.setMinimumHeight(44)
        self.btn_ejecutar.setStyleSheet(
            "QPushButton {"
            "  background-color: #059669; color: #ffffff; border-radius: 8px; font-weight: bold; font-size: 13px;"
            "  padding: 10px 20px; border: 1px solid #10b981;"
            "}"
            "QPushButton:hover { background-color: #10b981; }"
            "QPushButton:disabled { background-color: #1a2f2b; color: #3a5c53; border-color: #1a2f2b; }"
        )
        self.btn_ejecutar.clicked.connect(self.ejecutar)

        btn_cerrar = QPushButton("Cerrar")
        btn_cerrar.setProperty("class", "SecondaryButton")
        btn_cerrar.setMinimumHeight(44)
        btn_cerrar.clicked.connect(self.reject)

        bot_bar.addWidget(btn_cerrar)
        bot_bar.addStretch()
        bot_bar.addWidget(self.btn_ejecutar)
        layout.addLayout(bot_bar)

        # Pre-cargar período inicial de la ventana principal si existe
        if periodo_inicial and any(periodo_inicial.values()):
            self.agregar_fila(
                periodo_inicial.get('periodo', 'PERÍODO ACTUAL'),
                periodo_inicial.get('ventas', ''),
                periodo_inicial.get('balance', ''),
                periodo_inicial.get('gastos', '')
            )

    def agregar_fila_vacia(self):
        row_idx = self.table.rowCount() + 1
        self.agregar_fila(f"PERÍODO {row_idx}", "", "", "")

    def agregar_fila(self, periodo, ventas, balance, gastos):
        row = self.table.rowCount()
        self.table.insertRow(row)

        # Col 0: Periodo (editable)
        p_edit = QLineEdit(str(periodo))
        p_edit.setStyleSheet("background: #1e293b; border: none; padding: 4px; color: #38bdf8; font-weight: bold;")
        self.table.setCellWidget(row, 0, p_edit)

        # Helper para crear celda de archivo con botón examinar
        def _crear_celda_archivo(ruta_ini, tipo):
            w = QWidget()
            l = QHBoxLayout(w)
            l.setContentsMargins(4, 2, 4, 2); l.setSpacing(4)
            lbl = QLabel(os.path.basename(ruta_ini) if ruta_ini else f"(Sin {tipo})")
            lbl.setStyleSheet("color: #f1f5f9; font-size: 11px;")
            lbl.setToolTip(ruta_ini or "")
            b = QPushButton("...")
            b.setFixedSize(24, 22)
            b.setStyleSheet("background: #334155; color: white; border-radius: 3px;")
            def _examinar():
                f, _ = QFileDialog.getOpenFileName(self, f"Seleccionar {tipo}", "", "Excel (*.xlsx *.xls)")
                if f:
                    lbl.setText(os.path.basename(f))
                    lbl.setToolTip(f)
                    w.setProperty("ruta_archivo", f)
            b.clicked.connect(_examinar)
            w.setProperty("ruta_archivo", ruta_ini or "")
            l.addWidget(lbl, 1)
            l.addWidget(b, 0)
            return w

        self.table.setCellWidget(row, 1, _crear_celda_archivo(ventas, "Ventas"))
        self.table.setCellWidget(row, 2, _crear_celda_archivo(balance, "Balance"))
        self.table.setCellWidget(row, 3, _crear_celda_archivo(gastos, "Gastos CC"))

        # Col 4: Boton Eliminar
        del_btn = QPushButton("❌")
        del_btn.setStyleSheet("background: #7f1d1d; color: white; border: none; border-radius: 4px; padding: 4px;")
        del_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        def _eliminar():
            for r in range(self.table.rowCount()):
                if self.table.cellWidget(r, 4) == del_btn:
                    self.table.removeRow(r)
                    break
        del_btn.clicked.connect(_eliminar)
        self.table.setCellWidget(row, 4, del_btn)

    def limpiar_tabla(self):
        self.table.setRowCount(0)
        self.status_lbl.setText("Lista limpiada.")

    def cargar_carpeta(self):
        folder = QFileDialog.getExistingDirectory(self, "Seleccionar Carpeta Principal con Meses")
        if not folder:
            return

        meses = auto_detectar_meses_en_carpeta(folder)
        if not meses:
            QMessageBox.warning(
                self, "Sin Períodos Detectados",
                f"No se detectaron archivos de ventas, balance o gastos en la carpeta:\n{folder}\n\n"
                "Asegúrate de que contenga subcarpetas por mes o archivos Excel con nombres que indiquen el mes."
            )
            return

        for m in meses:
            self.agregar_fila(m['periodo'], m['ventas'], m['balance'], m['gastos'])

        default_out = os.path.join(folder, "Informe_Comparativo_MultiMes.xlsx")
        self.out_path.setText(default_out)
        self.status_lbl.setText(f"✅ Se cargaron automáticamente {len(meses)} períodos desde la carpeta.")

    def examinar_destino(self):
        f, _ = QFileDialog.getSaveFileName(self, "Guardar Informe Comparativo", "Informe_Comparativo_MultiMes.xlsx", "Excel (*.xlsx)")
        if f:
            self.out_path.setText(f)

    def ejecutar(self):
        rows = self.table.rowCount()
        if rows == 0:
            QMessageBox.warning(self, "Aviso", "Agrega al menos un período para procesar.")
            return

        lista_p = []
        for r in range(rows):
            p_widget = self.table.cellWidget(r, 0)
            periodo = p_edit = p_widget.text().strip() if hasattr(p_widget, "text") else f"Mes {r+1}"
            w_v = self.table.cellWidget(r, 1)
            w_tb = self.table.cellWidget(r, 2)
            w_g = self.table.cellWidget(r, 3)

            v_path = w_v.property("ruta_archivo") if w_v else ""
            tb_path = w_tb.property("ruta_archivo") if w_tb else ""
            g_path = w_g.property("ruta_archivo") if w_g else ""

            if not (v_path or tb_path or g_path):
                continue

            lista_p.append({
                "periodo": periodo,
                "ventas": v_path,
                "balance": tb_path,
                "gastos": g_path
            })

        if not lista_p:
            QMessageBox.warning(self, "Aviso", "Ningún período tiene archivos asignados.")
            return

        out = self.out_path.text().strip()
        if not out:
            self.examinar_destino()
            out = self.out_path.text().strip()
            if not out:
                return

        self.btn_ejecutar.setEnabled(False)
        self.btn_ejecutar.setText("⏳ Procesando Comparativo...")
        self.status_lbl.setText("Procesando Estados de Resultados y consolidando períodos...")

        self.worker = MultiMesWorker(lista_p, out)
        self.worker.finished.connect(self.on_finished)
        self.worker.error.connect(self.on_error)
        self.worker.start()

    def on_finished(self, stats):
        self.btn_ejecutar.setEnabled(True)
        self.btn_ejecutar.setText("   🚀 Generar Informe Comparativo Multi-Mes   ")
        ruta = stats.get("ruta_guardada", "")
        n_p = stats.get("total_periodos", len(stats.get("periodos", [])))
        self.status_lbl.setText(f"✅ Comparativo completado exitosamente: {n_p} períodos consolidados.")

        QMessageBox.information(
            self, "Comparativo Generado",
            f"✅ El Informe Comparativo Multi-Mes se generó exitosamente.\n\n"
            f"Períodos consolidados: {n_p}\n"
            f"Archivo:\n{ruta}"
        )
        if ruta and os.path.exists(ruta):
            try:
                os.startfile(ruta)
            except Exception:
                pass
        self.accept()

    def on_error(self, err):
        self.btn_ejecutar.setEnabled(True)
        self.btn_ejecutar.setText("   🚀 Generar Informe Comparativo Multi-Mes   ")
        self.status_lbl.setText("❌ Error al procesar el comparativo.")
        QMessageBox.critical(self, "Error en Comparativo", f"Ocurrió un error al procesar:\n{err}")


class VendedoresWidget(QWidget):
    def __init__(self):
        super().__init__()
        self.ruta_archivo = ""
        self.ruta_salida = ""
        self.ruta_salida_ventas = ""
        self.ruta_asiento_nc = ""
        self.ruta_salida_nc = ""
        self.ruta_dian = ""
        self.ruta_tb = ""
        self.ruta_gastos = ""
        self._tb_cache = None
        self.init_ui()

    def init_ui(self):
        root = QVBoxLayout()
        root.setContentsMargins(32, 28, 32, 28)
        root.setSpacing(0)

        # ── Header ─────────────────────────────────────────────
        title = QLabel("Dashboard de Vendedores")
        title.setObjectName("TitleLabel")

        subtitle = QLabel(
            "Analisis de rendimiento por vendedor, cliente, almacen y factura"
        )
        subtitle.setObjectName("SubtitleLabel")

        root.addWidget(title)
        root.addSpacing(2)
        root.addWidget(subtitle)
        root.addSpacing(16)

        # ── Input Card ─────────────────────────────────────────
        input_card = QFrame()
        input_card.setObjectName("InputCard")
        input_card.setStyleSheet(
            "QFrame#InputCard {"
            "  background-color: #111d29;"
            "  border: 1px solid #1e3246;"
            "  border-radius: 12px;"
            "}"
            "QFrame#InputCard QLabel {"
            "  border: none;"
            "  background: transparent;"
            "}"
        )
        input_card_layout = QVBoxLayout(input_card)
        input_card_layout.setContentsMargins(20, 16, 20, 16)
        input_card_layout.setSpacing(8)

        # Section label + Botón Guía Rápida
        sec_hdr_row = QHBoxLayout()
        section_lbl = QLabel("ARCHIVOS DE ENTRADA (NO NECESITAS SUBIR TODO — SOLO LO QUE VAS A PROCESAR)")
        section_lbl.setStyleSheet(SECTION_HEADER_STYLE)
        sec_hdr_row.addWidget(section_lbl)
        sec_hdr_row.addStretch()

        self.guia_btn = QPushButton(" ℹ️ Guía: ¿Qué informe subir en cada espacio? ")
        self.guia_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.guia_btn.setStyleSheet(
            "QPushButton { background-color: #162636; color: #38bdf8; border: 1px solid #26415c; "
            "border-radius: 6px; font-size: 11px; font-weight: 600; padding: 5px 12px; }"
            "QPushButton:hover { background-color: #1f364d; color: #ffffff; }"
        )
        self.guia_btn.setToolTip("Ver qué archivo exacto de Odoo / DIAN corresponde a cada espacio y qué botones funcionan con un solo archivo")
        self.guia_btn.clicked.connect(self.mostrar_guia_archivos)
        sec_hdr_row.addWidget(self.guia_btn)
        input_card_layout.addLayout(sec_hdr_row)

        HINT_STYLE = "color: #94a3b8; font-size: 11px; padding-left: 118px; padding-top: 1px; padding-bottom: 2px;"
        HINT_ACCENT_STYLE = "color: #fbbf24; font-size: 11px; font-weight: 600; padding-left: 118px; padding-top: 1px; padding-bottom: 2px;"

        def _add_slot_block(row_layout, hint_text, hint_style=HINT_STYLE):
            blk = QVBoxLayout()
            blk.setContentsMargins(0, 0, 0, 0)
            blk.setSpacing(3)
            blk.addLayout(row_layout)
            lbl_h = QLabel(hint_text)
            lbl_h.setStyleSheet(hint_style)
            lbl_h.setWordWrap(True)
            lbl_h.setMinimumHeight(18)
            blk.addWidget(lbl_h)
            input_card_layout.addLayout(blk)

        # 1. Ventas / Pedidos (Principal)
        input_row = QHBoxLayout()
        input_row.setSpacing(10)
        ventas_lbl = QLabel("Ventas / Pedidos:")
        ventas_lbl.setStyleSheet("color: #38bdf8; font-size: 12px; font-weight: bold;")
        ventas_lbl.setFixedWidth(108)

        self.file_path = QLineEdit()
        self.file_path.setReadOnly(True)
        self.file_path.setPlaceholderText(
            "Odoo -> Asiento Contable de Ventas ('informe ventas.xlsx') o 'Pedido de venta (sale.order).xlsx'..."
        )
        self.file_path.setMinimumHeight(34)
        self.file_path.setToolTip(
            "¿Qué subir aquí?\n"
            "• Asiento Contable de Ventas / 'informe ventas.xlsx' -> Para 'Informe de Ventas (Centros de Costo)'.\n"
            "• Pedido de Venta ('sale.order.xlsx') -> Para 'Dashboard Vendedores (Pedidos)'.\n"
            "Nota: Si solo vas a sacar Balance o Notas Crédito, puedes dejar este espacio vacío."
        )

        self.file_btn = QPushButton("  Examinar Ventas...  ")
        self.file_btn.setProperty("class", "SecondaryButton")
        self.file_btn.setMinimumHeight(34)
        self.file_btn.setMinimumWidth(145)
        self.file_btn.setToolTip(self.file_path.toolTip())
        self.file_btn.clicked.connect(self.cargar_archivo)

        input_row.addWidget(ventas_lbl)
        input_row.addWidget(self.file_path)
        input_row.addWidget(self.file_btn)
        _add_slot_block(
            input_row,
            "📌 Sube aquí: Asiento Contable de Ventas ('informe ventas.xlsx') para Ventas por Sede, o 'Pedido de venta (sale.order).xlsx' para Dashboard Pedidos."
        )

        # Info label (oculto hasta cargar archivo para no dejar espacio vacío)
        self.info_label = QLabel("")
        self.info_label.setStyleSheet("color: #38bdf8; font-size: 11px; font-style: italic; padding-left: 118px;")
        self.info_label.setVisible(False)
        input_card_layout.addWidget(self.info_label)

        # 2. Notas Crédito
        ncc_row = QHBoxLayout()
        ncc_row.setSpacing(10)
        ncc_lbl = QLabel("Notas Crédito:")
        ncc_lbl.setStyleSheet("color: #4fc3f7; font-size: 12px; font-weight: bold;")
        ncc_lbl.setFixedWidth(108)
        self.ncc_file_path = QLineEdit()
        self.ncc_file_path.setReadOnly(True)
        self.ncc_file_path.setPlaceholderText("Odoo -> Asiento Contable con Notas Crédito NC/NCC (funciona SOLO o sumado a Ventas)...")
        self.ncc_file_path.setMinimumHeight(32)
        self.ncc_file_path.setToolTip(
            "¿Qué subir aquí?\n"
            "• Excel 'Asiento contable (account.move).xlsx' de Odoo que contenga Notas Crédito (NC/NCC).\n"
            "• Puedes cargarlo SOLO para usar el botón '📄 Reporte Notas Crédito', o junto con Ventas para restarlas automáticamente."
        )
        self.ncc_file_btn = QPushButton("  Examinar NCC...  ")
        self.ncc_file_btn.setProperty("class", "SecondaryButton")
        self.ncc_file_btn.setMinimumHeight(32)
        self.ncc_file_btn.setMinimumWidth(145)
        self.ncc_file_btn.setToolTip(self.ncc_file_path.toolTip())
        self.ncc_file_btn.clicked.connect(self.cargar_archivo_nc)
        ncc_row.addWidget(ncc_lbl)
        ncc_row.addWidget(self.ncc_file_path)
        ncc_row.addWidget(self.ncc_file_btn)
        _add_slot_block(
            ncc_row,
            "📌 Sube (Opcional o SOLO): Asiento Contable de Odoo con NC/NCC — funciona SOLO en 'Reporte Notas Crédito' o junto a Ventas para restar devoluciones."
        )

        # 3. Token / DIAN
        dian_row = QHBoxLayout()
        dian_row.setSpacing(10)
        dian_lbl = QLabel("Token / DIAN:")
        dian_lbl.setStyleSheet("color: #00e676; font-size: 12px; font-weight: bold;")
        dian_lbl.setFixedWidth(108)
        self.dian_file_path = QLineEdit()
        self.dian_file_path.setReadOnly(True)
        self.dian_file_path.setPlaceholderText("Portal DIAN -> Excel listado oficial Token DIAN (opcional, para cruzar en Dashboard Pedidos)...")
        self.dian_file_path.setMinimumHeight(32)
        self.dian_file_path.setToolTip(
            "¿Qué subir aquí?\n"
            "• Excel descargado del portal DIAN con el listado oficial de documentos emitidos.\n"
            "• Opcional: al usarlo junto con 'Pedido de venta', agrega la hoja 'Conciliación DIAN vs Sistema'."
        )
        self.dian_file_btn = QPushButton("  Examinar DIAN...  ")
        self.dian_file_btn.setProperty("class", "SecondaryButton")
        self.dian_file_btn.setMinimumHeight(32)
        self.dian_file_btn.setMinimumWidth(145)
        self.dian_file_btn.setToolTip(self.dian_file_path.toolTip())
        self.dian_file_btn.clicked.connect(self.cargar_archivo_dian)
        dian_row.addWidget(dian_lbl)
        dian_row.addWidget(self.dian_file_path)
        dian_row.addWidget(self.dian_file_btn)
        _add_slot_block(
            dian_row,
            "📌 Sube (Opcional): Listado Excel descargado del Token DIAN — agrega auditoría 'Conciliación DIAN vs Sistema' en Dashboard Pedidos."
        )

        # 4. Balance Odoo
        tb_row = QHBoxLayout()
        tb_row.setSpacing(10)
        tb_lbl = QLabel("Balance Odoo:")
        tb_lbl.setStyleSheet("color: #ffb74d; font-size: 12px; font-weight: bold;")
        tb_lbl.setFixedWidth(108)
        self.tb_file_path = QLineEdit()
        self.tb_file_path.setReadOnly(True)
        self.tb_file_path.setPlaceholderText("Odoo -> Trial Balance / Balance de Comprobación por Tercero (¡FUNCIONA SOLO o con Ventas!)...")
        self.tb_file_path.setMinimumHeight(32)
        self.tb_file_path.setToolTip(
            "¿Qué subir aquí?\n"
            "• Excel 'Trial Balance by Partner / Balance de Comprobación' exportado desde Odoo.\n"
            "• ¡PUEDES PROCESARLO SOLO! Activa el botón verde para generar P&G, Otros Ingresos, Taller, 4175/4275 y Costos 61 sin necesitar Ventas.\n"
            "• Si además cargas Ventas, se integra como hoja 'Otros Ingresos y Balance' dentro del Informe de Ventas."
        )
        self.tb_file_btn = QPushButton("  Examinar Balance...  ")
        self.tb_file_btn.setProperty("class", "SecondaryButton")
        self.tb_file_btn.setMinimumHeight(32)
        self.tb_file_btn.setMinimumWidth(145)
        self.tb_file_btn.setToolTip(self.tb_file_path.toolTip())
        self.tb_file_btn.clicked.connect(self.cargar_archivo_tb)
        tb_row.addWidget(tb_lbl)
        tb_row.addWidget(self.tb_file_path)
        tb_row.addWidget(self.tb_file_btn)
        _add_slot_block(
            tb_row,
            "📌 Sube (SOLO o con Ventas): 'Trial Balance / Balance de Comprobación' de Odoo — ¡puedes generar el informe P&G, Otros Ingresos y Costos 61 SOLO con este archivo!",
            hint_style=HINT_ACCENT_STYLE
        )

        # 5. Gastos CC
        gastos_row = QHBoxLayout()
        gastos_row.setSpacing(10)
        gastos_lbl = QLabel("Gastos CC:")
        gastos_lbl.setStyleSheet("color: #ba68c8; font-size: 12px; font-weight: bold;")
        gastos_lbl.setFixedWidth(108)
        self.gastos_file_path = QLineEdit()
        self.gastos_file_path.setReadOnly(True)
        self.gastos_file_path.setPlaceholderText("Excel de Gastos por Centro de Costos / Sedes (opcional, complementa Ventas o Balance)...")
        self.gastos_file_path.setMinimumHeight(32)
        self.gastos_file_path.setToolTip(
            "¿Qué subir aquí?\n"
            "• Excel de Gastos por Centro de Costo (cuentas Clase 5 con pestañas por sede: Consolidado, San José, Granada, Villavicencio, etc.).\n"
            "• Opcional: se adjunta automáticamente al Informe de Ventas o al Informe de Balance."
        )
        self.gastos_file_btn = QPushButton("  Examinar Gastos...  ")
        self.gastos_file_btn.setProperty("class", "SecondaryButton")
        self.gastos_file_btn.setMinimumHeight(32)
        self.gastos_file_btn.setMinimumWidth(145)
        self.gastos_file_btn.setToolTip(self.gastos_file_path.toolTip())
        self.gastos_file_btn.clicked.connect(self.cargar_archivo_gastos)
        gastos_row.addWidget(gastos_lbl)
        gastos_row.addWidget(self.gastos_file_path)
        gastos_row.addWidget(self.gastos_file_btn)
        _add_slot_block(
            gastos_row,
            "📌 Sube (Opcional): Excel de Gastos por Centro de Costos / Sedes (Clase 5) — agrega hojas 'Gastos por Centro Costo' y 'Estado de Resultados'."
        )

        root.addWidget(input_card)
        root.addSpacing(14)

        # ── Buttons (Generate & Reset) ─────────────────────────
        btn_container = QFrame()
        btn_container.setStyleSheet("background: transparent; border: none;")
        btn_layout = QHBoxLayout(btn_container)
        btn_layout.setContentsMargins(0, 0, 0, 0)
        btn_layout.setSpacing(8)
        btn_layout.addStretch()

        self.comparativo_btn = QPushButton("📅 Comparativo Multi-Mes")
        self.comparativo_btn.setStyleSheet(
            "QPushButton {"
            "  background-color: #4f46e5; color: #ffffff; border-radius: 8px; font-weight: bold; font-size: 11px;"
            "  padding: 8px 12px; border: 1px solid #6366f1;"
            "}"
            "QPushButton:hover { background-color: #6366f1; }"
        )
        self.comparativo_btn.setMinimumHeight(44)
        self.comparativo_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.comparativo_btn.setToolTip(
            "¿Qué necesita este botón?\n"
            "• No requiere cargar archivos aquí primero.\n"
            "• Abre una ventana donde eliges una carpeta con subcarpetas por mes (o agregas meses manuales con Ventas, Balance y/o Gastos) para compararlos en columnas."
        )
        self.comparativo_btn.clicked.connect(self.abrir_comparativo_multimes)

        self.procesar_ventas_btn = QPushButton("📊 Informe Ventas / Balance")
        self.procesar_ventas_btn.setStyleSheet(
            "QPushButton {"
            "  background-color: #059669; color: #ffffff; border-radius: 8px; font-weight: bold; font-size: 11px;"
            "  padding: 8px 12px; border: 1px solid #10b981;"
            "}"
            "QPushButton:hover { background-color: #10b981; }"
            "QPushButton:disabled { background-color: #1a2f2b; color: #3a5c53; border-color: #1a2f2b; }"
        )
        self.procesar_ventas_btn.setMinimumHeight(44)
        self.procesar_ventas_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.procesar_ventas_btn.setToolTip(
            "¿Qué necesita este botón?\n"
            "• MODO 1 (SOLO Balance Odoo): Carga solo 'Balance Odoo' (opcional: + Gastos CC) -> Genera P&G, Otros Ingresos, Taller, 4175/4275 y Costos 61.\n"
            "• MODO 2 (Ventas completo): Carga 'Ventas / Pedidos' (opcional: + Notas Crédito + Balance Odoo + Gastos CC) -> Genera Informe completo por Centro de Costo y Vendedor."
        )
        self.procesar_ventas_btn.clicked.connect(self.procesar_ventas)
        self.procesar_ventas_btn.setEnabled(False)

        self.vista_previa_btn = QPushButton("👁️ Vista Previa Cuentas")
        self.vista_previa_btn.setStyleSheet(
            "QPushButton {"
            "  background-color: #0369a1; color: #ffffff; border-radius: 8px; font-weight: bold; font-size: 11px;"
            "  padding: 8px 12px; border: 1px solid #0ea5e9;"
            "}"
            "QPushButton:hover { background-color: #0284c7; }"
            "QPushButton:disabled { background-color: #132232; color: #475569; border-color: #1e293b; }"
        )
        self.vista_previa_btn.setMinimumHeight(44)
        self.vista_previa_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.vista_previa_btn.setToolTip(
            "¿Para qué sirve este botón?\n"
            "• Abre la Vista Previa en Tiempo Real de TODAS las cuentas del Balance Odoo (41 / 42 / 5 / 61) SIN generar Excel todavía.\n"
            "• Te deja ver qué pasa con cuentas como 42354001, agregar o quitar cuentas de cada cálculo y ver el recálculo al instante."
        )
        self.vista_previa_btn.clicked.connect(lambda: self.abrir_vista_previa_balance(modo_confirmacion=False))
        self.vista_previa_btn.setEnabled(False)

        self.config_btn = QPushButton("⚙️ Reglas (Vendedores / Cuentas)")
        self.config_btn.setProperty("class", "SecondaryButton")
        self.config_btn.setMinimumHeight(44)
        self.config_btn.setFont(QFont("Segoe UI", 10, QFont.Weight.DemiBold))
        self.config_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.config_btn.setToolTip(
            "¿Para qué sirve este botón?\n"
            "• Configura qué vendedores se clasifican en REPUESTOS o VEHÍCULOS JAIME.\n"
            "• Configura qué cuentas PUC (Clase 5) se excluyen de 'Gastos por Centro de Costo'.\n"
            "• Configura reglas permanentes de cuentas del Balance (ej. 42354001, 42957101, 41*, 5*, 61*)."
        )
        self.config_btn.clicked.connect(self.abrir_config_vendedores)

        self.procesar_nc_btn = QPushButton("📄 Reporte Notas Crédito")
        self.procesar_nc_btn.setProperty("class", "SecondaryButton")
        self.procesar_nc_btn.setMinimumHeight(44)
        self.procesar_nc_btn.setFont(QFont("Segoe UI", 10, QFont.Weight.DemiBold))
        self.procesar_nc_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.procesar_nc_btn.setToolTip(
            "¿Qué necesita este botón?\n"
            "• Requiere SOLO el espacio 'Notas Crédito' (Asiento Contable de Odoo con NC/NCC).\n"
            "• No necesitas cargar Ventas ni Balance para usarlo."
        )
        self.procesar_nc_btn.clicked.connect(self.procesar_nc)
        self.procesar_nc_btn.setEnabled(False)

        self.procesar_btn = QPushButton("🎯 Dashboard Pedidos")
        self.procesar_btn.setProperty("class", "PrimaryButton")
        self.procesar_btn.setMinimumHeight(44)
        self.procesar_btn.setFont(QFont("Segoe UI", 10, QFont.Weight.DemiBold))
        self.procesar_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.procesar_btn.setToolTip(
            "¿Qué necesita este botón?\n"
            "• Requiere el archivo 'Pedido de venta (sale.order).xlsx' en el espacio 'Ventas / Pedidos'.\n"
            "• Opcional: 'Notas Crédito' (resta NC) y 'Token / DIAN' (agrega hoja Conciliación DIAN vs Sistema)."
        )
        self.procesar_btn.clicked.connect(self.procesar)
        self.procesar_btn.setEnabled(False)

        self.limpiar_btn = QPushButton("🧹 Limpiar Todo")
        self.limpiar_btn.setProperty("class", "DangerButton")
        self.limpiar_btn.setMinimumHeight(44)
        self.limpiar_btn.setFont(QFont("Segoe UI", 10, QFont.Weight.DemiBold))
        self.limpiar_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.limpiar_btn.setToolTip("Limpia todos los archivos seleccionados y reinicia los resultados.")
        self.limpiar_btn.clicked.connect(self.limpiar_todo)

        btn_layout.addWidget(self.procesar_ventas_btn)
        btn_layout.addWidget(self.vista_previa_btn)
        btn_layout.addWidget(self.comparativo_btn)
        btn_layout.addWidget(self.config_btn)
        btn_layout.addWidget(self.procesar_nc_btn)
        btn_layout.addWidget(self.procesar_btn)
        btn_layout.addWidget(self.limpiar_btn)
        btn_layout.addStretch()
        root.addWidget(btn_container)

        # Opción para activar/desactivar vista previa automática antes de generar Excel
        prev_opt_row = QHBoxLayout()
        prev_opt_row.setContentsMargins(4, 4, 4, 0)
        self.chk_vista_previa_auto = QCheckBox("👁️ Mostrar Vista Previa de cuentas en tiempo real ANTES de generar el Excel (cuando haya Balance Odoo cargado)")
        self.chk_vista_previa_auto.setChecked(True)
        self.chk_vista_previa_auto.setStyleSheet("color: #94a3b8; font-size: 11px;")
        self.chk_vista_previa_auto.setToolTip("Activado: antes de crear el Excel podrás revisar y ajustar cuentas como 42354001 en vivo y confirmar.")
        prev_opt_row.addStretch()
        prev_opt_row.addWidget(self.chk_vista_previa_auto)
        prev_opt_row.addStretch()
        root.addLayout(prev_opt_row)
        root.addSpacing(8)

        # ── Results Card ───────────────────────────────────────
        results_card = QFrame()
        results_card.setStyleSheet(CARD_STYLE)
        results_card_layout = QVBoxLayout(results_card)
        results_card_layout.setContentsMargins(22, 20, 22, 22)
        results_card_layout.setSpacing(10)

        section_lbl2 = QLabel("RESULTADOS")
        section_lbl2.setStyleSheet(SECTION_HEADER_STYLE)
        results_card_layout.addWidget(section_lbl2)

        self.result_text = QTextEdit()
        self.result_text.setObjectName("ResultText")
        self.result_text.setReadOnly(True)
        self.result_text.setMinimumHeight(220)
        self.result_text.setPlaceholderText(
            "El dashboard generado incluira:\n\n"
            "  1. Resumen Ejecutivo  -  KPIs + Ranking de vendedores\n"
            "  2. Clientes por Vendedor  -  Almacen, Factura, Producto, Total\n"
            "  3. Detalle Completo  -  Todos los pedidos con todas las columnas\n"
            "  4. Por Almacen  -  Distribucion de pedidos por punto de venta\n"
            "  5. Top Productos  -  Los 10 mas vendidos\n"
            "  6. Evolucion Semanal  -  Tendencia temporal\n\n"
            "Carga un archivo y haz clic en 'Generar Dashboard'..."
        )
        results_card_layout.addWidget(self.result_text)

        root.addWidget(results_card)
        root.addStretch()

        self.setLayout(root)

    def _actualizar_estado_boton_principal(self):
        """Habilita el botón verde si hay Ventas O si hay solo Balance Odoo, y habilita Vista Previa si hay Balance."""
        if hasattr(self, "vista_previa_btn"):
            self.vista_previa_btn.setEnabled(bool(self.ruta_tb))
        if self.ruta_archivo:
            self.procesar_ventas_btn.setEnabled(True)
            self.procesar_ventas_btn.setText("📊 Generar Informe Ventas (CC)")
            self.procesar_btn.setEnabled(True)
        elif self.ruta_tb:
            self.procesar_ventas_btn.setEnabled(True)
            self.procesar_ventas_btn.setText("⚖️ Generar Informe Solo Balance")
            self.procesar_btn.setEnabled(False)
        else:
            self.procesar_ventas_btn.setEnabled(False)
            self.procesar_ventas_btn.setText("📊 Informe Ventas / Balance")
            self.procesar_btn.setEnabled(False)

    def _obtener_cuentas_balance_cacheadas(self):
        """Lee el Balance Odoo una sola vez y lo cachea por ruta+mtime para vista previa instantánea."""
        if not self.ruta_tb or not os.path.exists(self.ruta_tb):
            return None
        mtime = os.path.getmtime(self.ruta_tb)
        cache = getattr(self, "_tb_cache", None)
        if cache and cache[0] == self.ruta_tb and cache[1] == mtime:
            return cache[2]
        from PyQt6.QtWidgets import QApplication  # type: ignore
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            cuentas = extraer_cuentas_raw_trial_balance(self.ruta_tb)
            self._tb_cache = (self.ruta_tb, mtime, cuentas)
            return cuentas
        finally:
            QApplication.restoreOverrideCursor()

    def abrir_vista_previa_balance(self, modo_confirmacion=False, titulo_accion="Generar Excel"):
        """Abre el configurador y vista previa en tiempo real del Balance Odoo."""
        if not self.ruta_tb or not os.path.exists(self.ruta_tb):
            QMessageBox.information(
                self, "Balance Odoo requerido",
                "Primero carga un archivo en el espacio 'Balance Odoo' para abrir la Vista Previa en Tiempo Real."
            )
            return False
        try:
            cuentas_raw = self._obtener_cuentas_balance_cacheadas()
        except Exception as e:
            QMessageBox.critical(self, "Error leyendo Balance", f"No se pudo leer el Balance Odoo:\n{e}")
            return False
        dlg = VistaPreviaBalanceDialog(
            cuentas_raw,
            nombre_archivo=self.ruta_tb,
            modo_confirmacion=modo_confirmacion,
            titulo_accion=titulo_accion,
            parent=self
        )
        return dlg.exec() == QDialog.DialogCode.Accepted

    def mostrar_guia_archivos(self):
        """Muestra una guía clara de qué informe subir en cada espacio y qué botones funcionan con un solo archivo."""
        guia = (
            "📋 GUÍA RÁPIDA: ¿QUÉ INFORME VA EN CADA ESPACIO?\n"
            "NO necesitas subir los 5 archivos: cada botón usa solo lo que necesita.\n\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            "📂 ESPACIOS DE CARGA:\n"
            "1. Ventas / Pedidos:\n"
            "   • 'informe ventas.xlsx' / Asiento Contable de Ventas (Odoo) → Para Informe de Ventas por Sede/Vendedor.\n"
            "   • 'Pedido de venta (sale.order).xlsx' (Odoo) → Para Dashboard Pedidos.\n\n"
            "2. Notas Crédito (Opcional o SOLO):\n"
            "   • 'Asiento contable (account.move).xlsx' (Odoo) con NC/NCC.\n"
            "   • Funciona SOLO con el botón '📄 Reporte Notas Crédito', o junto a Ventas.\n\n"
            "3. Token / DIAN (Opcional):\n"
            "   • Listado Excel oficial descargado del portal DIAN.\n"
            "   • Se cruza en '🎯 Dashboard Pedidos' para generar 'Conciliación DIAN vs Sistema'.\n\n"
            "4. Balance Odoo (¡FUNCIONA SOLO o con Ventas!):\n"
            "   • 'Trial Balance / Balance de Comprobación por Tercero' exportado de Odoo.\n"
            "   • Si lo cargas SOLO, se activa el botón verde '⚖️ Generar Informe Solo Balance'\n"
            "     (genera P&G del período, Otros Ingresos, Taller, 4175/4275 y Costos 61).\n\n"
            "5. Gastos CC (Opcional):\n"
            "   • Excel 'Gastos por Centro de Costo' con pestañas por sede (Clase 5).\n"
            "   • Complementa el Informe de Ventas o el de Balance.\n\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            "⚡ RESUMEN POR BOTÓN:\n"
            "• 📊 / ⚖️ Botón Verde → Funciona SOLO con Balance Odoo, o completo con Ventas (+ opcionales).\n"
            "• 📄 Reporte Notas Crédito → Funciona SOLO con el espacio 'Notas Crédito'.\n"
            "• 🎯 Dashboard Pedidos → Requiere 'Pedido de venta (sale.order)' (+ opcionales NC y DIAN).\n"
            "• 📅 Comparativo Multi-Mes → No requiere cargar nada aquí; selecciona la carpeta con meses adentro."
        )
        QMessageBox.information(self, "Guía de Archivos y Botones — Conciliador Financiero", guia)

    def cargar_archivo(self):
        file, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar archivo de Ventas (Asiento Contable o Pedidos)",
            "",
            "Archivos Excel (*.xlsx *.xls);;Todos los archivos (*)"
        )
        if file:
            self.ruta_archivo = file
            self.file_path.setText(file)

            fname = os.path.basename(file)
            fsize = os.path.getsize(file) / 1024
            self.info_label.setText(
                f"✓ Archivo Ventas cargado: {fname}   |   {fsize:.1f} KB"
            )
            self.info_label.setVisible(True)

            self._actualizar_estado_boton_principal()

            diag_str = f"📁 Archivo cargado: {fname} ({fsize:.1f} KB)\n"
            try:
                df_prev = _leer_excel_inteligente(file)
                total_rows = len(df_prev)
                cols_low = [str(c).lower().strip() for c in df_prev.columns]
                
                tiene_producto = any('roducto' in c for c in cols_low)
                tiene_cc = any('costo' in c or 'sede' in c for c in cols_low)
                
                col_num = next((c for c in df_prev.columns if any(kw in str(c).lower() for kw in ['número', 'numero', 'factura', 'referencia'])), None)
                n_fact = total_rows
                n_nc = 0
                if col_num:
                    s_nums = df_prev[col_num].astype(str)
                    n_nc = int(s_nums.str.upper().str.contains(r'^NC|^NCC').sum())
                    n_fact = total_rows - n_nc

                if tiene_producto:
                    diag_str += f"\n✅ Tipo detectado: Pedidos de Venta (sale.order) con {total_rows} filas."
                    diag_str += "\n   Listo para generar Dashboard Vendedores con margen y productos."
                elif tiene_cc:
                    diag_str += f"\n✅ Tipo detectado: Facturas y Asientos de Ventas ({total_rows} registros totales)."
                    if n_nc > 0:
                        diag_str += f"\n   • Facturas de venta emitidas: {n_fact}"
                        diag_str += f"\n   • Notas Crédito (NC/NCC): {n_nc}"
                    else:
                        diag_str += f"\n   • Facturas de venta emitidas: {n_fact}"
                    diag_str += "\n   Listo para clasificar por Centro de Costo (Exentas vs Gravadas)."
                else:
                    diag_str += f"\nℹ️ Registros detectados: {total_rows} filas."
            except Exception as e:
                diag_str += f"\nℹ️ Archivo verificado y listo para procesar."

            diag_str += (
                "\n\nPresione cualquiera de los botones de arriba para procesar:\n"
                "  • '📊 Generar Informe de Ventas (Centros de Costo)': Matriz Exentas vs Gravadas\n"
                "  • '🎯 Dashboard Vendedores (Pedidos)': Dashboard integral de facturación"
            )
            self.result_text.setPlainText(diag_str)

    def procesar_ventas(self):
        # VISTA PREVIA ANTES DE GENERAR EXCEL (si hay Balance Odoo y el usuario tiene activada la vista previa)
        if self.ruta_tb and hasattr(self, "chk_vista_previa_auto") and self.chk_vista_previa_auto.isChecked():
            accion_lbl = "Generar Informe Solo Balance" if not self.ruta_archivo else "Generar Informe Ventas + Balance"
            if not self.abrir_vista_previa_balance(modo_confirmacion=True, titulo_accion=accion_lbl):
                return

        # MODO SOLO BALANCE ODOO: si no hay archivo de Ventas pero sí Balance Odoo
        if not self.ruta_archivo and self.ruta_tb:
            self.ruta_salida_ventas, _ = QFileDialog.getSaveFileName(
                self,
                "Guardar Informe Ejecutivo desde Balance Odoo",
                "Informe_Balance_Odoo.xlsx",
                "Archivos Excel (*.xlsx)"
            )
            if not self.ruta_salida_ventas:
                return

            self.result_text.setPlainText(
                "⚖️ Procesando Informe Ejecutivo directamente desde Balance Odoo...\n"
                "• Extrayendo Ingresos Operacionales (41), Devoluciones (4175 / 4275) y Costo de Ventas (61)\n"
                "• Auditando Otros Ingresos (4180 / 4210 / 4225 / 4235 / 4295), Taller y Arriendo UMA\n"
                "• Consolidando Gastos Clase 5 (51 Admin, 52 Ventas, 53 Financieros) y Estado de Resultados...\n"
                "Esto tomará unos segundos."
            )
            self.procesar_ventas_btn.setEnabled(False)
            self.procesar_ventas_btn.setText("⏳ Procesando Balance...")

            self.thread_balance = SoloBalanceWorker(
                self.ruta_tb,
                self.ruta_salida_ventas,
                ruta_gastos=getattr(self, 'ruta_gastos', None)
            )
            self.thread_balance.finished.connect(self.on_success_solo_balance)
            self.thread_balance.error.connect(self.on_error_ventas)
            self.thread_balance.start()
            return

        if not self.ruta_archivo:
            return
        self.ruta_salida_ventas, _ = QFileDialog.getSaveFileName(
            self,
            "Guardar Informe de Ventas por Centro de Costo",
            "Informe_Ventas_Por_Centro_Costo.xlsx",
            "Archivos Excel (*.xlsx)"
        )
        if not self.ruta_salida_ventas:
            return

        self.result_text.setPlainText(
            "Procesando Informe de Ventas por Centro de Costo y Vendedor...\n"
            "• Validando y corrigiendo inconsistencias de sedes y vendedores\n"
            "• Clasificando en Ventas Exentas (0%) vs Gravadas (19%)\n"
            "• Generando matrices con fórmulas vivas de Excel y subtotales por sede...\n"
            "Esto puede tardar unos segundos."
        )
        self.procesar_ventas_btn.setEnabled(False)
        self.procesar_ventas_btn.setText("⏳ Procesando Ventas...")

        self.thread_ventas = InformeVentasWorker(
            self.ruta_archivo,
            self.ruta_salida_ventas,
            ruta_asiento_nc=getattr(self, 'ruta_asiento_nc', None),
            ruta_tb=getattr(self, 'ruta_tb', None),
            ruta_gastos=getattr(self, 'ruta_gastos', None)
        )
        self.thread_ventas.finished.connect(self.on_success_ventas)
        self.thread_ventas.error.connect(self.on_error_ventas)
        self.thread_ventas.start()

    def on_success_solo_balance(self, stats):
        self._actualizar_estado_boton_principal()
        msg = (
            f"🎉 Informe desde Balance Odoo generado con éxito!\n\n"
            f"Resumen Estado de Resultados (Balance Odoo — {stats.get('total_cuentas', 0):,} cuentas):\n"
            f"   • Ingresos Operacionales Brutos (41): ${stats.get('ing_41_bruto', 0):,.2f}\n"
            f"   • (-) Devoluciones en Ventas (4175): -${stats.get('dev_4175_net', 0):,.2f}\n"
            f"   • (=) Ingresos Operacionales Netos: ${stats.get('ing_op_netos', 0):,.2f}\n"
            f"   • (-) Costo de Ventas (Grupo 61): -${stats.get('costo_61', 0):,.2f}\n"
            f"   • (=) Utilidad Bruta Operacional: ${stats.get('utilidad_bruta', 0):,.2f}\n"
            f"   • (-) Gastos Admin (51) + Ventas (52): -${(stats.get('gastos_51', 0) + stats.get('gastos_52', 0)):,.2f}\n"
            f"   • (+) Otros Ingresos Netos (42 + 4180): ${stats.get('otros_ingresos_balance', 0):,.2f}\n"
            f"       - Otros Ingresos Auditados: ${stats.get('otros_ingresos_auditado', 0):,.2f}\n"
            f"       - Liquidación Taller (Auteco/Autotécnica): ${stats.get('liq_taller_total', 0):,.2f}\n"
            f"       - Arriendo UMA: ${stats.get('arriendo_uma', 0):,.2f}\n"
            f"   • (-) Gastos Financieros / No Op. (53): -${stats.get('gastos_53', 0):,.2f}\n"
            f"   • (=) Utilidad Neta del Período: ${stats.get('utilidad_neta', 0):,.2f}\n\n"
            f"Hojas generadas:\n"
            f"   1. Resumen Balance y P&G (Estado de Resultados con fórmulas vivas)\n"
            f"   2. Otros Ingresos y Costos 61 (Desglose auditado)\n"
            f"   3. Detalle Cuentas P&G (Todas las cuentas 41, 42, 51, 52, 53, 61)\n"
            + ("   4. Gastos CC (Adjunto)\n" if stats.get("gastos_incluidos") else "")
            + f"\nGuardado en:\n{stats.get('ruta_guardada', '')}"
        )
        self.result_text.setPlainText(msg)
        try:
            os.startfile(stats['ruta_guardada'])  # type: ignore
        except Exception:
            pass

    def on_success_ventas(self, stats):
        self._actualizar_estado_boton_principal()
        self.procesar_btn.setText("🎯 Dashboard Pedidos")

        nc_info = ""
        bruto_info = ""
        if stats.get('n_facturas_pos', 0) > 0 and stats.get('n_nc_total', 0) > 0:
            bruto_info = (
                f"   • Total Ventas Brutas: ${stats['total_ventas_brutas']:,.0f} ({stats['n_facturas_pos']} facturas)\n"
                f"   • Total Notas Crédito (-): -${abs(stats['total_nc']):,.0f} ({stats['n_nc_total']} notas cruzadas)\n"
            )
        elif stats.get('n_nc_cruzadas', 0) > 0:
            nc_info = f"   • Notas Crédito cruzadas (-): {stats['n_nc_cruzadas']} (-${abs(stats['total_nc_cruzadas']):,.0f})\n"

        msg = (
            f"🎉 Informe de Ventas generado con éxito!\n\n"
            f"Métricas de la Facturación:\n"
            f"   • Documentos procesados: {stats['total_facturas']}\n"
            f"{bruto_info}"
            f"{nc_info}"
            f"   • Total Facturación Neta: ${stats['total_ventas']:,.0f}\n"
            f"   • Ventas Exentas (Tarifa 0%): ${stats['total_exentas']:,.0f} ({stats['pct_exento']*100:.1f}%)\n"
            f"   • Base Gravada (Tarifa 19%): ${stats['total_base_gravada']:,.0f}\n"
            f"   • Total IVA Facturado: ${stats['total_iva']:,.0f}\n"
            f"   • Total Ventas Gravadas: ${stats['total_gravado']:,.0f} ({stats['pct_gravado']*100:.1f}%)\n"
            f"   • Sedes / Centros de Costo: {stats['total_sedes']}\n"
            f"   • Vendedores activos: {stats['total_vendedores']}\n\n"
            f"Hojas generadas en el archivo:\n"
            f"   1. Resumen Ventas CC y Vendedor - Matriz con separación de Ventas Brutas y Notas por vendedor\n"
            f"   2. Consolidado por Sede - Resumen ejecutivo de facturación bruta, notas y tributario\n"
            f"   3. Detalle Ventas - Base de datos completa con factura referenciada y columnas de venta bruta vs nota\n"
            f"   4. Detalle Notas Crédito - Auditoría detallada de cada nota crédito cruzada con su factura de origen\n\n"
            f"Guardado en:\n{stats['ruta_guardada']}"
        )
        if stats.get("tb_cargado"):
            msg += (
                f"\n\nConciliación con Balance Odoo (Otros Ingresos y Taller):\n"
                f"   • Total Otros Ingresos Auditados: ${stats.get('total_otros_ingresos', 0):,.0f}\n"
                f"   • Liquidación Taller (Auteco + Autotécnica): ${stats.get('liq_taller_total', 0):,.0f}\n"
                f"   • Devoluciones Cuenta 4175 (Base NCs): ${stats.get('dev_4175', 0):,.0f}\n"
                f"   • Hoja 'Otros Ingresos y Balance' incluida con éxito en el Excel."
            )
        self.result_text.setPlainText(msg)

        try:
            os.startfile(stats['ruta_guardada'])  # type: ignore
        except Exception:
            pass

    def on_error_ventas(self, err_msg):
        self._actualizar_estado_boton_principal()
        self.procesar_btn.setText("🎯 Dashboard Pedidos")
        err_traducido = self._traducir_error(err_msg)
        self.result_text.setPlainText(f"Error al procesar informe:\n\n{err_traducido}")
        QMessageBox.critical(
            self, "Error", f"No se pudo generar el informe:\n\n{err_traducido}"
        )

    def procesar(self):
        self.ruta_salida, _ = QFileDialog.getSaveFileName(
            self,
            "Guardar Dashboard de Vendedores",
            "Dashboard_Vendedores.xlsx",
            "Archivos Excel (*.xlsx)"
        )
        if not self.ruta_salida:
            return

        self.result_text.setPlainText(
            "Procesando datos...\n"
            "Esto puede tomar unos segundos dependiendo del tamano del archivo."
        )
        self.procesar_btn.setEnabled(False)
        self.procesar_btn.setText("   Procesando...   ")

        self.thread = VendedorWorker(self.ruta_archivo, self.ruta_salida,
                                      ruta_asiento_nc=getattr(self, 'ruta_asiento_nc', None),
                                      ruta_dian=getattr(self, 'ruta_dian', None))
        self.thread.finished.connect(self.on_success)
        self.thread.error.connect(self.on_error)
        self.thread.start()

    def _traducir_error(self, err_msg):
        msg_str = str(err_msg)
        if "Permission denied" in msg_str or "Errno 13" in msg_str:
            import re
            m = re.search(r"'(.*?)'", msg_str)
            fname = os.path.basename(m.group(1)) if m else "el archivo de Excel"
            return (
                f"⚠️ El archivo '{fname}' está actualmente ABIERTO en Microsoft Excel.\n\n"
                "Windows no permite modificar archivos mientras Excel los tiene abiertos.\n\n"
                "Solución fácil:\n"
                "1. Ve a Excel y CIERRA esa ventana.\n"
                "2. Vuelve a pulsar el botón y se generará de inmediato."
            )
        if "is not unique" in msg_str:
            return (
                f"Error de estructura en el archivo Excel: {msg_str}\n\n"
                "Una de las columnas tiene nombre duplicado en el archivo de entrada."
            )
        if "NoneType" in msg_str and "upper" in msg_str:
            return (
                "⚠️ Diagnóstico del archivo: Se detectó una fila donde el Centro de Costo o Vendedor venía en blanco (sin sede asignada).\n\n"
                "El sistema ya se configuró para asignar la sede automáticamente por el vendedor o marcarlo como 'SIN ASIGNAR' para que nunca se interrumpa."
            )
        if "KeyError" in msg_str:
            return (
                f"⚠️ No se encontró una columna requerida en el archivo:\n{msg_str}\n\n"
                "Verifica que el archivo exportado contenga las columnas de Odoo habituales."
            )
        return msg_str

    def on_success(self, stats):
        self.procesar_btn.setEnabled(True)
        self.procesar_btn.setText("   🎯 Dashboard Vendedores (Pedidos)   ")
        self.procesar_ventas_btn.setEnabled(True)

        if stats.get('es_asiento_ventas'):
            self.on_success_ventas(stats)
            return

        if 'ruta_guardada' in stats and stats['ruta_guardada']:
            self.ruta_salida = stats['ruta_guardada']

        v_brutas = stats.get('ventas_brutas', stats['total_ventas'])
        v_nc = stats.get('total_nc', 0.0)
        v_netas = stats.get('ventas_netas', stats['total_ventas'])

        breakdown_str = f"   • Ventas Brutas: ${v_brutas:,.0f}\n"
        if v_nc != 0.0:
            breakdown_str += f"   • Notas Crédito (-): -${abs(v_nc):,.0f}\n"
        breakdown_str += f"   • Ventas Netas: ${v_netas:,.0f}\n"

        hojas_str = (
            f"Hojas generadas en el archivo:\n"
            f"   1. Resumen Ejecutivo (KPIs con Ventas Brutas/NC/Netas + Ranking)\n"
            f"   2. Clientes por Vendedor (Almacen, Factura, Coste, Utilidad)\n"
            f"   3. Detalle Completo (Todos los pedidos con columnas completas)\n"
            f"   4. Por Almacen (Distribucion por punto de venta)\n"
            f"   5. Top Productos (Mas vendidos con margen)\n"
            f"   6. Evolucion Semanal (Tendencia temporal Top 8)"
        )

        dian_info_str = ""
        dian_stats = stats.get('dian_stats', None)
        if dian_stats:
            hojas_str += "\n   7. Conciliación DIAN vs Sistema (Auditoría cruzada Facturas y NC con motivos)"
            iva_str = f" | IVA: ${dian_stats['facturas_iva']:,.0f}" if 'facturas_iva' in dian_stats else ""
            nc_iva_str = f" | IVA: -${dian_stats['nc_iva']:,.0f}" if 'nc_iva' in dian_stats else ""
            neto_iva_str = f" | IVA Neto: ${dian_stats['neto_iva_dian']:,.0f}" if 'neto_iva_dian' in dian_stats else ""
            dif_iva_str = f" (IVA: ${dian_stats['dif_global_iva']:,.0f})" if 'dif_global_iva' in dian_stats else ""
            dian_info_str = (
                f"\n\nConciliación Oficial DIAN (con IVA):\n"
                f"   • Facturas DIAN: {dian_stats['facturas_count']} (${dian_stats['facturas_total']:,.0f}{iva_str})\n"
                f"   • Notas Crédito DIAN: {dian_stats['nc_count']} (-${dian_stats['nc_total']:,.0f}{nc_iva_str})\n"
                f"   • Total Neto DIAN: ${dian_stats['neto_dian']:,.0f}{neto_iva_str}\n"
                f"   • Facturas solo en DIAN (no en pedidos): {dian_stats['solo_dian_count']} (${dian_stats['solo_dian_total']:,.0f})\n"
                f"   • Diferencia global explicada: ${dian_stats['dif_global']:,.0f}{dif_iva_str}"
            )

        aviso_ruta = ""
        if 'ruta_guardada' in stats and stats['ruta_guardada'] != getattr(self, '_ruta_original_pedida', ''):
            if os.path.basename(stats['ruta_guardada']) != "Dashboard_Vendedores.xlsx":
                aviso_ruta = f"\n(Nota: Se guardó con número incremental porque el anterior estaba abierto en Excel)\n"

        msg = (
            f"🎉 Dashboard de Vendedores generado con éxito!\n\n"
            f"Métricas del Dashboard:\n"
            f"{breakdown_str}"
            f"   • Coste total: ${stats['total_coste']:,.0f}\n"
            f"   • Utilidad: ${stats['total_utilidad']:,.0f}\n"
            f"   • Margen real global: {stats['margen_real'] * 100:.1f}%\n"
            f"   • Vendedores activos: {stats['total_vendedores']}\n"
            f"   • Clientes atendidos: {stats['total_clientes']}\n"
            f"   • Pedidos procesados: {stats['total_pedidos']}\n"
            f"   • Top vendedor: {stats['top_vendedor']}\n"
            f"{dian_info_str}\n"
            f"{hojas_str}\n"
            f"{aviso_ruta}"
            f"Guardado en:\n{self.ruta_salida}"
        )
        self.result_text.setPlainText(msg)

        try:
            os.startfile(self.ruta_salida)  # type: ignore
        except Exception:
            pass

    def on_error(self, err_msg):
        self.procesar_btn.setEnabled(True)
        self.procesar_btn.setText("   🎯 Dashboard Vendedores (Pedidos)   ")
        self.procesar_ventas_btn.setEnabled(True)
        err_traducido = self._traducir_error(err_msg)
        self.result_text.setPlainText(f"Error al procesar:\n\n{err_traducido}")
        QMessageBox.critical(
            self, "Archivo Bloqueado en Excel" if "ABIERTO" in err_traducido else "Error",
            f"No se pudo generar el dashboard:\n\n{err_traducido}"
        )

    def cargar_archivo_tb(self):
        file, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar Balance de Comprobación / Trial Balance Odoo",
            "",
            "Archivos Excel (*.xlsx *.xls);;Todos los archivos (*)"
        )
        if file:
            self.ruta_tb = file
            fname = os.path.basename(file)
            self.tb_file_path.setText(fname)
            self._actualizar_estado_boton_principal()
            nota_modo = (
                "✅ Botón '⚖️ Generar Informe Solo Balance' ACTIVADO: puedes generarlo directamente sin necesidad de cargar Ventas."
                if not self.ruta_archivo else
                "✅ Balance listo: se integrará junto con tu archivo de Ventas al pulsar '📊 Generar Informe Ventas (CC)'."
            )
            self.result_text.setPlainText(
                f"⚖️ Balance de Comprobación cargado: {fname}\n\n"
                f"{nota_modo}\n\n"
                "• El sistema extraerá automáticamente:\n"
                "  - Ingresos Operacionales (41), Devoluciones en Ventas (4175) y Costo de Ventas (Grupo 61)\n"
                "  - Cesantías comercial movilidad y repuestos (41800103 / 41800104)\n"
                "  - Comisiones (42253001) e Intereses de financiación (42100501)\n"
                "  - Netforms / Administrativos (42352001) y Arriendo UMA (42354001 - Supermotos UMA)\n"
                "  - Descuentos comerciales condicionados (42104001), Ajuste al peso (42958101) y Sobrantes (42955301)\n"
                "  - Devoluciones Otros Ingresos (grupo 4275*: Débito - Crédito, restando del total)\n"
                "  - Liquidación de Taller (Auteco y Autotécnica bajo 42354001)\n"
                "  - Gastos de Administración (51), Ventas (52) y Financieros (53)"
            )

    def cargar_archivo_gastos(self):
        file, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar Gastos por Centro de Costo (con pestañas por sede)",
            "",
            "Archivos Excel (*.xlsx *.xls);;Todos los archivos (*)"
        )
        if file:
            self.ruta_gastos = file
            fname = os.path.basename(file)
            self.gastos_file_path.setText(fname)
            self.result_text.setPlainText(
                f"📊 Gastos por Centro de Costo cargados: {fname}\n\n"
                "• El sistema integrará las pestañas de sedes (Consolidado, San José, Granada Mobility, San Martín, Villavicencio, Puerto Inírida, Carreño, Granada TVS).\n"
                "• Conciliará los gastos (Clase 5: Administrativos 51, Ventas 52, Financieros 53).\n"
                "• Generará automáticamente las hojas 'Gastos por Centro Costo' y 'Estado de Resultados' con diseño pastel ejecutivo y fórmulas vivas de Excel."
            )

    def cargar_archivo_dian(self):
        file, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar Reporte DIAN / Token",
            "",
            "Archivos Excel (*.xlsx *.xls);;Todos los archivos (*)"
        )
        if file:
            self.ruta_dian = file
            fname = os.path.basename(file)
            self.dian_file_path.setText(fname)
            self.result_text.setPlainText(
                f"Reporte DIAN cargado: {fname}\n\n"
                "• Se filtrarán automáticamente solo Facturas Electrónicas y Notas Crédito (excluyendo nóminas y eventos).\n"
                "• Se generará la hoja 'Conciliación DIAN vs Sistema' con la comparativa de totales, comentarios explicativos "
                "del motivo de las diferencias y las facturas detalladas."
            )

    def cargar_archivo_nc(self):
        file, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar Asiento Contable (para NCC)",
            "",
            "Archivos Excel (*.xlsx *.xls);;Todos los archivos (*)"
        )
        if file:
            self.ruta_asiento_nc = file
            fname = os.path.basename(file)
            self.ncc_file_path.setText(fname)
            self.procesar_nc_btn.setEnabled(True)
            self.result_text.setPlainText(
                f"📄 Notas Crédito cargadas: {fname}\n\n"
                "• Al procesar el Informe de Ventas, estas notas crédito se cruzarán automáticamente por Centro de Costo y Vendedor.\n"
                "• El sistema recuperará el vendedor original de cada factura revertida.\n\n"
                "Opciones disponibles:\n"
                "  1. '📊 Generar Informe de Ventas (Centros de Costo)': Matriz consolidada de Ventas Netas con Notas Crédito cruzadas.\n"
                "  2. '📄 Reporte Notas Crédito': Reporte exclusivo de las Notas Crédito."
            )

    def procesar_nc(self):
        if not self.ruta_asiento_nc:
            return
        self.ruta_salida_nc, _ = QFileDialog.getSaveFileName(
            self,
            "Guardar Reporte de Notas Crédito",
            "Reporte_Notas_Credito.xlsx",
            "Archivos Excel (*.xlsx)"
        )
        if not self.ruta_salida_nc:
            return

        self.result_text.setPlainText(
            "Procesando Notas Crédito desde Asiento Contable...\n"
            "• Filtrando únicamente notas crédito (NCC/NC)\n"
            "• Excluyendo borradores preliminares y cancelados\n"
            "• Recuperando vendedores basándose en el historial de facturación de cada cliente\n"
            "• Aplicando resaltado visual en color ámbar para auditoría...\n"
            "Esto puede tardar unos segundos."
        )
        self.procesar_nc_btn.setEnabled(False)
        self.procesar_nc_btn.setText("   Procesando Notas...   ")

        self.thread_nc = NotasCreditoWorker(self.ruta_asiento_nc, self.ruta_salida_nc)
        self.thread_nc.finished.connect(self.on_success_nc)
        self.thread_nc.error.connect(self.on_error_nc)
        self.thread_nc.start()

    def on_success_nc(self, stats):
        self.procesar_nc_btn.setEnabled(True)
        self.procesar_nc_btn.setText("   📄 Generar Reporte de Notas Crédito   ")

        if 'ruta_guardada' in stats and stats['ruta_guardada']:
            self.ruta_salida_nc = stats['ruta_guardada']

        msg = (
            f"🎉 Reporte de Notas Crédito generado con éxito!\n\n"
            f"Métricas del Reporte:\n"
            f"   • Notas Crédito procesadas (efectivas): {stats['total_nc']}\n"
            f"   • Vendedores asignados por Cliente: {stats['nc_recuperadas']} (resaltadas en ámbar en el Excel)\n"
            f"   • Notas excluidas (Borrador / Cancelado): {stats['nc_excluidas']}\n"
            f"   • Total Devoluciones NC: ${abs(stats['total_total']):,.0f}\n"
            f"   • Base Imponible NC: ${abs(stats['total_base']):,.0f}\n"
            f"   • Vendedores con NC: {stats['total_vendedores']}\n"
            f"   • Ticket promedio NC: ${abs(stats['ticket_prom']):,.0f}\n\n"
            f"Hojas generadas en el archivo:\n"
            f"   1. Resumen NCC  -  KPIs, ranking de vendedores y gráfica de distribución\n"
            f"   2. Detalle NCC  -  Listado completo de notas con columna 'Origen Vendedor' y alertas en ámbar\n"
            f"   3. Por Vendedor  -  Agrupado por vendedor con desglose de clientes\n\n"
            f"Guardado en:\n{self.ruta_salida_nc}"
        )
        self.result_text.setPlainText(msg)

        try:
            os.startfile(self.ruta_salida_nc)  # type: ignore
        except Exception:
            pass

    def on_error_nc(self, err_msg):
        self.procesar_nc_btn.setEnabled(True)
        self.procesar_nc_btn.setText("   📄 Generar Reporte de Notas Crédito   ")
        err_traducido = self._traducir_error(err_msg)
        self.result_text.setPlainText(f"Error al procesar notas crédito:\n\n{err_traducido}")
        QMessageBox.critical(
            self, "Archivo Bloqueado en Excel" if "ABIERTO" in err_traducido else "Error",
            f"No se pudo generar el reporte de notas crédito:\n\n{err_traducido}"
        )

    def abrir_comparativo_multimes(self):
        """Abre el diálogo de consolidación y comparativo multi-mes."""
        periodo_ini = None
        if self.ruta_archivo or self.ruta_tb or self.ruta_gastos:
            periodo_ini = {
                'periodo': getattr(self, '_periodo_detectado', None) or 'PERÍODO ACTUAL',
                'ventas': self.ruta_archivo,
                'balance': self.ruta_tb,
                'gastos': self.ruta_gastos
            }
        dlg = DialogoComparativoMultiMes(self, periodo_inicial=periodo_ini)
        dlg.exec()

    def abrir_config_vendedores(self):
        dlg = ConfigVendedoresDialog(self)
        dlg.exec()

    def limpiar_todo(self):
        """Limpia todas las rutas, campos de texto y resultados para empezar desde cero."""
        self.ruta_archivo = ""
        self.ruta_salida = ""
        self.ruta_salida_ventas = ""
        self.ruta_asiento_nc = ""
        self.ruta_salida_nc = ""
        self.ruta_dian = ""
        self.ruta_tb = ""
        self.ruta_gastos = ""
        self._tb_cache = None
        self.file_path.clear()
        self.tb_file_path.clear()
        self.gastos_file_path.clear()
        self.ncc_file_path.clear()
        self.dian_file_path.clear()
        self.info_label.setText("")
        self.info_label.setVisible(False)
        self.result_text.clear()
        self._actualizar_estado_boton_principal()
        self.procesar_btn.setText("🎯 Dashboard Pedidos")
        self.procesar_nc_btn.setEnabled(False)
        self.procesar_nc_btn.setText("📄 Reporte Notas Crédito")
