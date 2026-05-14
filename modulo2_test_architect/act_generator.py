import json
import datetime
import sys
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

class QAExecutiveReportGenerator:
    def __init__(self, ai_json_path, human_json_path, output_dir):
        self.ai_data = self._load_json(ai_json_path)
        self.human_data = self._load_json(human_json_path)
        self.output_dir = Path(output_dir)
        self.doc = Document()
        
        self.PRIMARY_COLOR = RGBColor(44, 62, 80)
        self.SECONDARY_COLOR = RGBColor(52, 73, 94)
        self.output_dir.mkdir(parents=True, exist_ok=True)

    def _load_json(self, path):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception as e:
            print(f"[-] Error al leer JSON en {path}: {e}")
            sys.exit(1)

    def set_cell_background(self, cell, fill):
        shading_elm = OxmlElement('w:shd')
        shading_elm.set(qn('w:fill'), fill)
        cell._tc.get_or_add_tcPr().append(shading_elm)

    def add_spacing(self, num_lines=1):
        for _ in range(num_lines):
            self.doc.add_paragraph()

    def create_cover(self):
        self.add_spacing(2)
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run("ACTA EJECUTIVA DE VALIDACIÓN FUNCIONAL")
        run.bold = True
        run.font.size = Pt(26)
        run.font.color.rgb = self.PRIMARY_COLOR

        self.add_spacing(6)
        table = self.doc.add_table(rows=5, cols=2)
        table.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        info = [
            ("Pipeline Run ID:", str(self.human_data.get("pipeline_run_id", "N/A"))),
            ("Agente Generador:", f"{self.human_data.get('agent_name')} v{self.human_data.get('agent_version')}"),
            ("Fecha Ejecución:", self.human_data.get("created_at", "N/A")[:10]),
            ("Estado:", "REVISADO Y APROBADO"),
            ("Clasificación:", "Confidencial Empresarial")
        ]
        
        for i, (k, v) in enumerate(info):
            table.cell(i, 0).text = k
            table.cell(i, 1).text = v
            paragraph = table.cell(i, 0).paragraphs[0]
            if not paragraph.runs: paragraph.add_run()
            paragraph.runs[0].bold = True
        
        self.doc.add_page_break()

    # --- 2. RESUMEN EJECUTIVO DINÁMICO ---
    def add_executive_summary(self):
        self.doc.add_heading('1. Resumen Ejecutivo', level=1)
        
        # Extracción de métricas dinámicas
        features = self.human_data.get("features", [])
        total_features = len(features)
        total_scenarios = self.human_data.get('total_scenarios', 0)
        positives = self.human_data.get('total_positive', 0)
        negatives = self.human_data.get('total_negative', 0)
        
        # Construcción de narrativa basada en el JSON
        p = self.doc.add_paragraph()
        p.add_run(f"Tras el análisis del pipeline {self.human_data.get('pipeline_run_id')}, se certifica la validación de ")
        p.add_run(f"{total_features} funcionalidades principales").bold = True
        p.add_run(", las cuales comprenden un total de ")
        p.add_run(f"{total_scenarios} escenarios de prueba").bold = True
        p.add_run(". Esta batería de pruebas se distribuye en ")
        p.add_run(f"{positives} casos de éxito (Happy Paths)").bold = True
        p.add_run(" y ")
        p.add_run(f"{negatives} escenarios de error o alternos").bold = True
        p.add_run(", asegurando una cobertura integral bajo el estándar ISO 25010.")

        self.add_spacing(1)
        table = self.doc.add_table(rows=1, cols=3)
        metrics = [
            f"Funcionalidades: {total_features}",
            f"Happy Paths: {positives}",
            f"Edge Cases: {negatives}"
        ]
        for i, text in enumerate(metrics):
            cell = table.cell(0, i)
            cell.text = text
            self.set_cell_background(cell, "F2F2F2")
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    def add_functional_details(self):
        self.doc.add_heading('2. Detalle de Alcance y Escenarios de Prueba', level=1)
        for feature in self.human_data.get("features", []):
            self.doc.add_heading(f"Funcionalidad: {feature.get('name')}", level=2)
            self.doc.add_paragraph(feature.get('description', ''))
            
            table = self.doc.add_table(rows=1, cols=3)
            table.style = 'Table Grid'
            hdr_cells = table.rows[0].cells
            hdrs = ["Nombre del Escenario", "Tipo", "ISO 25010"]
            
            for i, h in enumerate(hdrs):
                hdr_cells[i].text = h
                self.set_cell_background(hdr_cells[i], "2C3E50")
                run = hdr_cells[i].paragraphs[0].runs[0]
                run.font.color.rgb = RGBColor(255, 255, 255)
                run.bold = True

            for sc in feature.get("scenarios", []):
                row_cells = table.add_row().cells
                row_cells[0].text = sc.get("name", "N/A")
                row_cells[1].text = sc.get("scenario_type", "N/A")
                row_cells[2].text = sc.get("quality_characteristic", "N/A")

    def add_human_review_log(self):
        self.doc.add_heading('3. Registro de Auditoría y Validación Humana', level=1)
        history = self.human_data.get("review", {}).get("change_history", [])
        if not history:
            self.doc.add_paragraph("Validación técnica completada sin observaciones críticas adicionales.")
            return

        table = self.doc.add_table(rows=1, cols=3)
        table.style = 'Table Grid'
        hdr_cells = table.rows[0].cells
        for i, h in enumerate(["Fecha / Hora", "Revisor", "Acción y Notas"]):
            hdr_cells[i].text = h
            self.set_cell_background(hdr_cells[i], "D9D9D9")

        for entry in history:
            row_cells = table.add_row().cells
            row_cells[0].text = entry.get("timestamp", "N/A").replace("T", " ")[:16]
            row_cells[1].text = entry.get("reviewer", "N/A")
            row_cells[2].text = entry.get("notes", "Aceptado")

    def add_signatures(self):
        self.doc.add_page_break()
        self.doc.add_heading('4. Firmas de Aprobación', level=1)
        self.add_spacing(4)
        table = self.doc.add_table(rows=1, cols=2)
        table.width = Inches(6)
        
        f1 = table.cell(0, 0).paragraphs[0]
        f1.text = "__________________________\nIng. Jonatan Benavides\nEspecialista QA"
        f1.alignment = WD_ALIGN_PARAGRAPH.CENTER

        f2 = table.cell(0, 1).paragraphs[0]
        f2.text = "__________________________\nLíder de Proyecto / Cliente\nAprobación Final"
        f2.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def generate(self):
        p_id = self.human_data.get('pipeline_run_id', 'REPORTE')
        final_path = self.output_dir / f"Acta_Validacion_QA_{p_id}.docx"
        
        self.create_cover()
        self.add_executive_summary()
        self.add_functional_details()
        self.add_human_review_log()
        self.add_signatures()
        
        self.doc.save(final_path)
        print(f"\n[+] ÉXITO: Documento generado en: {final_path}")

if __name__ == "__main__":
    print("="*65)
    print("SISTEMA DE GENERACIÓN DE ACTAS QA - ESPECIALIZACIÓN")
    print("="*65)
    path_ai = input("\nRuta JSON Original (IA): ").strip('"').strip()
    path_human = input("Ruta JSON Revisado (Humano): ").strip('"').strip()
    output_path = r"C:\Users\Jonatan Benavides\OneDrive\Documentos\ESPECIALIZACION\AUTOMATIZACION DE PRUEBAS\QualityAI\modulo2_test_architect\output\acts"
    
    if Path(path_ai).exists() and Path(path_human).exists():
        generator = QAExecutiveReportGenerator(path_ai, path_human, output_path)
        generator.generate()
    else:
        print("\n[-] Error: Verifique las rutas de los archivos.")