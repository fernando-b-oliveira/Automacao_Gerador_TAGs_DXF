# 📐 CAD Tag Generator (OCR & Matching Espacial em `.DXF`)

> **Case A3 Completo (Diagnóstico, Cronometragem, Ishikawa e PDCA):** [`Case_A3_Melhoria_Continua_TAGs`](https://github.com/fernando-b-oliveira/Case_A3_Melhoria_Continua_TAGs)

Motor em Python (modo *headless*, estritamente somente-leitura) que lê Ordens de Serviço em PDF via **PyMuPDF / PaddleOCR** e executa cruzamento geométrico analítico (ponto-em-polígono) sobre plantas vetoriais AutoCAD (`.dxf`) com **ezdxf**.

## 📊 Impacto Medido (Antes × Depois)
- **Processo manual (antes):** **12–15 min/documento** (volume médio de **70–90 docs/mês**).
- **Processo padronizado (depois):** **<3 s de processamento** (~**15–20 s de ciclo total com conferência visual rápida**).
- **Economia mensal (faixa típica):** **~15–20 horas/mês** (intervalo teórico de 14–22 h/mês conforme mix de documentos), eliminando erros manuais de classificação de setor.

## 📁 Estrutura Organizada
- `src/extrator_pdf_ocr.py` — Extração de endereços e coordenadas via OCR.
- `src/extrator_pdf_manual.py` — Parser direto de ordens de serviço em PDF.
- `src/gerador_tags_pipeline.py` — Pipeline principal de matching ponto-em-polígono sobre `.dxf`.
- `src/gerador_tags_json.py` — Exportação estruturada em JSON para integração.

> *Aviso de Segurança: Repositório público higienizado — dados internos, caminhos locais e plantas reais não estão versionados.*
