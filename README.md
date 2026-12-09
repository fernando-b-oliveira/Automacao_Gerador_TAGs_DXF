# 📐 CAD Tag Generator (OCR & Matching Espacial em `.DXF`)

> **Case A3 Completo (Diagnóstico, Cronometragem, Ishikawa e PDCA):** [`Case_A3_Melhoria_Continua_TAGs`](https://github.com/fernando-b-oliveira/Case_A3_Melhoria_Continua_TAGs)

Motor em Python (modo *headless*, estritamente somente-leitura) que lê Ordens de Serviço em PDF via **PyMuPDF / PaddleOCR** e executa cruzamento geométrico analítico (ponto-em-polígono) sobre plantas vetoriais AutoCAD (`.dxf`) com **ezdxf**.

## 📊 Impacto Medido (Antes × Depois)
- **Tempo de ciclo por documento:** **12–15 minutos → <3 segundos** (cronometragem comparativa em documentos de referência antes e depois da padronização).
- **Economia mensal:** **~15 a 20 horas/mês** em demanda regular, eliminando erros manuais de classificação de setor.

## 📁 Estrutura Organizada
- `src/extrator_pdf_ocr.py` — Extração de endereços e coordenadas via OCR.
- `src/extrator_pdf_manual.py` — Parser direto de ordens de serviço em PDF.
- `src/gerador_tags_pipeline.py` — Pipeline principal de matching ponto-em-polígono sobre `.dxf`.
- `src/gerador_tags_json.py` — Exportação estruturada em JSON para integração.

> *Aviso de Segurança: Repositório público higienizado — dados internos, caminhos locais e plantas reais não estão versionados.*
