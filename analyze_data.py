#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Análise Completa da Planilha FUNDAÇÃO EMPRESARIAL
Fase 1: Descoberta da estrutura e carregamento completo dos dados
"""

import openpyxl
import json
from collections import defaultdict

def analyze_spreadsheet():
    """Carrega e analisa todas as abas da planilha"""
    
    file_path = '/vercel/sandbox/uploads/FUNDAÇÃO EMPRESARIAL.xlsx'
    
    print("=" * 80)
    print("FASE 1: CARREGAMENTO E DESCOBERTA DA ESTRUTURA")
    print("=" * 80)
    
    # Carregar workbook
    wb = openpyxl.load_workbook(file_path, data_only=True)
    
    analysis = {
        'total_sheets': len(wb.sheetnames),
        'sheets': {},
        'summary': {}
    }
    
    print(f"\n📊 Total de abas encontradas: {len(wb.sheetnames)}")
    print("\n" + "=" * 80)
    
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        
        # Contar linhas e colunas com dados
        max_row = ws.max_row
        max_col = ws.max_column
        
        # Extrair todos os dados
        data = []
        for row in ws.iter_rows(min_row=1, max_row=max_row, values_only=True):
            # Filtrar linhas completamente vazias
            if any(cell is not None and str(cell).strip() != '' for cell in row):
                data.append(list(row))
        
        # Identificar colunas com conteúdo
        non_empty_cols = set()
        for row in data:
            for idx, cell in enumerate(row):
                if cell is not None and str(cell).strip() != '':
                    non_empty_cols.add(idx)
        
        analysis['sheets'][sheet_name] = {
            'total_rows': len(data),
            'total_columns': max_col,
            'non_empty_columns': len(non_empty_cols),
            'data': data
        }
        
        print(f"\n📄 Aba: {sheet_name}")
        print(f"   ├─ Linhas com dados: {len(data)}")
        print(f"   ├─ Colunas totais: {max_col}")
        print(f"   └─ Colunas com conteúdo: {len(non_empty_cols)}")
    
    # Salvar análise inicial
    with open('/vercel/sandbox/analysis_phase1.json', 'w', encoding='utf-8') as f:
        # Converter para formato serializável
        serializable_analysis = {
            'total_sheets': analysis['total_sheets'],
            'sheets': {
                name: {
                    'total_rows': info['total_rows'],
                    'total_columns': info['total_columns'],
                    'non_empty_columns': info['non_empty_columns']
                }
                for name, info in analysis['sheets'].items()
            }
        }
        json.dump(serializable_analysis, f, ensure_ascii=False, indent=2)
    
    print("\n" + "=" * 80)
    print("✅ Fase 1 concluída! Estrutura descoberta e salva em analysis_phase1.json")
    print("=" * 80)
    
    return analysis

if __name__ == "__main__":
    analysis = analyze_spreadsheet()
