import os
import re
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook


def sanitize_filename(name: str, max_len: int = 200) -> str:
    if not isinstance(name, str):
        name = str(name)
    # Replace invalid Windows filename characters with '-'
    name = name.strip()
    # Characters invalid on Windows: <>:"/\\|?* and control chars
    name = re.sub(r'[<>:\\"/\\|?*\x00-\x1f]', '-', name)
    # Collapse multiple spaces and hyphens
    name = re.sub(r'\s+', ' ', name)
    name = re.sub(r'-{2,}', '-', name)
    # Trim length
    if len(name) > max_len:
        name = name[:max_len].rstrip()
    return name


def _get_unique_approvers(df: pd.DataFrame, column: str):
    if column not in df.columns:
        return set()
    s = df[column].dropna().astype(str).str.strip()
    s = s[s != '']
    return set(s.unique())


def process_file(caminho_arquivo: str = r"C:\Dividindo\INVOICE OFFSHORE.xlsx", pasta_saida: str | None = None):
    print(f"Lendo arquivo: {caminho_arquivo}")
    try:
        df_remuneracao = pd.read_excel(caminho_arquivo, sheet_name='Remuneração', engine='openpyxl')
        df_beneficios = pd.read_excel(caminho_arquivo, sheet_name='Benefícios', engine='openpyxl')
        df_notas_debito = pd.read_excel(caminho_arquivo, sheet_name='Notas de Débito', engine='openpyxl')
    except FileNotFoundError:
        print(f"Arquivo não encontrado: {caminho_arquivo}")
        return
    except Exception as e:
        print(f"Erro ao ler o arquivo: {e}")
        return

    if pasta_saida:
        os.makedirs(pasta_saida, exist_ok=True)
        out_dir = pasta_saida
    else:
        out_dir = os.getcwd()

    data_atual = datetime.now()
    mes_ano = data_atual.strftime("%m-%Y")

    aprovadores_rem = _get_unique_approvers(df_remuneracao, 'Aprovador Responsável')
    aprovadores_ben = _get_unique_approvers(df_beneficios, 'Aprovador')
    aprovadores_notas = _get_unique_approvers(df_notas_debito, 'Aprovador')

    todos_aprovadores = aprovadores_rem | aprovadores_ben | aprovadores_notas

    todos_aprovadores = {a for a in todos_aprovadores if a and str(a).strip() != ''}

    print(f"Encontrados {len(todos_aprovadores)} aprovadores únicos")

    if len(todos_aprovadores) == 0:
        print("Nenhum aprovador encontrado nas abas especificadas. Saindo.")
        return

    total_created = 0
    for aprovador in sorted(todos_aprovadores):
        nome_limpo = sanitize_filename(aprovador)
        nome_arquivo = f"Medição PRIO - {mes_ano} - {nome_limpo}.xlsx"
        caminho_saida = os.path.join(out_dir, nome_arquivo)

        # Build masks safely (handle missing columns)
        if 'Aprovador Responsável' in df_remuneracao.columns:
            mask_rem = df_remuneracao['Aprovador Responsável'].notna() & (df_remuneracao['Aprovador Responsável'].astype(str).str.strip() == str(aprovador))
            remuneracao_filtrado = df_remuneracao[mask_rem].copy()
        else:
            remuneracao_filtrado = pd.DataFrame(columns=df_remuneracao.columns)

        if 'Aprovador' in df_beneficios.columns:
            mask_ben = df_beneficios['Aprovador'].notna() & (df_beneficios['Aprovador'].astype(str).str.strip() == str(aprovador))
            beneficios_filtrado = df_beneficios[mask_ben].copy()
        else:
            beneficios_filtrado = pd.DataFrame(columns=df_beneficios.columns)

        if 'Aprovador' in df_notas_debito.columns:
            mask_not = df_notas_debito['Aprovador'].notna() & (df_notas_debito['Aprovador'].astype(str).str.strip() == str(aprovador))
            notas_debito_filtrado = df_notas_debito[mask_not].copy()
        else:
            notas_debito_filtrado = pd.DataFrame(columns=df_notas_debito.columns)

        try:
            with pd.ExcelWriter(caminho_saida, engine='openpyxl') as writer:
                remuneracao_filtrado.to_excel(writer, sheet_name='Remuneração', index=False)
                beneficios_filtrado.to_excel(writer, sheet_name='Benefícios', index=False)
                notas_debito_filtrado.to_excel(writer, sheet_name='Notas de Débito', index=False)
                # After writing dataframes, insert formulas into the 'Remuneração' sheet
                total_created += 1
                print(f"Criado: {nome_arquivo} — Rem: {len(remuneracao_filtrado)} | Ben: {len(beneficios_filtrado)} | Notas: {len(notas_debito_filtrado)}")
            # Inserir fórmulas em português na aba 'Remuneração' (somente para as colunas solicitadas)
            try:
                wb = load_workbook(caminho_saida)
                if 'Remuneração' in wb.sheetnames:
                    ws = wb['Remuneração']

                    # Mapeamento de cabeçalhos para templates de fórmulas (usando {row})
                    # Use English function names and dot decimals when writing formulas programmatically.
                    # Excel will display localized names to the user.
                    formulas = {
                        'Remun. Total (+ 130,10%)': '=SUM(F{row}:AA{row})',
                        '20% INSS Empresa': '={remun_col}{row}*0.2',
                        '5,8% INSS Terceiros (Sesc, Senac, Sebrae, Sal. Educação)': '={remun_col}{row}*0.058',
                        '3% SAT - Seguro Acidente de Trabalho': '={remun_col}{row}*0.03',
                        '8% FGTS': '=({remun_col}{row})*0.08',
                        'Férias (1 mês + 1/3)': '=({remun_col}{row})*0.121212121212121',
                        '13o Salário (8,33%)': '=({remun_col}{row})*0.0833',
                        'Encargos sociais sobre férias e 13o': '=({remun_col}{row})*0.0715555',
                        'FGTS 13o e aviso': '=({remun_col}{row})*0.0186',
                        'Multa FGTS': '=({remun_col}{row}+AG{row}+AH{row})*0.08*0.4',
                        # 0,054% = 0.00054
                        'Seguro de Vida': '={remun_col}{row}*36*0.00054',
                        'Sub Total': '=SUM(AB{row}:AL{row})',
                        'Aldelia FEE 5,98%': '=(AM{row})*0.0598',
                        'Subtotal + Fee': '=AM{row}+AN{row}',
                        'PIS (1,65%)': '=AS{row}*0.0165',
                        'COFINS(7,6%)': '=AS{row}*0.076',
                        'ISS (5%)': '=AS{row}*0.05',
                        'TOTAL': '=AO{row}/(1-0.1425)'
                    }

                    # Construir mapeamento de cabeçalhos existentes na planilha para letras de coluna
                    header_col = {}
                    for cell in list(ws[1]):
                        if cell.value is None:
                            continue
                        header_col[str(cell.value).strip()] = cell.column_letter

                    # Determine letter for Remun. Total column if present, else default to 'AB'
                    remun_letter = header_col.get('Remun. Total (+ 130,10%)', 'AB')

                    # Número de linhas de dados escritos (assumimos que pandas escreveu somente as linhas filtradas)
                    max_data_rows = ws.max_row

                    # Escrever fórmulas por linha para os cabeçalhos especificados
                    for row in range(2, max_data_rows + 1):
                        for header, template in formulas.items():
                            # Determinar coluna destino: a coluna com o mesmo cabeçalho
                            if header in header_col:
                                target_col = header_col[header]
                            else:
                                # criar novo cabeçalho na próxima coluna disponível
                                next_col_idx = ws.max_column + 1
                                target_col = ws.cell(row=1, column=next_col_idx).column_letter
                                ws.cell(row=1, column=next_col_idx, value=header)
                                header_col[header] = target_col

                            # Substituir placeholder {remun_col} pelo letter real
                            formula_str = template.format(row=row, remun_col=remun_letter)
                            # Escrever fórmula na célula destino
                            ws[f"{target_col}{row}"] = formula_str

                    wb.save(caminho_saida)
            except Exception as e:
                print(f"Erro ao inserir fórmulas em '{caminho_saida}': {e}")
        except Exception as e:
            print(f"Falha ao criar '{caminho_saida}': {e}")

    print(f"\nProcesso concluído! Arquivos criados: {total_created}")


if __name__ == '__main__':
    # Caminho padrão (conforme solicitado). Altere se necessário.
    arquivo_entrada = r"C:\Dividindo\INVOICE OFFSHORE.xlsx"
    # Para salvar em pasta específica, defina `pasta_saida` abaixo, por exemplo:
    pasta_saida = r"C:\Dividindo\Arquivos Separados"

    process_file(caminho_arquivo=arquivo_entrada, pasta_saida=pasta_saida)