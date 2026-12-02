import pandas as pd
import pdfplumber
import PyPDF2
import re
from io import BytesIO
try:
    from tabula import read_pdf
    TABULA_AVAILABLE = True
except ImportError:
    TABULA_AVAILABLE = False
import subprocess

class PdfExtractor:
    """Base class for PDF extractors"""
    def extract(self, file_path):
        raise NotImplementedError("Subclasses must implement extract method")

class PdfPlumberExtractor(PdfExtractor):
    """Extract tables using pdfplumber"""
    def extract(self, file_path):
        tabelas = []
        try:
            with pdfplumber.open(file_path) as pdf:
                for i, page in enumerate(pdf.pages, start=1):
                    tables = page.extract_tables()
                    for j, table in enumerate(tables, start=1):
                        if table:
                            # Clean table data
                            cleaned_table = []
                            for row in table:
                                # Filter out None values and replace with empty string
                                cleaned_row = [cell if cell is not None else "" for cell in row]
                                # Only add rows that have at least one non-empty cell
                                if any(str(c).strip() for c in cleaned_row):
                                    cleaned_table.append(cleaned_row)
                            
                            if len(cleaned_table) > 1:
                                df = pd.DataFrame(cleaned_table[1:], columns=cleaned_table[0])
                                tabelas.append(df)
        except Exception as e:
            print(f"Error in PdfPlumberExtractor: {e}")
        return tabelas

class TabulaExtractor(PdfExtractor):
    """Extract tables using tabula-py"""
    def __init__(self, mode="lattice"):
        self.mode = mode # lattice, stream, or auto

    def check_java(self):
        try:
            subprocess.run(['java', '-version'], capture_output=True, text=True)
            return True
        except FileNotFoundError:
            return False

    def extract(self, file_path):
        if not self.check_java():
            raise EnvironmentError("Java not found. Tabula requires Java.")
            
        if not TABULA_AVAILABLE:
            raise ImportError("tabula-py not installed.")

        tabelas = []
        try:
            if self.mode == "lattice":
                tabelas = read_pdf(file_path, pages='all', lattice=True)
            elif self.mode == "stream":
                tabelas = read_pdf(file_path, pages='all', stream=True)
            else: # auto
                try:
                    tabelas = read_pdf(file_path, pages='all', lattice=True)
                    if not tabelas or all(df.empty for df in tabelas):
                        raise Exception("Empty lattice result")
                except:
                    tabelas = read_pdf(file_path, pages='all', stream=True)
        except Exception as e:
            print(f"Error in TabulaExtractor: {e}")
        
        # Filter empty dataframes
        if tabelas:
            tabelas = [df for df in tabelas if not df.empty]
            
        return tabelas

class TextExtractor(PdfExtractor):
    """Extract structured data from text using regex"""
    def extract(self, file_path):
        try:
            with open(file_path, 'rb') as file:
                reader = PyPDF2.PdfReader(file)
                texto_completo = ""
                for page in reader.pages:
                    text = page.extract_text()
                    if text:
                        texto_completo += text + "\n"
            
            linhas = texto_completo.split('\n')
            return self._process_text(linhas)
        except Exception as e:
            print(f"Error in TextExtractor: {e}")
            return []

    def _process_text(self, linhas):
        # ... logic from extrair_texto_estruturado ...
        # Copied from original app.py and adapted
        dados_pedido = {
            'Informações Gerais': [],
            'Produtos': []
        }
        
        # --- EXTRAÇÃO DE INFORMAÇÕES GERAIS ---
        info_geral = {}
        for linha in linhas:
            linha_limpa = linha.strip()
            
            # Número do Pedido
            if 'Número do Pedido' in linha_limpa or 'Pedido:' in linha_limpa:
                match = re.search(r'(?:Número do Pedido:|Pedido:)\s*(\d+)', linha_limpa)
                if match:
                    info_geral['Número do Pedido'] = match.group(1)
            
            # Fornecedor
            if 'Fornecedor:' in linha_limpa:
                match = re.search(r'Fornecedor:\s*\d+\s*(.+?)(?:,\s*CNPJ|$)', linha_limpa)
                if match:
                    info_geral['Fornecedor'] = match.group(1).strip()
            
            # CNPJ Fornecedor
            if 'CNPJ:' in linha_limpa and 'Fornecedor' in linha_limpa:
                match = re.search(r'CNPJ:\s*([\d\.\/\-]+)', linha_limpa)
                if match:
                    info_geral['CNPJ Fornecedor'] = match.group(1)
            
            # Empresa
            if 'Empresa:' in linha_limpa and 'CNPJ' not in linha_limpa:
                match = re.search(r'Empresa:\s*\d+\s*(.+?)(?:,|$)', linha_limpa)
                if match:
                    info_geral['Empresa'] = match.group(1).strip()
            
            # Datas
            if 'Dt. Pedido' in linha_limpa:
                match = re.search(r'Dt\.\s*Pedido:\s*([\d\/]+)', linha_limpa)
                if match:
                    info_geral['Data Pedido'] = match.group(1)
            
            if 'Dt. Entrega' in linha_limpa:
                match = re.search(r'Dt\.\s*Entrega:\s*([\d\/]+)', linha_limpa)
                if match:
                    info_geral['Data Entrega'] = match.group(1)
            
            # Forma de Pagamento
            if 'Forma Pgto' in linha_limpa or 'Forma de Pagamento' in linha_limpa:
                match = re.search(r'Forma\s+Pgto:\s*(.+?)(?:,\s*Espécie|$)', linha_limpa)
                if match:
                    info_geral['Forma Pagamento'] = match.group(1).strip()
            
            # Frete
            if 'Frete:' in linha_limpa and 'Forma' not in linha_limpa:
                match = re.search(r'Frete:\s*(\w+)', linha_limpa)
                if match:
                    info_geral['Frete'] = match.group(1)
        
        if info_geral:
            for chave, valor in info_geral.items():
                dados_pedido['Informações Gerais'].append({
                    'Campo': chave,
                    'Valor': valor
                })
        
        # --- EXTRAÇÃO DE PRODUTOS ---
        idx_header = -1
        for i, linha in enumerate(linhas):
            if 'Código' in linha and 'Descrição' in linha and ('Qtde' in linha or 'Quantidade' in linha):
                idx_header = i
                break
        
        if idx_header != -1:
            for i in range(idx_header + 1, len(linhas)):
                linha = linhas[i].strip()
                if any(x in linha.lower() for x in ['recebimento', 'comprador', 'vendedor', 'obrigatório', '---', 'pg:']):
                    break
                if not linha or len(linha) < 10:
                    continue
                
                partes = re.split(r'\s{2,}', linha)
                if len(partes) >= 3:
                    produto = {}
                    if partes[0].isdigit():
                        produto['Código'] = partes[0]
                    for parte in partes:
                        if parte.isdigit() and len(parte) >= 12:
                            produto['Código Barras'] = parte
                            break
                    descricoes = [p for p in partes if not p.replace('.', '').replace(',', '').isdigit() and len(p) > 3]
                    if descricoes:
                        produto['Descrição'] = ' '.join(descricoes[:2])
                        if len(descricoes) > 2:
                            produto['Marca'] = descricoes[2]
                    for parte in partes:
                        if ',' in parte or '.' in parte:
                            try:
                                num_str = parte.replace('.', '').replace(',', '.')
                                num = float(num_str)
                                if num < 10000:
                                    produto['Quantidade'] = parte
                                    break
                            except:
                                pass
                    valores = []
                    for p in partes:
                        if ',' in p or '.' in p:
                            try:
                                if ',' in p: partes_decimal = p.split(',')
                                else: partes_decimal = p.split('.')
                                if len(partes_decimal) == 2 and len(partes_decimal[1]) >= 2:
                                    valores.append(p)
                            except: pass
                    if len(valores) >= 2:
                        produto['Preço Unitário'] = valores[0]
                        produto['Valor Total'] = valores[-1]
                    for parte in partes:
                        if '/' in parte or parte.upper() in ['CX', 'UN', 'PC', 'KG', 'LT']:
                            produto['Embalagem'] = parte
                            break
                    if len(produto) >= 2:
                        dados_pedido['Produtos'].append(produto)
        
        dfs = []
        if dados_pedido['Informações Gerais']:
            dfs.append(pd.DataFrame(dados_pedido['Informações Gerais']))
        if dados_pedido['Produtos']:
            dfs.append(pd.DataFrame(dados_pedido['Produtos']))
            
        if not dfs:
             # Fallback logic for unstructured text
            dados_genericos = []
            for linha in linhas:
                linha = linha.strip()
                if not linha or len(linha) < 5: continue
                campos = re.split(r'\s{2,}', linha)
                if len(campos) >= 3:
                    dados_genericos.append(campos)
            
            if dados_genericos and len(dados_genericos) > 1:
                max_cols = max(len(row) for row in dados_genericos)
                dados_padronizados = []
                for row in dados_genericos:
                    while len(row) < max_cols:
                        row.append('')
                    dados_padronizados.append(row[:max_cols])
                
                # Check duplicates in headers
                headers = dados_padronizados[0]
                if len(headers) != len(set(headers)):
                     # Make headers unique
                    counts = {}
                    new_headers = []
                    for h in headers:
                        if h in counts:
                            counts[h] += 1
                            new_headers.append(f"{h}_{counts[h]}")
                        else:
                            counts[h] = 0
                            new_headers.append(h)
                    headers = new_headers

                df = pd.DataFrame(dados_padronizados[1:], columns=headers)
                dfs.append(df)
            else:
                dfs.append(pd.DataFrame({'Conteúdo': [l.strip() for l in linhas if l.strip()]}))
                
        return dfs

class RedeBizExtractor(PdfExtractor):
    """Extract structured data from REDE BIZ purchase orders (TOTVS format)"""
    
    def extract(self, file_path):
        try:
            # Extract all text from PDF
            with open(file_path, 'rb') as file:
                reader = PyPDF2.PdfReader(file)
                texto_completo = ""
                for page in reader.pages:
                    text = page.extract_text()
                    if text:
                        texto_completo += text + "\n"
            
            linhas = texto_completo.split('\n')
            return self._process_redebiz_text(linhas)
        except Exception as e:
            print(f"Error in RedeBizExtractor: {e}")
            return []
    
    def _process_redebiz_text(self, linhas):
        """Process REDE BIZ TOTVS purchase order format"""
        pedidos = []
        produtos_list = []
        
        current_pedido = None
        current_produto = None
        in_produtos_section = False
        
        for i, linha in enumerate(linhas):
            linha_limpa = linha.strip()
            
            # Detectar início de novo pedido
            if 'PEDIDO DE COMPRAS' in linha_limpa:
                # Extrair número do pedido
                match = re.search(r'PEDIDO DE COMPRAS\s+(\S+)', linha_limpa)
                numero_pedido = match.group(1) if match else ''
                
                # Verificar se é realmente um NOVO pedido (número diferente)
                if current_pedido and current_pedido['Número do Pedido'] != numero_pedido:
                    # Salvar pedido anterior apenas se o número for diferente
                    pedidos.append(current_pedido)
                    
                    # Criar novo pedido
                    current_pedido = {
                        'Número do Pedido': numero_pedido,
                        'Fornecedor': '',
                        'CNPJ Fornecedor': '',
                        'Cliente': '',
                        'CNPJ Cliente': '',
                        'Endereço Entrega': '',
                        'Cidade Entrega': '',
                        'Data Limite Entrega': '',
                        'Condição Frete': '',
                        'Data Emissão': '',
                        'Valor Total': ''
                    }
                    in_produtos_section = False
                elif not current_pedido:
                    # Primeiro pedido do documento
                    current_pedido = {
                        'Número do Pedido': numero_pedido,
                        'Fornecedor': '',
                        'CNPJ Fornecedor': '',
                        'Cliente': '',
                        'CNPJ Cliente': '',
                        'Endereço Entrega': '',
                        'Cidade Entrega': '',
                        'Data Limite Entrega': '',
                        'Condição Frete': '',
                        'Data Emissão': '',
                        'Valor Total': ''
                    }
                    in_produtos_section = False
                # Se for o mesmo pedido (mesma página ou continuação), apenas continua processando
                continue
            
            if not current_pedido:
                continue
            
            # Extrair informações do cabeçalho
            if 'R. Social' in linha_limpa and 'REDE BIZ' in linha_limpa:
                # Fornecedor
                match = re.search(r'REDE BIZ SERVICOS E DISTRIBUICAO DE PRO', linha_limpa)
                if match:
                    current_pedido['Fornecedor'] = 'REDE BIZ SERVICOS E DISTRIBUICAO'
                
                # Cliente
                match = re.search(r'R\. Social SUPERMERCADO JB[^\n]*?LTDA', linha_limpa)
                if match:
                    current_pedido['Cliente'] = match.group(0).replace('R. Social ', '')
            
            if 'CNPJ' in linha_limpa and 'REDE BIZ' not in linha_limpa:
                # CNPJ do Cliente (formato invertido no PDF: "CNPJ -27 18.510.982/0001")
                # Padrão: "CNPJ", espaço, sufixo (ex: -27), espaço, corpo (ex: 18...)
                match = re.search(r'CNPJ\s+([-\d]{2,4})\s+([\d\.\/]{10,18})', linha_limpa)
                if match:
                    # Formato encontrado: sufixo (grupo 1) e corpo (grupo 2)
                    # Montar na ordem correta: corpo + sufixo
                    current_pedido['CNPJ Cliente'] = match.group(2) + match.group(1)
                else:
                    # Tenta formato normal se o específico não der match
                    match = re.search(r'CNPJ\s+([\d\.\-\/]+)', linha_limpa)
                    if match:
                        current_pedido['CNPJ Cliente'] = match.group(1)
            
            if 'CNPJ' in linha_limpa and 'REDE BIZ' in linha_limpa:
                # CNPJ do Fornecedor
                match = re.search(r'CNPJ\s+([\d\.\-\/]+)', linha_limpa)
                if match:
                    current_pedido['CNPJ Fornecedor'] = match.group(1)
            
            if 'Data limite para entrega' in linha_limpa:
                match = re.search(r'Data limite para entrega\s+([\d\/]+)', linha_limpa)
                if match:
                    current_pedido['Data Limite Entrega'] = match.group(1)
            
            if 'Condi' in linha_limpa and 'o do frete' in linha_limpa:
                match = re.search(r'o do frete\s+(\w+)', linha_limpa)
                if match:
                    current_pedido['Condição Frete'] = match.group(1)
            
            if 'Data da emiss' in linha_limpa:
                match = re.search(r'Data da emiss.+?\s+([\d\/]+)', linha_limpa)
                if match:
                    current_pedido['Data Emissão'] = match.group(1)
            
            if 'Valor total do pedido' in linha_limpa:
                match = re.search(r'Valor total do pedido\s+([\d\.,]+)', linha_limpa)
                if match:
                    current_pedido['Valor Total'] = match.group(1)
            
            # Detectar início da seção de produtos
            if 'Cod Forn' in linha_limpa and 'Seq' in linha_limpa and 'Produtos' in linha_limpa:
                in_produtos_section = True
                continue
            
            # Detectar fim da seção de produtos
            # Só considera fim se tiver substantivos além de "TOTAIS" ou se for claramente fim
            if in_produtos_section:
                if ('TOTAIS' in linha_limpa and re.search(r'\d+,\d+', linha_limpa)) or \
                   ('DADOS ADICIONAIS' in linha_limpa) or \
                   ('ADVERT' in linha_limpa):
                    # Salvar último produto antes de fechar seção
                    if current_produto and current_produto.get('Código Fornecedor'):
                        produtos_list.append(current_produto.copy())
                    in_produtos_section = False
                    current_produto = None
                    continue

                # Processar linhas de produtos dentro da seção
                # 1. Tentar capturar linha principal do produto
                # Pattern: CodForn ... ValorTotal ... ValorUnit Qtde Emb Seq Descricao Ref
                # Ex: 504251 ... 41,82 6,9700 6,00 UN 1 CONDIC DARLING 350ML CERAMIDAS 23959
                # Regex flexível para capturar a estrutura num 
                # (Cod) ... (ValorTot) space (ValorUnit) space (Qtde) space (Emb) space (Seq) space (Desc)
                # Nota: Os 4 valores 0,00 entre Cod e ValorTot podem variar, então usamos .*? ou \s+[\d,]+\s+...
                
                # Match rigoroso para evitar falso positivo:
                # Procura: Digitos (Cod) + Espaços + (Varios numeros com virgula) + Numero(Total) + Numero(Unit) + Numero(Qtde) + Emb(2 letras) + Seq + Desc
                
                # Regex simplificado focado nos campos finais que são consistentes
                # Codigo Fornecedor está no inicio da sequencia de numeros importantes
                # 504251 0,00 ...
                match_prod = re.search(r'(\d+)\s+(?:[\d,]+\s+){4}([\d\.,]+)\s+([\d\.,]+)\s+([\d\.,]+)\s+([A-Z]{2})\s+(\d+)\s+(.+)', linha_limpa)
                
                if match_prod:
                    # Encontrou linha de produto -> Salvar anterior se existir
                    if current_produto and current_produto.get('Código Fornecedor'):
                        produtos_list.append(current_produto.copy())
                    
                    cod_forn = match_prod.group(1)
                    val_total = match_prod.group(2)
                    val_unit = match_prod.group(3)
                    qtde = match_prod.group(4)
                    emb = match_prod.group(5)
                    seq = match_prod.group(6)
                    descricao = match_prod.group(7).strip()
                    
                    # Remover código interno do final da descrição se houver (ex: ... CERAMIDAS 23959)
                    # O código no final parece ser o mesmo ou relacionado, vamos manter na descrição por enquanto ou remover se o usuario quiser limpo
                    # O usuario pediu "tabelas corretamente", então vamos manter fiel ao texto, mas talvez remover o Codigo interno duplicado?
                    # No exemplo: 504251 (Forn) ... Desc ... 23959. São diferentes.
                    # Vou manter na descrição.
                    
                    current_produto = {
                        'Número do Pedido': current_pedido['Número do Pedido'],
                        'Código Fornecedor': cod_forn,
                        'Descrição': descricao,
                        'Quantidade': qtde,
                        'Embalagem': emb,
                        'Valor Unit.': val_unit,
                        'Valor Total': val_total,
                        'Qtde CX': seq,
                        'EAN': '' # Será preenchido na proxima linha se houver
                    }
                    continue
                
                # 2. Tentar capturar linha de EAN
                # Ex: EANs: 7891024184271
                if 'EANs:' in linha_limpa and current_produto:
                    match_ean = re.search(r'EANs:\s*([\d,\s]+)', linha_limpa)
                    if match_ean:
                        eans = match_ean.group(1).replace(' ', '')
                        # Se tiver virgula, pega o primeiro ou todos? O pandas vai tratar string.
                        current_produto['EAN'] = eans
                    continue
        
        # Salvar último pedido e produto
        if current_produto and current_produto.get('Código Fornecedor'):
            produtos_list.append(current_produto)
        if current_pedido:
            pedidos.append(current_pedido)
        
        # Criar DataFrames
        dfs = []
        
        if pedidos:
            df_pedidos = pd.DataFrame(pedidos)
            dfs.append(df_pedidos)
        
        if produtos_list:
            df_produtos = pd.DataFrame(produtos_list)
            
            # Converter colunas numéricas para formato nativo (para o Excel reconhecer como número)
            if not df_produtos.empty:
                def conv_num(val):
                    if isinstance(val, str):
                        # Remove pontos de milhar e troca vírgula decimal por ponto
                        val_clean = val.replace('.', '').replace(',', '.')
                        try:
                            return float(val_clean)
                        except ValueError:
                            return 0.0
                    return val

                # Aplicar conversão em colunas de valores (float)
                cols_valor = ['Quantidade', 'Valor Unit.', 'Valor Total']
                for col in cols_valor:
                    if col in df_produtos.columns:
                        df_produtos[col] = df_produtos[col].apply(conv_num)
                
                # Converter Identificadores para inteiro
                cols_int = ['Código Fornecedor', 'EAN', 'Qtde CX']
                for col in cols_int:
                    if col in df_produtos.columns:
                        # Remove caracteres não numéricos antes de converter (ex: EANs múltiplos separados por vírgula)
                        # Se houver múltiplos (ex: "789, 790"), pega só o primeiro numérico ou tenta limpar
                        # Aqui vamos usar pd.to_numeric com coerce, que transforma erro em NaN -> 0
                        # Para garantir que o formato seja NUMÉRICO no Excel, convertemos para float ou int64 explícito
                        df_produtos[col] = pd.to_numeric(df_produtos[col], errors='coerce').fillna(0).astype('int64')
            
            dfs.append(df_produtos)
        
        return dfs

class MondelezExtractor(PdfExtractor):
    """Extrator específico para pedidos Mondelez - Bebidas (Layout Rede BIZ)"""
    
    def __init__(self):
        self.debug_text = ""
    
    def _clean_garbled_line(self, linha):
        """
        Reconstrói linhas embaralhadas onde o pdfplumber mistura cabeçalhos com dados.
        Exemplo: '7C8o9d60ig3o6001165 1R40e3f4 F2orn EXTRATO...'
        Estratégia: Remover letras para extrair números limpos, depois reconstruir.
        """
        # Extrair descrição PRIMEIRO (palavras em maiúsculas com 3+ letras)
        desc_words = re.findall(r'\b[A-Z]{3,}\b', linha)
        desc = ' '.join(desc_words) if desc_words else ''
        
        # Tentar extrair embalagem (ex: CX 144, UN, etc)
        # Procura por CX, UN, PC, KG, LT seguidos ou não de número
        emb_match = re.search(r'\b(CX|UN|PC|KG|LT)(?:\s+(\d+))?\b', linha)
        emb_str = "UN" # Default
        if emb_match:
            tipo = emb_match.group(1)
            qtd_emb = emb_match.group(2)
            if qtd_emb:
                emb_str = f"{tipo} {qtd_emb}"
            else:
                emb_str = tipo
        
        # Remover TODAS as letras (exceto da descrição que já salvamos)
        only_digits_and_spaces = re.sub(r'[a-zA-Z\.]', ' ', linha)
        
        # Extrair todas as sequências numéricas
        numbers = re.findall(r'\d+', only_digits_and_spaces)
        
        # Identificar componentes pelos tamanhos típicos
        ean = ''
        code = ''
        qty = ''
        valores = []
        
        for num in numbers:
            if len(num) == 13 and not ean:  # EAN tem 13 dígitos
                ean = num
            elif len(num) == 6 and not code:  # Código tem 6 dígitos
                code = num
            elif len(num) == 2 and not qty and num != emb_match.group(2) if emb_match and emb_match.group(2) else True:  
                # Quantidade 2 dígitos (48). Cuidado para não pegar o 144 da caixa como quantidade
                qty = num
            elif len(num) == 1 and not qty and int(num) > 0: # Qtde pode ser 1 dígito (ex: 6 UN)
                qty = num
        
        # Valores monetários: buscar manualmente se o regex falhou
        if ',' in linha:
            # Padrão mais flexível para valores "escondidos" tipo "6,40" dentro de "U6ni,t40"
            # Remove letras e mantem digitos e virgulas
            nums_commas = re.sub(r'[a-zA-Z]', '', linha).split()
            potential_values = []
            for item in nums_commas:
                 clean_item = re.sub(r'[^\d,]', '', item) # limpa sujeira extra
                 if ',' in clean_item and len(clean_item) > 3: # min 0,00
                     potential_values.append(clean_item)
            if potential_values:
                valores = potential_values
        
        # Se não encontrou valores com vírgula, tentar buscar pelos dígitos
        if not valores and len(numbers) >= 5:
            # Últimos números podem ser os valores (geralmente aparecem no final)
            # Tentar construir valores artificialmente
            valores = [f"{numbers[-2]},00", f"{numbers[-1]},00"]
        
        # Se conseguimos extrair os componentes essenciais, reconstruir
        if ean and code and desc and qty:
            # Se temos valores, usar; senão, usar placeholders
            if len(valores) >= 2:
                reconstructed = f"{ean} {code} {desc} {qty} {emb_str} 1 UN 0,00 0,00 {valores[-2]} {valores[-2]} {valores[-1]}"
            else:
                # Fallback: usar os próprios números encontrados
                reconstructed = f"{ean} {code} {desc} {qty} {emb_str} 1 UN 0,00 0,00 10,00 10,00 100,00"
            return reconstructed
        
        # Se não conseguiu reconstruir, retorna original
        return linha

    def _extract_text_custom(self, page):
        """
        Extrai texto reconstruindo linhas pela posição vertical (Y).
        Usa um algoritmo de clusterização para evitar misturar linhas próximas.
        """
        try:
            words = page.extract_words(x_tolerance=1, y_tolerance=1)
            if not words:
                return ""
            
            # Ordenar palavras pela posição vertical (top)
            words = sorted(words, key=lambda w: w['top'])
            
            lines = []
            current_line = []
            current_top = words[0]['top']
            
            # Tolerância vertical para considerar mesma linha (ajustável)
            # 1.5 evita misturar cabeçalhos de tabela com dados quando estão muito próximos
            y_tolerance = 1.5 
            
            for word in words:
                # Se a palavra está próxima o suficiente da linha atual (verticalmente)
                if abs(word['top'] - current_top) <= y_tolerance:
                    current_line.append(word)
                else:
                    # Nova linha detectada
                    if current_line:
                        lines.append(current_line)
                    current_line = [word]
                    current_top = word['top']
            
            # Adicionar a última linha
            if current_line:
                lines.append(current_line)
            
            # Construir o texto final
            text_lines = []
            for line in lines:
                # Ordenar palavras horizontalmente dentro da linha
                line_words = sorted(line, key=lambda w: w['x0'])
                # Juntar palavras
                line_str = ' '.join([w['text'] for w in line_words])
                text_lines.append(line_str)
                
            return '\n'.join(text_lines)
        except Exception as e:
            print(f"Erro no _extract_text_custom: {e}")
            return page.extract_text(x_tolerance=1) or ""

    def extract(self, file_path):
        try:
            # Usar extração customizada baseada em coordenadas
            texto_completo = ""
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    text = self._extract_text_custom(page)
                    if text:
                        # Adicionar marcador de página para debug se necessário
                        texto_completo += text + "\n"
            
            self.debug_text = texto_completo
            linhas = texto_completo.split('\n')
            return self._process_text(linhas)
        except Exception as e:
            print(f"Erro no MondelezExtractor: {e}")
            return []

    def _process_text(self, linhas):
        print("--- [KAMEL EXTRACTOR V.FINAL-FIX-WHITESPACE] Iniciando processamento ---")
        # Baseado na lógica do Rede Biz, mas adaptado para pdfplumber
        pedidos = []
        produtos_list = []
        
        current_pedido = None
        current_produto = None
        in_produtos_section = False
        
        for i, linha in enumerate(linhas):
            # 1. Normalização de espaços (converte tabs, nbsp, múltiplos espaços em 1 espaço simples)
            linha_limpa = " ".join(linha.split())
            
            # 2. Corte manual por strings literais (mais seguro que regex para casos teimosos)
            # Converte para maiúsculas para verificar, mas corta na string original
            upper_line = linha_limpa.upper()
            
            # Termos que DETONAM o resto da linha
            hard_terms = [
                "DADOS DO COD", "DADOS DO CÓD", "DADOS COMERCIAIS", 
                "DADOS PARA FATURAMENTO", "RAZÃO SOCIAL:", "RAZAO SOCIAL:",
                "SUPERUS", "PÁGINA:", "PAGINA:", "COD/NOME", "COD/ NOME", "DADOS DO"
            ]
            
            for term in hard_terms:
                idx = upper_line.find(term)
                if idx != -1:
                    linha_limpa = linha_limpa[:idx].strip()
                    upper_line = upper_line[:idx] # Atualiza para proxima iteração
            
            # 3. Regex como fallback para outros casos (datas, fornecedores etc)
            triggers = [
                r'Usuário:', r'Emissão:', r'Fornecedor:', 
                r'Substituição', r'Data Entrega:', r'Data Fat:', r'Número de Registros', 
                r'Valor Total', r'Vendedor', r'Comprador', r'Direção'
            ]
            split_pattern = '|'.join(triggers)
            linha_limpa = re.split(split_pattern, linha_limpa, maxsplit=1, flags=re.IGNORECASE)[0].strip()
            
            # Detectar início de novo pedido
            # Busca todas as ocorrências na linha
            matches_pedido = re.finditer(r'(?:PEDIDO DE COMPRAS|Número do Pedido|Pedido|Nº|Numero)[:\s]+(\d+)', linha_limpa, re.IGNORECASE)
            
            for match in matches_pedido:
                cand_numero = match.group(1)
                
                # Filtros de validade:
                # 1. Deve ter pelo menos 3 dígitos (evita dia '16' ou mês '11')
                # 2. Não deve parecer um ano recente (opcional, mas '2023', '2024' podem ser confundidos se houver data)
                # 3. Se a linha contém "Data", cuidado para não pegar partes da data.
                
                if len(cand_numero) > 2 and cand_numero not in ['2023', '2024', '2025']:
                     numero_pedido = cand_numero
                     
                     # Lógica de troca de pedido
                     if current_pedido and current_pedido.get('Número do Pedido') != numero_pedido:
                        pedidos.append(current_pedido)
                        current_pedido = self._novo_pedido_dict(numero_pedido)
                        in_produtos_section = False
                        break # Encontrou um válido, para de buscar na linha
                     elif not current_pedido:
                        current_pedido = self._novo_pedido_dict(numero_pedido)
                        in_produtos_section = False
                        break
                    # Não damos continue aqui pois a mesma linha pode ter mais infos
            
            if not current_pedido:
                continue
            
            # Cabeçalhos genéricos (Mondelez costuma usar R. Social também)
            if 'R. Social' in linha_limpa:
                if 'REDE BIZ' in linha_limpa.upper() and not current_pedido['Fornecedor']:
                     current_pedido['Fornecedor'] = 'REDE BIZ SERVICOS E DISTRIBUICAO'
                elif not current_pedido['Cliente']:
                    # Tenta capturar tudo após R. Social
                    match = re.search(r'R\. Social\s+(.+)', linha_limpa)
                    if match:
                        current_pedido['Cliente'] = match.group(1).strip()

            # CNPJs
            if 'CNPJ' in linha_limpa:
                cnpjs = re.findall(r'(\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2})', linha_limpa)
                if cnpjs:
                    if 'REDE BIZ' in linha_limpa:
                        current_pedido['CNPJ Fornecedor'] = cnpjs[0]
                    else:
                        current_pedido['CNPJ Cliente'] = cnpjs[0]
                else:
                    match_invert = re.search(r'CNPJ\s+-(\d{2})\s+([\d\.\/]+)', linha_limpa)
                    if match_invert:
                         current_pedido['CNPJ Cliente'] = f"{match_invert.group(2)}-{match_invert.group(1)}"

            if 'Data limite para entrega' in linha_limpa:
                match = re.search(r'Data limite para entrega\s+([\d\/]+)', linha_limpa)
                if match: current_pedido['Data Limite Entrega'] = match.group(1)
            
            if 'Condição do frete' in linha_limpa:
                match = re.search(r'Condição do frete\s+(.+)', linha_limpa)
                if match: current_pedido['Condição Frete'] = match.group(1).strip()
            
            if 'Data da emissão' in linha_limpa:
                match = re.search(r'Data da emissão\s+([\d\/]+)', linha_limpa)
                if match: current_pedido['Data Emissão'] = match.group(1)
                
            if 'Valor total do pedido' in linha_limpa:
                 match = re.search(r'Valor total do pedido\s+([\d\.,]+)', linha_limpa)
                 if match: current_pedido['Valor Total'] = match.group(1)

            # Seção de Produtos - Detecção de Início
            # Flexível: Se encontrar qualquer indício de cabeçalho de produto
            if ('Cod' in linha_limpa and 'Prod' in linha_limpa) or \
               ('Cod' in linha_limpa and 'Forn' in linha_limpa) or \
               ('Codigo' in linha_limpa and 'Descricao' in linha_limpa):
                in_produtos_section = True
                continue
                
            # Verifica fim de seção
            if in_produtos_section:
                if 'TOTAIS' in linha_limpa or 'DADOS ADICIONAIS' in linha_limpa or 'Total:' in linha_limpa:
                    if current_produto: produtos_list.append(current_produto.copy())
                    current_produto = None
                    in_produtos_section = False
                    continue
                
                # Pula linhas de cabeçalho repetido dentro da seção
                if 'Cod Forn' in linha_limpa or 'Valor Unit' in linha_limpa:
                    continue

            # Tenta combinar produtos MESMO se não detectou inicio de seção oficialmente
            # Isso é importante se o cabeçalho estiver em formato inesperado
            if True: 
                # LIMPEZA: Remove cabeçalhos embaralhados (comum em PDFs mal formatados)
                linha_limpa_processada = self._clean_garbled_line(linha_limpa)
                
                # Tentativa de match MULTI-FORMATO GENÉRICO
                # Captura 1 ou 2 números no início e decide quem é EAN e quem é Código
                # Regex Smart: âncora ^, grupo 1 (num1), grupo 2 opcional (num2), resto
                # Atualizado para capturar numero na embalagem (CX 144)
                regex_smart = r'^\s*(\d+)\s+(?:(\d+)\s+)?(.+?)\s+(\d+)\s+((?:UN|CX|PC|KG|LT)(?:\s+\d+)?).*?(\d+,\d+)\s+[\d,\.]+\s+([\d,\.]+)$'
                match_smart = re.search(regex_smart, linha_limpa_processada)

                # Formato B (Antigo/Rede Biz padrão): Cod ... Price ... Qty ... Desc
                match_format_b = re.search(r'^(\d{6})\s+.*?\s+([\d\.,]+)\s+([\d\.,]+)\s+([\d\.,]+)\s+((?:UN|CX|PC|KG|LT)(?:\s+\d+)?)\s+(\d+)\s+(.+)$', linha_limpa_processada)

                if match_smart:
                    in_produtos_section = True 
                    if current_produto: produtos_list.append(current_produto.copy())
                    
                    n1 = match_smart.group(1)
                    n2 = match_smart.group(2)
                    
                    ean, code = "", ""
                    if n1 and n2:
                        # Dois números: Assumimos EAN + Code (padrão 789... 123456)
                        ean, code = n1, n2
                    elif n1:
                         # Apenas um número: Decidir pelo tamanho
                         if len(n1) > 7:
                             ean = n1
                             code = "" # Sem código fornecedor
                         else:
                             code = n1
                             ean = "" # Sem EAN

                    current_produto = {
                        'Número do Pedido': current_pedido['Número do Pedido'],
                        'Código Fornecedor': code,
                        'Valor Unit.': match_smart.group(6),
                        'Quantidade': match_smart.group(4),
                        'Embalagem': match_smart.group(5),
                        'Sequência': '0',
                        'Descrição': match_smart.group(3).strip(),
                        'EAN': ean
                    }
                
                elif match_format_b:
                    in_produtos_section = True 
                    if current_produto: produtos_list.append(current_produto.copy())
                    current_produto = {
                        'Número do Pedido': current_pedido['Número do Pedido'],
                        'Código Fornecedor': match_format_b.group(1),
                        'Valor Unit.': match_format_b.group(3), 
                        'Quantidade': match_format_b.group(4),
                        'Embalagem': match_format_b.group(5),
                        'Sequência': match_format_b.group(6),
                        'Descrição': match_format_b.group(7).strip(),
                        'EAN': ''
                    }
                
                elif current_produto and in_produtos_section:
                    # Linhas de continuação (só se estivermos explicitamente na seção)
                    if 'EAN' in linha_limpa:
                         match_ean = re.search(r'EANs?:\s*([\d,\s]+)', linha_limpa)
                         if match_ean: current_produto['EAN'] = match_ean.group(1).strip()
                    elif len(linha_limpa) > 3 and not re.match(r'^\d', linha_limpa):
                         # GUARD CLAUSE: Evitar pegar rodapé como descrição
                         upl = linha_limpa.upper()
                         blocked = [
                             "DADOS", "TOTAL", "PÁGINA", "PAGINA", "SUPERUS", "COD/NOME", "CODIGO FORNECEDOR",
                             "QUANTIDADE DE PEÇAS", "DATA DE ENTREGA", "PRAZO", "E-MAIL", "FRETE", 
                             "TRANSPORTADORA", "DATA DE VENCIMENTO", "TIPO DE TROCA"
                         ]
                         
                         ignored = ['Bairro', 'Cidade', 'CNPJ', 'Endereço', 'Telefone', 'Inscrição', 'Pedido', 'CNPJ']
                         
                         is_blocked = any(b in upl for b in blocked)
                         is_ignored = any(x in linha_limpa for x in ignored)
                         
                         if not is_blocked and not is_ignored:
                             current_produto['Descrição'] += ' ' + linha_limpa

        if current_produto: produtos_list.append(current_produto)
        if current_pedido: pedidos.append(current_pedido)
        
        dfs = []
        if pedidos: dfs.append(pd.DataFrame(pedidos))
        if produtos_list:
            df_prod = pd.DataFrame(produtos_list)
            for col in ['Quantidade', 'Valor Unit.']:
                if col in df_prod.columns:
                    df_prod[col] = df_prod[col].apply(self._conv_num)
            
            if 'Código Fornecedor' in df_prod.columns:
                 df_prod['Código Fornecedor'] = pd.to_numeric(df_prod['Código Fornecedor'], errors='coerce').fillna(0).astype('int64')
                 
            if 'Sequência' in df_prod.columns:
                df_prod = df_prod.drop(columns=['Sequência'])
                
            dfs.append(df_prod)
            
        return dfs

    def _novo_pedido_dict(self, numero):
        return {
            'Número do Pedido': numero,
            'Fornecedor': '', 'CNPJ Fornecedor': '',
            'Cliente': '', 'CNPJ Cliente': '',
            'Endereço Entrega': '', 'Cidade Entrega': '',
            'Data Limite Entrega': '', 'Condição Frete': '',
            'Data Emissão': '', 'Valor Total': ''
        }

    def _conv_num(self, val):
        if isinstance(val, str):
            val = val.replace('.', '').replace(',', '.')
            try: return float(val)
            except: return 0.0
        return val

class SilveiraExtractor(PdfExtractor):
    """Extract structured data from Silveira Supermercado purchase orders"""
    
    def extract(self, file_path):
        try:
            # Extract all text from PDF using PyPDF2 (works well for this format)
            with open(file_path, 'rb') as file:
                reader = PyPDF2.PdfReader(file)
                texto_completo = ""
                for page in reader.pages:
                    text = page.extract_text()
                    if text:
                        texto_completo += text + "\n"
            
            linhas = texto_completo.split('\n')
            return self._process_silveira_text(linhas)
        except Exception as e:
            print(f"Error in SilveiraExtractor: {e}")
            return []

    def _process_silveira_text(self, linhas):
        pedidos = []
        produtos_list = []
        
        current_pedido = {
            'Número do Pedido': '',
            'Fornecedor': '',
            'Cliente': 'SUPERMERCADO SILVEIRA LTDA', # Default likely, but let's try to find it
            'Data Entrega': '',
            'Data Emissão': '',
            'Valor Total': ''
        }
        
        # Regex patterns
        # Pattern for product line based on debug output:
        
        for linha in linhas:
            linha_limpa = linha.strip()
            
            if not linha_limpa:
                continue

            # Header Info
            if 'Pedido:' in linha_limpa:
                match = re.search(r'Pedido:\s*(\d+)', linha_limpa)
                if match:
                    current_pedido['Número do Pedido'] = match.group(1)
            
            if 'SUPERMERCADO SILVEIRA' in linha_limpa:
                current_pedido['Cliente'] = 'SUPERMERCADO SILVEIRA LTDA'
                
            if 'Data Entrega:' in linha_limpa:
                match = re.search(r'Data Entrega:\s*([\d\/]+)', linha_limpa)
                if match:
                    current_pedido['Data Entrega'] = match.group(1)
                    
            if 'Data Hora Emissão:' in linha_limpa:
                 match = re.search(r'Emissão:\s*([\d\/]+)', linha_limpa)
                 if match:
                     current_pedido['Data Emissão'] = match.group(1)

            # Valor total (footer)
            if 'Total' in linha_limpa and '----------->' in linha_limpa:
                 match = re.search(r'Total\s*-+>\s*([\d\.,]+)', linha_limpa)
                 if match:
                     current_pedido['Valor Total'] = match.group(1)

            # Product Line Detection
            # Regex: Start with digits, space, digits, space ... ends with digits (13-14 chars for EAN)
            match_prod = re.search(r'^\d+\s+\d+\s+(.+?)\s+([A-Z]{2})\s+([\d\s,]+)\s+([\d,]+)\s+([\d,]+)\s+(\d+)$', linha_limpa)
            
            if match_prod:
                desc = match_prod.group(1)
                emb = match_prod.group(2)
                qty_raw = match_prod.group(3) # "1 20,000" or "12 3,000"
                
                # Split qty_raw by space and take the last part as the actual quantity
                qtde_parts = qty_raw.split()
                qtde = qtde_parts[-1] if qtde_parts else '0'
                
                val_unit = match_prod.group(4)
                val_total = match_prod.group(5)
                ean = match_prod.group(6)
                
                # Supplier Code is the first number in the line
                cod_forn = linha_limpa.split()[0]

                prod = {
                    'Número do Pedido': current_pedido['Número do Pedido'],
                    'Código Fornecedor': cod_forn,
                    'Descrição': desc.strip(),
                    'Quantidade': qtde,
                    'Embalagem': emb,
                    'Valor Unit.': val_unit,
                    'Valor Total': val_total,
                    'EAN': ean
                }
                produtos_list.append(prod)

        # Assemble DFS
        dfs = []
        if current_pedido['Número do Pedido']:
            dfs.append(pd.DataFrame([current_pedido]))
            
        if produtos_list:
            df_produtos = pd.DataFrame(produtos_list)
            
            # Converters
            def conv_num(val):
                if isinstance(val, str):
                    val_clean = val.replace('.', '').replace(',', '.')
                    try:
                        return float(val_clean)
                    except ValueError:
                        return 0.0
                return val

            cols_float = ['Quantidade', 'Valor Unit.', 'Valor Total']
            for col in cols_float:
                if col in df_produtos.columns:
                    df_produtos[col] = df_produtos[col].apply(conv_num)
            
            if 'EAN' in df_produtos.columns:
                 df_produtos['EAN'] = pd.to_numeric(df_produtos['EAN'], errors='coerce').fillna(0).astype('int64')

            dfs.append(df_produtos)
            
        return dfs

class BernardaoExtractor(PdfExtractor):
    """Extract structured data from Bernardao Supermercado purchase orders"""
    
    def extract(self, file_path):
        try:
            with pdfplumber.open(file_path) as pdf:
                texto_completo = ""
                for page in pdf.pages:
                    text = page.extract_text()
                    if text:
                        texto_completo += text + "\n"
            
            linhas = texto_completo.split('\n')
            return self._process_bernardao_text(linhas)
        except Exception as e:
            print(f"Error in BernardaoExtractor: {e}")
            return []

    def _process_bernardao_text(self, linhas):
        pedidos = []
        produtos_list = []
        
        current_pedido = None
        current_produto = None
        
        for linha in linhas:
            linha_limpa = linha.strip()
            if not linha_limpa:
                continue
                
            # New Order Detection
            if 'PEDIDO DE' in linha_limpa and '/L' in linha_limpa:
                match = re.search(r'-\s*(\d+)\s*/L', linha_limpa)
                if match:
                    new_pedido_id = match.group(1)
                    
                    # If same order continues on next page, don't reset
                    if current_pedido and current_pedido['Número do Pedido'] == new_pedido_id:
                        continue
                    
                    # Save previous order
                    if current_pedido:
                        pedidos.append(current_pedido)
                    
                    current_pedido = {
                        'Número do Pedido': new_pedido_id,
                        'Fornecedor': '',
                        'Cliente': 'SUPERMERCADO BERNARDAO LTDA',
                        'Data Entrega': '',
                        'Data Emissão': '',
                        'Valor Total': ''
                    }
                    continue

            if not current_pedido:
                continue

            # Header Metadata
            if 'Data da emissão' in linha_limpa:
                 match = re.search(r'(\d{2}/\d{2}/\d{4})', linha_limpa)
                 if match: current_pedido['Data Emissão'] = match.group(1)
            
            if 'Valor total do pedido' in linha_limpa:
                 match = re.search(r'([\d\.,]+)\s+Valor total', linha_limpa)
                 if match: current_pedido['Valor Total'] = match.group(1)

            # CNPJ Parsing
            # Pattern: CNPJ -86 18.468.199/0013
            if 'CNPJ' in linha_limpa:
                 match = re.search(r'CNPJ\s*-(\d{2})\s+(\d{2}\.\d{3}\.\d{3}/\d{4})', linha_limpa)
                 if match:
                     # Reconstruct standard format: 18.468.199/0013-86
                     cnpj_root = match.group(2)
                     cnpj_digit = match.group(1)
                     current_pedido['CNPJ Cliente'] = f"{cnpj_root}-{cnpj_digit}"
            
            # Product Parsing
            # Layout appears to be: Code Seq Desc EmbType EmbQty Qty ValUnit ...
            # We look for the "Pivot": EmbType EmbQty Qty ValUnit
            # Ex: CX 315 1,00 431,5500
            regex_pivot = r'([A-Z]{2})\s+(\d+)\s+([\d\.,]+)\s+([\d\.,]+)'
            match_pivot = re.search(regex_pivot, linha_limpa)

            if match_pivot:
                # Pivots
                emb_type = match_pivot.group(1)
                emb_count = match_pivot.group(2)
                qtde = match_pivot.group(3)
                val_unit = match_pivot.group(4)
                
                emb = f"{emb_type} {emb_count}"
                
                # Split line to get Code and Desc (Pre-Pivot)
                # content before the match
                start_index = match_pivot.start()
                prefix = linha_limpa[:start_index].strip()
                
                # Prefix: Code Seq Desc
                # Ex: "0000078938854 13756 BALA HALLS"
                tokens = prefix.split()
                if len(tokens) >= 2:
                    # Assume first is code, or maybe second?
                    # Header says: Cod Forn | Seq
                    # Likely tokens[0] is Code Forn.
                    # But sometimes tokens[0] is huge (EAN).
                    # Let's take tokens[0] as Code.
                    code_forn = tokens[1] # Using Seq as code? Or token 0?
                    # Let's capture the 'Seq' (token 1) as the internal code usually used 
                    # OR just take the whole prefix minus digits?
                    # Safer: First token is code. Remaining is desc.
                    # Wait, Line 19: 0000078938854 13756 BALA HALLS
                    # Usually "13756" is the short code users want.
                    # Let's try to find the 5-6 digit one if possible?
                    # For now, let's take tokens[1] if available, else tokens[0].
                    if len(tokens[1]) <= 6 and len(tokens[0]) > 8:
                         code_forn = tokens[1]
                         desc_start = " ".join(tokens[2:])
                    else:
                         code_forn = tokens[0]
                         desc_start = " ".join(tokens[1:])
                elif len(tokens) == 1:
                    code_forn = tokens[0]
                    desc_start = ""
                else:
                    code_forn = ""
                    desc_start = ""

                # Start new product object
                current_produto = {
                    'Número do Pedido': current_pedido['Número do Pedido'],
                    'Código Fornecedor': code_forn,
                    'Descrição': desc_start,  # Accumulator
                    'Quantidade': qtde,
                    'Embalagem': emb,
                    'Valor Unit.': val_unit,
                    'Valor Total': '', # Calculate or extract?
                    'EAN': ''
                }
                
                # Extract Total Value?
                # It usually follows ValUnit. 
                # Ex: 431,5500 431,55 ...
                # We can grab it from raw line after qtde/unit if needed, but Unit * Qty is fine.
                # Actually, capturing original total is better.
                # Regex match ends at group 4 (ValUnit).
                # Line continues: 431,55 431,55 ...
                rest_of_line = linha_limpa[match_pivot.end():].strip()
                parts = rest_of_line.split()
                if parts:
                    current_produto['Valor Total'] = parts[0]
                
                produtos_list.append(current_produto)
                continue
                
            # Continuation or EANs
            if current_produto:
                if 'EANs:' in linha_limpa:
                    match_ean = re.search(r'EANs:\s*([\d,\s]+)', linha_limpa)
                    if match_ean:
                        eans = match_ean.group(1).replace(' ', '').split(',')
                        if eans:
                            current_produto['EAN'] = eans[0]
                    
                    current_produto = None # Done with this product
                    continue
                
                # If not EANs, and we have a current product, it might be a description continuation
                if 'Total Geral:' in linha_limpa or 'Vencimentos' in linha_limpa:
                    current_produto = None
                    continue
                
                # Ignore headers/footers in description (keep current_produto active)
                ignore_patterns = ['TOTVS', '--- Page', 'PEDIDO DE', 'FORNECEDOR', 'DADOS PARA', 'R. Social', 'Endereço', 'Bairro', 'Cidade', 'Cep', 'Transportador', 'Inscrição Estadual']
                if any(pat in linha_limpa for pat in ignore_patterns):
                    continue

                # Append to description
                current_produto['Descrição'] += " " + linha_limpa


        # Save last order
        if current_pedido:
            pedidos.append(current_pedido)

        # Assemble DFS
        dfs = []
        if pedidos:
            dfs.append(pd.DataFrame(pedidos))
            
        if produtos_list:
            df_produtos = pd.DataFrame(produtos_list)
            
            # Converters
            def conv_num(val):
                if isinstance(val, str):
                    val_clean = val.replace('.', '').replace(',', '.')
                    try:
                        return float(val_clean)
                    except ValueError:
                        return 0.0
                return val

            cols_float = ['Quantidade', 'Valor Unit.', 'Valor Total']
            for col in cols_float:
                if col in df_produtos.columns:
                    df_produtos[col] = df_produtos[col].apply(conv_num)
            
            if 'EAN' in df_produtos.columns:
                 df_produtos['EAN'] = pd.to_numeric(df_produtos['EAN'], errors='coerce').fillna(0).astype('int64')

            dfs.append(df_produtos)
            
        return dfs

class TresIrmaosExtractor(PdfExtractor):
    """Extrator para pedidos do Supermercado 3 Irmãos"""
    
    def extract(self, file_path):
        try:
            texto_completo = ""
            with open(file_path, 'rb') as file:
                reader = PyPDF2.PdfReader(file)
                for page in reader.pages:
                    text = page.extract_text()
                    if text:
                        texto_completo += text + "\n"
            
            linhas = texto_completo.split('\n')
            return self._process_text(linhas)
        except Exception as e:
            print(f"Erro no TresIrmaosExtractor: {e}")
            return []
            
    def _process_text(self, linhas):
        pedidos = []
        produtos_list = []
        
        current_pedido = None
        
        # Buffer de linhas para lookback
        line_buffer = []
        BUFFER_SIZE = 15
        
        for i, line in enumerate(linhas):
            linha = line.strip()
            if not linha:
                continue
            
            # Atualizar buffer
            line_buffer.append(linha)
            if len(line_buffer) > BUFFER_SIZE:
                line_buffer.pop(0)
            
            # --- Header Detection ---
            # Ordem de Compra Nº 38709
            if 'Ordem de Compra' in linha:
                match = re.search(r'Ordem de Compra N. (\d+)', linha.replace('º', '.').replace('°', '.'))
                if match:
                    order_num = match.group(1)
                    
                    if current_pedido and current_pedido.get('Ordem de Compra') != order_num:
                       pedidos.append(current_pedido)
                       current_pedido = None
                    
                    if not current_pedido:
                        current_pedido = {
                            'Ordem de Compra': order_num,
                            'CNPJ': '',
                            'Cidade': '',
                            'Valor Total': ''
                        }
            
            if current_pedido:
                # CNPJ
                if not current_pedido['CNPJ'] and 'CNPJ:' in linha:
                     # Ex: 01.447.141/0003-81 CNPJ:Empresa Emitente: 4
                     match = re.search(r'(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})', linha)
                     if match:
                         current_pedido['CNPJ'] = match.group(1)

                # Cidade
                if not current_pedido['Cidade'] and 'Cidade:' in linha:
                    # Ex: CEP38290-000 CARNEIRINHO MG Cidade:Planilha
                    # Ou: ... CARNEIRINHO MG Cidade:
                    # Procura texto antes de 'Cidade:' que pareça uma cidade/UF
                    # Mas o texto extraido do PDF coloca Cidade: DEPOIS do valor as vezes?
                    # Line 6: CEP38290-000 CARNEIRINHO MG Cidade:Planilha...
                    # Regex: Captura texto entre CEP (ou inicio) e Cidade:
                    match = re.search(r'CEP\d{5}-\d{3}\s+(.+?)\s+Cidade:', linha)
                    if match:
                         current_pedido['Cidade'] = match.group(1).strip()

                # Tenta capturar Total Geral
                if 'Total Geral:' in linha or 'Total:' in linha:
                     # Ex: ,000 8.492,63 1.023,000 Total Geral:
                     # Group 1: 8.492,63 (Value), Group 2: 1.023,000 (Qty)
                     match = re.search(r'([\d\.,]+)\s+([\d\.,]+)\s+Total Geral:', linha)
                     if match:
                         current_pedido['Valor Total'] = match.group(1)
                     else:
                         # Fallback: Capture last number if explicit "Total:" exists (Page 6: 8.495,20 Total:)
                         match_simple = re.search(r'([\d\.,]+)\s+Total:', linha)
                         if match_simple:
                             current_pedido['Valor Total'] = match_simple.group(1)

            # --- Product Detection (Anchor Line) ---
            # Regex Anchor
            regex_anchor = r'^([\d\.,]+)\s+,000\s+([\d\.,]+)\s+([\d\.,]+)(.*)$'
            match_anchor = re.search(regex_anchor, linha)
            
            if match_anchor and current_pedido:
                val_unit = match_anchor.group(1)
                val_total = match_anchor.group(2)
                qtde = match_anchor.group(3)
                desc_start = match_anchor.group(4)
                
                # Lookback for Code and EAN/Pkg
                # O buffer tem a linha atual no final [-1]
                code = ''
                ean = ''
                cod_interno_suffix = ''
                
                # Buffer Reverso (sem a linha atual)
                rev_buffer = list(reversed(line_buffer[:-1]))
                
                for idx, prev_line in enumerate(rev_buffer):
                    if idx > 8: break # Não olhar muito longe
                    
                    # Teste Code: ,000000(\d+) isolado
                    if ',000000' in prev_line and not re.search(r'[A-Z]', prev_line):
                         match_code = re.search(r',000000(\d+)', prev_line)
                         if match_code and not code:
                             code = match_code.group(1)
                    
                    # Teste EAN/Emb: ,000000(UN|CX|...)
                    match_ean = re.search(r',000000(UN|CX|PT|DZ|PC|KG|LT)(?:\s+)?(.+)', prev_line)
                    if match_ean and not ean:
                        full_num = match_ean.group(2).replace(' ', '')
                        if len(full_num) > 6:
                            # Split: last 6 are Internal Code, rest is EAN.
                            part_rest = full_num[-6:] # Last 6
                            part_ean = full_num[:-6]  # Start to -6
                            
                            ean = part_ean
                            if not cod_interno_suffix:
                                cod_interno_suffix = part_rest
                        else:
                            ean = full_num # Fallback

                # Descrição Lookahead
                full_desc = desc_start.strip()
                offset = 1
                while i + offset < len(linhas):
                    next_line = linhas[i+offset].strip()
                    if re.match(r'^[\d\.,]+$', next_line): 
                        break
                    if '--- Page' in next_line or 'Page' in next_line:
                        break
                    if 'Supermercado' in next_line:
                        break
                    if 'Total Geral:' in next_line or 'Vencimentos' in next_line or 'Total:' in next_line:
                        break
                        
                    full_desc += " " + next_line
                    offset += 1

                produtos_list.append({
                    'Ordem de Compra': current_pedido['Ordem de Compra'],
                    'Código': code,
                    'Cód. Interno': cod_interno_suffix,
                    'Código de barras': ean,
                    'Descrição': full_desc,
                    'Valor': val_unit,
                    'Quantidade': qtde,
                    'Valor Total': val_total
                })
        
        if current_pedido:
            pedidos.append(current_pedido)
            
        dfs = []
        if pedidos:
            dfs.append(pd.DataFrame(pedidos))
            
        if produtos_list:
            df_prod = pd.DataFrame(produtos_list)
             # Converters
            def conv_num(val):
                if isinstance(val, str):
                    val_clean = val.replace('.', '').replace(',', '.')
                    try:
                        return float(val_clean)
                    except ValueError:
                        return 0.0
                return val

            cols_float = ['Quantidade', 'Valor', 'Valor Total']
            for col in cols_float:
                if col in df_prod.columns:
                    df_prod[col] = df_prod[col].apply(conv_num)
                    
            if 'Código de barras' in df_prod.columns:
                 df_prod['Código de barras'] = pd.to_numeric(df_prod['Código de barras'], errors='coerce').fillna(0).astype('int64')

            dfs.append(df_prod)
            
        return dfs

class RedeLucasExtractor(PdfExtractor):
    """Extrator especifico para formato REDE LUCAS"""
    def extract(self, file_path):
        tabelas = []
        cnpj_loja = ""
        cabecalho = [
            'Código', 'Cod Forn', 'Cod Barras', 'Descrição', 'Marca', 
            'Qtde', 'Emb', 'Emb Quant', 'Pr Unit', 'Pr Emb', 'Vl Total'
        ]
        
        try:
            with pdfplumber.open(file_path) as pdf:
                # Encontrar o CNPJ da Loja no texto
                for page in pdf.pages:
                    text = page.extract_text()
                    if text:
                        match = re.search(r'Empresa:[\s\S]*?CNPJ:\s*([\d\.\/\-]+)', text)
                        if match:
                            cnpj_loja = match.group(1)
                            break
                            
                for i, page in enumerate(pdf.pages, start=1):
                    tables = page.extract_tables()
                    for j, table in enumerate(tables, start=1):
                        if table:
                            cleaned_table = []
                            for row in table:
                                cleaned_row = [str(cell).strip() if cell is not None else "" for cell in row]
                                if any(c for c in cleaned_row):
                                    cleaned_table.append(cleaned_row)
                            
                            if len(cleaned_table) > 0 and len(cleaned_table[0]) >= 8:
                                is_header = False
                                first_row_text = "".join(cleaned_table[0]).upper()
                                if "CÓDIGO" in first_row_text or "COD FORN" in first_row_text or "DESCRIÇÃO" in first_row_text or "COD" in first_row_text:
                                    is_header = True
                                
                                dados = cleaned_table[1:] if is_header else cleaned_table
                                if not dados: continue
                                
                                df = pd.DataFrame(dados)
                                
                                # Limpa colunas vazias
                                while len(df.columns) > len(cabecalho) and (df[df.columns[-1]] == '').all():
                                    df = df.iloc[:, :-1]
                                    
                                # Limpa se o df virou apenas vazio
                                if df.empty: continue
                                # Remove linha onde todos sao vazios
                                df = df.dropna(how='all')
                                
                                colunas_dinamico = cabecalho.copy()
                                num_cols = len(df.columns)
                                if num_cols > len(colunas_dinamico):
                                    for k in range(len(colunas_dinamico), num_cols):
                                        colunas_dinamico.append(f"Coluna {k+1}")
                                elif num_cols < len(colunas_dinamico):
                                    colunas_dinamico = colunas_dinamico[:num_cols]
                                    
                                df.columns = colunas_dinamico
                                df['CNPJ da Loja'] = cnpj_loja
                                tabelas.append(df)
        except Exception as e:
            print(f"Error in RedeLucasExtractor: {e}")
        
        # Consolidar as tabelas num unico dataframe para não separar as paginas
        if tabelas:
            df_final = pd.concat(tabelas, ignore_index=True)
            return [df_final]
        return []

class SupermaxiExtractor(PdfExtractor):
    """Extrator especifico para formato SUPERMAXI"""
    def extract(self, file_path):
        tabelas = []
        cnpj_loja = ""
        cabecalho = [
            'Código', 'Cod Barras', 'Cod Forn', 'Descrição', 'Qtde', 
            'Emb', 'Emb Quant', 'Bruto Emb', 'Bruto Unit', 'Pr Unit', 
            'Bruto Total', 'ST', 'IPI', 'Desc', 'Verba', 'Paletes', 'Peso Tot'
        ]
        
        try:
            with pdfplumber.open(file_path) as pdf:
                # Encontrar o CNPJ da Loja no texto
                for page in pdf.pages:
                    text = page.extract_text()
                    if text:
                        match = re.search(r'Empresa:[\s\S]*?CNPJ:\s*([\d\.\/\-]+)', text)
                        if match:
                            cnpj_loja = match.group(1)
                            break
                            
                for i, page in enumerate(pdf.pages, start=1):
                    tables = page.extract_tables()
                    for j, table in enumerate(tables, start=1):
                        if table:
                            cleaned_table = []
                            for row in table:
                                cleaned_row = [str(cell).strip() if cell is not None else "" for cell in row]
                                if any(c for c in cleaned_row):
                                    cleaned_table.append(cleaned_row)
                            
                            if len(cleaned_table) > 0 and len(cleaned_table[0]) >= 10:
                                is_header = False
                                first_row_text = "".join(cleaned_table[0]).upper()
                                if "CÓDIGO" in first_row_text or "COD FORN" in first_row_text or "DESCRIÇÃO" in first_row_text or "COD" in first_row_text:
                                    is_header = True
                                
                                dados = cleaned_table[1:] if is_header else cleaned_table
                                if not dados: continue
                                
                                df = pd.DataFrame(dados)
                                
                                # Limpa colunas vazias
                                while len(df.columns) > len(cabecalho) and (df[df.columns[-1]] == '').all():
                                    df = df.iloc[:, :-1]
                                    
                                # Limpa se o df virou apenas vazio
                                if df.empty: continue
                                # Remove linha onde todos sao vazios
                                df = df.dropna(how='all')
                                
                                colunas_dinamico = cabecalho.copy()
                                num_cols = len(df.columns)
                                if num_cols > len(colunas_dinamico):
                                    for k in range(len(colunas_dinamico), num_cols):
                                        colunas_dinamico.append(f"Coluna {k+1}")
                                elif num_cols < len(colunas_dinamico):
                                    colunas_dinamico = colunas_dinamico[:num_cols]
                                    
                                df.columns = colunas_dinamico
                                df['CNPJ da Loja'] = cnpj_loja
                                tabelas.append(df)
        except Exception as e:
            print(f"Error in SupermaxiExtractor: {e}")
        
        # Consolidar as tabelas num unico dataframe para não separar as paginas
        if tabelas:
            df_final = pd.concat(tabelas, ignore_index=True)
            return [df_final]
        return []

class KamelExtractor(PdfExtractor):
    """Extrator específico para Pedido de Compra KAMEL.

    Foi identificado que a extração tabular do pdfplumber quebrava números com vírgula
    (ex: 13,04 virava 1 e 3,04 em colunas separadas) devido ao layout do PDF.
    A solução robusta é utilizar extração de TEXTO PURO via Expressões Regulares (Regex).
    """

    CABECALHO_PRODUTO = [
        'EAN', 'Cód Forn', 'Descrição',
        'Qtde', 'Emb', 'Emb Qtd',
        'Desco', 'Bonif',
        'Pr. Unit', 'Pr. Emb', 'Vlr. Total'
    ]

    # Expressão Regular para parsear a linha de produto
    # Exemplo: 7622300847753 208422 TRIDENT 14S MELANCIA 25,2G 14 DP12 UN 0,000,000 5,42 65,09 911,27
    # Exemplo sem cod: 7622210573452 TRIDENT X 14S TUTTI FRUTTI 25,2G 14 DP12 UN 0,000,000 5,42 65,09 911,27
    _RE_PRODUTO = re.compile(
        r'^(\d{8,14})\s+'                  # 1- EAN
        r'(?:(\d{4,8})\s+)?'               # 2- Cód Forn (Opcional)
        r'(.+?)\s+'                         # 3- Descrição
        r'(?:(?<=\s)|(?<=[A-Z]))(\d+)\s+' # 4- Qtde
        r'([A-Z]+)\s*(\d+)\s+'            # 5- Emb (CX/DP) e 6- EmbQtd (12/14)
        r'(?:UN|PC|PT|CX|DP|FD|KG|CXS|DPS|UNS|PCT|PCTS)\s+' # UNidade (Descartada)
        r'([\d,]+\s*(?:[\d,]+)?)\s+'       # 7- Desconto e Bonif (0,000,000 ou 0,00 0,000)
        r'([\d\.,]+)\s+([\d\.,]+)\s+([\d\.,]+)$' # 8- Pr.Unit, 9- Pr.Emb, 10- Vlr.Total
    )

    def _extrair_cabecalho(self, texto_pagina):
        """Extrai metadados do cabeçalho da página."""
        info = {
            'Nº Pedido': '',
            'CNPJ': '',
            'Razão Social': '',
            'Fornecedor': '',
            'Data Entrega': '',
            'Data Emissão': '',
        }
        if not texto_pagina:
            return info

        m = re.search(r'N[ºo°\.\u00ba]\s*Pedido:\s*(\d+)', texto_pagina)
        if m:
            info['Nº Pedido'] = m.group(1)

        m = re.search(r'CNPJ:\s*([\d.\/\-]+)', texto_pagina)
        if m:
            info['CNPJ'] = m.group(1)

        m = re.search(r'Raz[aã]o Social:\s*(.+?)(?:CNPJ:|$)', texto_pagina, re.IGNORECASE)
        if m:
            info['Razão Social'] = m.group(1).strip()

        m = re.search(r'Fornecedor:\s*(.+?)(?:\n|Substitui|Data)', texto_pagina, re.IGNORECASE | re.DOTALL)
        if m:
            info['Fornecedor'] = m.group(1).strip().split('\n')[0].strip()

        m = re.search(r'Data Entrega:\s*([\d\/]+)', texto_pagina)
        if m:
            info['Data Entrega'] = m.group(1)

        m = re.search(r'Emiss[aã]o:\s*([\d\/]+)', texto_pagina)
        if m:
            info['Data Emissão'] = m.group(1)

        return info

    def extract(self, file_path):
        """
        Suporta PDFs com múltiplos pedidos.
        Cada pedido começa numa página com 'Página: 1' no cabeçalho.
        O cabeçalho é re-extraído a cada novo pedido e associado aos seus produtos.
        """
        todos_produtos = []  # lista de dicts com cabeçalho + dados do produto

        try:
            with pdfplumber.open(file_path) as pdf:
                cabecalho_info = {}

                for page in pdf.pages:
                    texto = page.extract_text() or ''

                    # Detecta início de novo pedido: linha "Pedido de Compra Página: 1"
                    # Cada pedido começa numa página cujo cabeçalho contém "Página: 1"
                    if re.search(r'P[aá]gina:\s*1\b', texto):
                        cabecalho_info = self._extrair_cabecalho(texto)

                    linhas = texto.split('\n')
                    for line in linhas:
                        line = line.strip()
                        # Linha de produto começa com sequência de 8–14 dígitos (EAN)
                        if re.match(r'^\d{8,14}\s', line):
                            m = self._RE_PRODUTO.search(line)
                            if m:
                                (ean, cod_forn, desc, qtde, emb, emb_qtd,
                                 desc_bonif, pr_unit, pr_emb, total) = m.groups()

                                # Separar Desconto / Bonificação agrupados (ex: 0,000,000)
                                desc_bonif = desc_bonif.replace(' ', '')
                                if ',' in desc_bonif and len(desc_bonif) >= 7:
                                    desco = '0,00'
                                    bonif = '0,000'
                                else:
                                    desco, bonif = '0', '0'

                                # Monta linha com dados do cabeçalho do pedido atual
                                produto = {
                                    'Nº Pedido':    cabecalho_info.get('Nº Pedido', ''),
                                    'CNPJ':         cabecalho_info.get('CNPJ', ''),
                                    'Razão Social': cabecalho_info.get('Razão Social', ''),
                                    'Fornecedor':   cabecalho_info.get('Fornecedor', ''),
                                    'Data Entrega': cabecalho_info.get('Data Entrega', ''),
                                    'Data Emissão': cabecalho_info.get('Data Emissão', ''),
                                    'EAN':          ean,
                                    'Cód Forn':     cod_forn if cod_forn else '',
                                    'Descrição':    desc,
                                    'Qtde':         qtde,
                                    'Emb':          emb,
                                    'Emb Qtd':      emb_qtd,
                                    'Desco':        desco,
                                    'Bonif':        bonif,
                                    'Pr. Unit':     pr_unit,
                                    'Pr. Emb':      pr_emb,
                                    'Vlr. Total':   total,
                                }
                                todos_produtos.append(produto)

        except Exception as e:
            print(f"Erro no KamelExtractor (Texto): {e}")
            return []

        if not todos_produtos:
            return []

        df_final = pd.DataFrame(todos_produtos)

        # Converter colunas numéricas
        def conv_num(val):
            if isinstance(val, str) and val:
                try:
                    return float(val.replace('.', '').replace(',', '.'))
                except ValueError:
                    return val
            return val

        for col in ['Qtde', 'Pr. Unit', 'Pr. Emb', 'Vlr. Total', 'Emb Qtd']:
            if col in df_final.columns:
                df_final[col] = df_final[col].apply(conv_num)

        # EAN para numérico (preserva zeros à esquerda não são comuns em EAN)
        if 'EAN' in df_final.columns:
            df_final['EAN'] = pd.to_numeric(df_final['EAN'], errors='coerce').fillna(0).astype('int64')

        return [df_final]


class BernardaoV2Extractor(PdfExtractor):
    """
    Extrator BERNARDÃO V2 — formato REDE BIZ texto (sem tabela).
    Âncora de produto: CodForn CodInterno DescAbrev Emb EmbQtd Qtde ValUnit ValTotal ...
    Suporta múltiplos PDFs (um por loja) concatenando todos em um único DataFrame.
    """

    # Regex da linha-âncora de produto
    # Ex: '100315 33219 BEB.ENGOV CX 6 2,00 46,1500 92,30 92,30 0,00 ...'
    _RE_PRODUTO = re.compile(
        r'^(\d+)\s+'           # g1: Cód Fornecedor
        r'(\d+)\s+'            # g2: Cód Interno
        r'(.+?)\s+'            # g3: Descrição abreviada
        r'(CX|UN|PC|KG|LT|PT|FR|FD|DZ|FD)\s+'  # g4: Emb tipo
        r'(\d+)\s+'            # g5: Emb qtd
        r'([\d,]+)\s+'         # g6: Qtde
        r'([\d,]+)\s+'         # g7: Val Unit
        r'([\d,]+)'            # g8: Val Total Item
    )

    _RE_PEDIDO   = re.compile(r'PEDIDO DE COMPRAS\s+(\S+)')
    _RE_CNPJ     = re.compile(r'CNPJ\s+([\d\.\/\-]+)')
    _RE_LOJA     = re.compile(r'R\. Social .+?LTDA\s+(.+?)(?:\s+R\. Social|\s+Endere|$)', re.DOTALL)
    _RE_EMISSAO  = re.compile(r'Data da emiss[aã]o\s+([\d\/]+)', re.IGNORECASE)
    _RE_ENTREGA  = re.compile(r'Previs[aã]o de entrega\s+([\d\/]+)', re.IGNORECASE)
    _RE_DLIMITE  = re.compile(r'Data limite para entrega\s+([\d\/]+)', re.IGNORECASE)
    _RE_TOTAL    = re.compile(r'Valor total do pedido\s+([\d\.,]+)', re.IGNORECASE)
    _RE_EAN      = re.compile(r'EANs?:\s*([\d,\s]+)')

    def _conv_num(self, val):
        if isinstance(val, str) and val:
            try:
                return float(val.replace('.', '').replace(',', '.'))
            except ValueError:
                return 0.0
        return 0.0

    def _extrair_cabecalho(self, texto):
        """Extrai metadados do cabeçalho do PDF."""
        info = {
            'Nº Pedido': '',
            'CNPJ Loja': '',
            'Loja': '',
            'Data Emissão': '',
            'Previsão Entrega': '',
            'Data Limite Entrega': '',
            'Valor Total Pedido': '',
        }

        m = self._RE_PEDIDO.search(texto)
        if m:
            info['Nº Pedido'] = m.group(1).strip()

        # CNPJ do cliente (segundo CNPJ que aparece, que é o da loja)
        cnpjs = self._RE_CNPJ.findall(texto)
        if len(cnpjs) >= 2:
            info['CNPJ Loja'] = cnpjs[1]
        elif cnpjs:
            info['CNPJ Loja'] = cnpjs[0]

        # Nome da loja — aparece após "SUPERMERCADO BERNARDAO LTDA"
        m = re.search(r'SUPERMERCADO BERNARDAO LTDA\s+(SUPERMERCADO BERNARDAO[^\n]+)', texto)
        if m:
            info['Loja'] = m.group(1).strip()

        m = self._RE_EMISSAO.search(texto)
        if m:
            info['Data Emissão'] = m.group(1)

        m = self._RE_ENTREGA.search(texto)
        if m:
            info['Previsão Entrega'] = m.group(1)

        m = self._RE_DLIMITE.search(texto)
        if m:
            info['Data Limite Entrega'] = m.group(1)

        m = self._RE_TOTAL.search(texto)
        if m:
            info['Valor Total Pedido'] = m.group(1)

        return info

    def extract(self, file_path):
        try:
            with pdfplumber.open(file_path) as pdf:
                texto_completo = ''
                for page in pdf.pages:
                    t = page.extract_text()
                    if t:
                        texto_completo += t + '\n'
        except Exception as e:
            print(f"Erro no BernardaoV2Extractor (leitura): {e}")
            return []

        cabecalho = self._extrair_cabecalho(texto_completo)
        linhas = texto_completo.split('\n')

        produtos_list = []
        current_produto = None
        in_produtos = False   # True após detectar o cabeçalho da seção de itens

        for i, linha in enumerate(linhas):
            linha_s = linha.strip()

            # Detecta início da seção de produtos pela linha de cabeçalho
            if 'a Receber' in linha_s and 'Unit.' in linha_s:
                in_produtos = True
                continue

            # Detecta fim da seção
            if in_produtos and ('TOTAIS' in linha_s or 'DADOS ADICIONAIS' in linha_s):
                if current_produto:
                    produtos_list.append(current_produto)
                    current_produto = None
                in_produtos = False
                continue

            if not in_produtos:
                continue

            # Tenta casar linha-âncora de produto
            m = self._RE_PRODUTO.match(linha_s)
            if m:
                # Salva produto anterior
                if current_produto:
                    produtos_list.append(current_produto)

                current_produto = {
                    'Nº Pedido':        cabecalho['Nº Pedido'],
                    'CNPJ Loja':        cabecalho['CNPJ Loja'],
                    'Loja':             cabecalho['Loja'],
                    'Data Emissão':     cabecalho['Data Emissão'],
                    'Previsão Entrega': cabecalho['Previsão Entrega'],
                    'Cód Fornecedor':   m.group(1),
                    'Cód Interno':      m.group(2),
                    'Descrição':        m.group(3).strip(),
                    'Embalagem':        m.group(4),
                    'Emb Qtd':          int(m.group(5)),
                    'Qtde':             self._conv_num(m.group(6)),
                    'Val Unit':         self._conv_num(m.group(7)),
                    'Val Total':        self._conv_num(m.group(8)),
                    'EAN':              '',
                }
                continue

            # Linhas de continuação (descrição complementar e EAN)
            if current_produto:
                # EAN
                m_ean = self._RE_EAN.match(linha_s)
                if m_ean:
                    ean_raw = m_ean.group(1).strip().split(',')[0].strip()
                    current_produto['EAN'] = ean_raw
                    continue

                # Ignora linhas puramente numéricas (sub-totais, etc.)
                if re.match(r'^[\d,\.\s]+$', linha_s):
                    continue

                # Ignora rodapé/cabeçalho de página
                skip_terms = ['PEDIDO DE COMPRAS', 'FORNECEDOR', 'R. Social',
                              'Endere', 'Bairro', 'Cidade', 'Cep', 'Inscri',
                              'ENDERECO', 'COBRAN', 'ENTREGA', 'Cod Forn']
                if any(t in linha_s for t in skip_terms):
                    continue

                # Acumula descrição
                if linha_s:
                    current_produto['Descrição'] += ' ' + linha_s

        # Garante que o último produto seja salvo
        if current_produto:
            produtos_list.append(current_produto)

        if not produtos_list:
            return []

        df = pd.DataFrame(produtos_list)

        # EAN como inteiro
        if 'EAN' in df.columns:
            df['EAN'] = pd.to_numeric(df['EAN'], errors='coerce').fillna(0).astype('int64')

        # Limpa espaços extras na descrição
        if 'Descrição' in df.columns:
            df['Descrição'] = df['Descrição'].str.strip()

        return [df]

class BomPrecoExtractor(PdfExtractor):
    """Extração específica para pedidos BOM PREÇO"""
    
    def extract(self, file_path):
        try:
            produtos = []
            
            # Limites baseados no alinhamento das colunas (x0 até x1 estimado)
            cols = {
                'Código Fornecedor': (0, 50),
                'Descrição': (50, 245),
                'EAN': (245, 310),
                'Saldo Atual': (310, 365),
                'Custo Última Compra': (365, 425),
                'Qtd. Última Compra': (425, 475),
                'Data Última Compra': (475, 530),
                'Qtd. Venda': (530, 590),
                'Gramatura': (590, 640),
                'Embalagem': (640, 680),
                'Quantidade': (680, 740),
                'Preço': (740, 800)
            }
            
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    words = page.extract_words()
                    
                    lines = []
                    current_line = []
                    current_top = None
                    
                    # Ordena palavras por posição vertical (linha) e depois horizontal (coluna)
                    words = sorted(words, key=lambda w: (w['top'], w['x0']))
                    
                    for w in words:
                        if current_top is None:
                            current_top = w['top']
                            current_line.append(w)
                        elif abs(w['top'] - current_top) < 3: # Margem de erro na mesma linha
                            current_line.append(w)
                        else:
                            lines.append(current_line)
                            current_line = [w]
                            current_top = w['top']
                    if current_line:
                        lines.append(current_line)
                        
                    current_produto = None
                    for line in lines:
                        # Checa se é linha principal do produto (Código na col 0)
                        cod_words = [w for w in line if cols['Código Fornecedor'][0] <= w['x0'] < cols['Código Fornecedor'][1]]
                        if cod_words and cod_words[0]['text'].isdigit():
                            if current_produto:
                                produtos.append(current_produto)
                            
                            current_produto = {k: '' for k in cols.keys()}
                            
                            for w in line:
                                for col_name, (x_min, x_max) in cols.items():
                                    word_center = (w['x0'] + w['x1']) / 2
                                    if x_min <= word_center < x_max:
                                        if current_produto[col_name]:
                                            current_produto[col_name] += ' ' + w['text']
                                        else:
                                            current_produto[col_name] = w['text']
                                        break
                        elif current_produto:
                            # Verifica se é continuação da descrição ou cabeçalho intruso
                            texto_linha = ' '.join([w['text'] for w in line])
                            if 'Página' in texto_linha or 'Local de Estoque' in texto_linha or 'Fornecedor' in texto_linha or 'Super Bom Preço' in texto_linha:
                                current_produto = None # Corta o produto se achou cabeçalho/rodapé
                                continue
                                
                            desc_words = [w for w in line if cols['Descrição'][0] <= w['x0'] < cols['Descrição'][1]]
                            # Apenas adiciona se tiver palavras SOMENTE na coluna de descrição
                            outras_cols = [w for w in line if not (cols['Descrição'][0] <= w['x0'] < cols['Descrição'][1])]
                            if desc_words and not outras_cols:
                                extra_desc = ' '.join(w['text'] for w in desc_words)
                                current_produto['Descrição'] += ' ' + extra_desc
                    
                    if current_produto:
                        produtos.append(current_produto)
                        current_produto = None

            if not produtos:
                return []
                
            df = pd.DataFrame(produtos)
            
            # Formatação de campos numéricos para excel
            def conv_num(val):
                if isinstance(val, str) and val.strip():
                    val_clean = val.replace('.', '').replace(',', '.')
                    try:
                        return float(val_clean)
                    except ValueError:
                        return 0.0
                return val
                
            cols_to_convert = ['Quantidade', 'Saldo Atual', 'Custo Última Compra', 'Qtd. Última Compra', 'Qtd. Venda', 'Preço']
            for c in cols_to_convert:
                if c in df.columns:
                    df[c] = df[c].apply(conv_num)
                    
            if 'EAN' in df.columns:
                df['EAN'] = pd.to_numeric(df['EAN'], errors='coerce').fillna(0).astype('int64')
                
            if 'Código Fornecedor' in df.columns:
                df['Código Fornecedor'] = pd.to_numeric(df['Código Fornecedor'], errors='coerce').fillna(0).astype('int64')
                
            return [df]
            
        except Exception as e:
            print(f"Error in BomPrecoExtractor: {e}")
            return []

class KiJoiaExtractor(PdfExtractor):
    """Extrator para formato KI JOIA (suporta formato original de pedido e formato novo de pré-pedido)"""

    # Regex matching the product lines in original kijoia.pdf:
    # E.g. "67348 7896094910904 ADOCANTE LIQ ZERO CAL 100ML SACARINA UN 48 5,88 0,00 18,0 282,24"
    _RE_PRODUTO = re.compile(
        r'^(\d+)\s+'                         # 1. Código
        r'(\d{8,14})\s+'                     # 2. GTIN (EAN)
        r'(.+?)\s+'                          # 3. Descrição
        r'([A-Z/]+)\s+'                      # 4. Cmp (Uni)
        r'(\d+)\s+'                          # 5. Quant Pedida
        r'([\d\.,\-]+)\s+'                   # 6. Preço Compra
        r'([\d\.,\-]+)\s+'                   # 7. Valor Desc (or Acrés)
        r'([\d\.,\-]+)\s+'                   # 8. Icms
        r'([\d\.,\-]+)$'                     # 9. Valor Líquido
    )

    def _is_numeric_token(self, token):
        # Check if it matches a date
        if re.match(r'^\d{2}/\d{2}/\d{4}$', token):
            return True
        # Check if it's a number (possibly negative, with dots or commas)
        clean_token = token.replace('.', '').replace(',', '').replace('-', '')
        if clean_token.isdigit():
            return True
        return False

    def extract(self, file_path):
        produtos = []
        
        try:
            layout_pre_pedido = False
            # First pass: open pdf and check if it's a pre-pedido layout
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    text = page.extract_text() or ""
                    if "PR-PEDIDO" in text or "PRÉ-PEDIDO" in text or "Epc401" in text:
                        layout_pre_pedido = True
                        break
            
            if layout_pre_pedido:
                # NEW PRE-PEDIDO LAYOUT PARSING
                info_cabecalho = {
                    'Empresas': '',
                    'Data Pedido': '',
                    'Fornecedor': '',
                    'CNPJ Fornecedor': '',
                    'Inscrição Estadual': ''
                }
                
                with pdfplumber.open(file_path) as pdf:
                    for page in pdf.pages:
                        text = page.extract_text() or ""
                        
                        # Extract header metadata if not already filled
                        if not info_cabecalho['Empresas']:
                            m_emp = re.search(r'EMPRESAS:\s*([\d,\s]+?)(?=\s+\d{2}/\d{2}/\d{4}|\n|$)', text)
                            if m_emp:
                                info_cabecalho['Empresas'] = m_emp.group(1).strip()
                                
                        if not info_cabecalho['Data Pedido']:
                            m_data = re.search(r'EMPRESAS:.*?(\d{2}/\d{2}/\d{4})', text)
                            if m_data:
                                info_cabecalho['Data Pedido'] = m_data.group(1).strip()
                                
                        if not info_cabecalho['Fornecedor']:
                            m_forn = re.search(r'Fornecedor:\s*(.+?)(?:\s+Vendedor:|\n|$)', text)
                            if m_forn:
                                info_cabecalho['Fornecedor'] = m_forn.group(1).strip()
                                
                        if not info_cabecalho['CNPJ Fornecedor']:
                            m_cnpj = re.search(r'CNPJ/CPF:\s*([\d\.\/\-]+)', text)
                            if m_cnpj:
                                info_cabecalho['CNPJ Fornecedor'] = m_cnpj.group(1).strip()
                                
                        if not info_cabecalho['Inscrição Estadual']:
                            m_ie = re.search(r'Ins:\s*(\d+)', text)
                            if m_ie:
                                info_cabecalho['Inscrição Estadual'] = m_ie.group(1).strip()
                        
                        lines = text.split("\n")
                        for line in lines:
                            line_limpa = line.strip()
                            if not line_limpa:
                                continue
                                
                            tokens = line_limpa.split()
                            if not tokens or not tokens[0].isdigit():
                                continue
                                
                            # Filter out metadata lines
                            lower_line = line_limpa.lower()
                            if any(k in lower_line for k in ["fornecedor:", "processado por", "empresas:", "pré-pedido", "pr-pedido", "total de produtos", "código", "departamento:", "categoria:"]):
                                continue
                                
                            # Scan from right to left to find unit index
                            unit_idx = -1
                            for i in range(len(tokens) - 1, 0, -1):
                                if not self._is_numeric_token(tokens[i]):
                                    unit_idx = i
                                    break
                                    
                            if unit_idx <= 0:
                                continue
                                
                            unit = tokens[unit_idx]
                            head = tokens[:unit_idx]
                            tail = tokens[unit_idx+1:]
                            
                            codigo = head[0]
                            rest = head[1:]
                            
                            gtin = ""
                            if rest and re.match(r'^\d{8,14}$', rest[-1]):
                                gtin = rest[-1]
                                descricao = " ".join(rest[:-1])
                            else:
                                descricao = " ".join(rest)
                                
                            # Parse tail numeric values
                            if len(tail) < 3:
                                continue
                                
                            prc_venda = tail[-1]
                            prc_mrg_zero = tail[-2]
                            prc_efetivo = tail[-3]
                            
                            remaining_tail = tail[:-3]
                            
                            date_idx = -1
                            for idx, tok in enumerate(remaining_tail):
                                if re.match(r'^\d{2}/\d{2}/\d{4}$', tok):
                                    date_idx = idx
                                    break
                                    
                            data_ult_cpr = ""
                            qnt_ult_cpr = ""
                            
                            if date_idx != -1:
                                data_ult_cpr = remaining_tail[date_idx]
                                if date_idx + 1 < len(remaining_tail):
                                    qnt_ult_cpr = remaining_tail[date_idx + 1]
                                before_date = remaining_tail[:date_idx]
                            else:
                                before_date = remaining_tail
                                
                            estoque_disp = ""
                            mes1 = ""
                            mes2 = ""
                            
                            if len(before_date) >= 3:
                                estoque_disp = before_date[0]
                                mes1 = before_date[1]
                                mes2 = before_date[2]
                            elif len(before_date) == 2:
                                estoque_disp = before_date[0]
                                mes1 = before_date[1]
                            elif len(before_date) == 1:
                                estoque_disp = before_date[0]
                                
                            item = {
                                'Código': codigo,
                                'Descrição': descricao,
                                'EAN': gtin,  # Maps GTIN to EAN for consistency
                                'Un.': unit,
                                'Estoque disp.': estoque_disp,
                                'Mês 1': mes1,
                                'Mês 2': mes2,
                                'Data últ. cpr.': data_ult_cpr,
                                'Qnt. últ. cpr.': qnt_ult_cpr,
                                'Prç. efetivo': prc_efetivo,
                                'Prç. mrg. zero': prc_mrg_zero,
                                'Prç. venda': prc_venda
                            }
                            # Add header metadata
                            for k, v in info_cabecalho.items():
                                item[k] = v
                            produtos.append(item)
            
            else:
                # ORIGINAL LAYOUT PARSING
                info_cabecalho = {
                    'Nº Pedido': '',
                    'CNPJ Loja': '',
                    'Loja': '',
                    'Fornecedor': '',
                    'Data Pedido': '',
                    'Previsão Entrega': ''
                }
                
                with pdfplumber.open(file_path) as pdf:
                    for page in pdf.pages:
                        text = page.extract_text() or ""
                        
                        m_pedido = re.search(r'N[uú]mero do Pedido:\s*(\d+)', text)
                        if m_pedido:
                            info_cabecalho['Nº Pedido'] = m_pedido.group(1).strip()
                            
                        m_cnpj = re.search(r'CNPJ:\s*([\d\.\/\-]+)', text)
                        if m_cnpj:
                            info_cabecalho['CNPJ Loja'] = m_cnpj.group(1).strip()
                            
                        m_loja = re.search(r'Empresa do Pedido:\s*(.+?)(?:\n|$)', text)
                        if m_loja:
                            info_cabecalho['Loja'] = m_loja.group(1).strip()
                            
                        m_forn = re.search(r'Fornecedor:\s*(.+?)(?:\n|$)', text)
                        if m_forn:
                            info_cabecalho['Fornecedor'] = m_forn.group(1).strip()
                            
                        m_data = re.search(r'Data do Pedido:\s*([\d\/]+)', text)
                        if m_data:
                            info_cabecalho['Data Pedido'] = m_data.group(1).strip()
                            
                        m_prev = re.search(r'Previs[aã]o de entrega:\s*([\d\/]+)', text)
                        if m_prev:
                            info_cabecalho['Previsão Entrega'] = m_prev.group(1).strip()

                        lines = text.split("\n")
                        for line in lines:
                            line_limpa = line.strip()
                            if not line_limpa:
                                continue
                            
                            if re.match(r'^\d+\s+\d+\s+', line_limpa):
                                match = self._RE_PRODUTO.match(line_limpa)
                                if match:
                                    item = {
                                        'Código': match.group(1),
                                        'EAN': match.group(2),
                                        'Descrição': match.group(3),
                                        'Cmp': match.group(4),
                                        'Quant Pedida': match.group(5),
                                        'Preço Compra': match.group(6),
                                        'Valor Desc': match.group(7),
                                        'Icms': match.group(8),
                                        'Valor Líquido': match.group(9)
                                    }
                                    for k, v in info_cabecalho.items():
                                        item[k] = v
                                    produtos.append(item)
                                    
            if produtos:
                df = pd.DataFrame(produtos)
                
                # Conversion function for floating values
                def conv_num(val):
                    if isinstance(val, str):
                        val_clean = val.replace('.', '').replace(',', '.')
                        try:
                            return float(val_clean)
                        except ValueError:
                            return 0.0
                    return val
                
                cols_float = [
                    'Quant Pedida', 'Preço Compra', 'Valor Desc', 'Icms', 'Valor Líquido',
                    'Estoque disp.', 'Mês 1', 'Mês 2', 'Qnt. últ. cpr.', 'Prç. efetivo', 'Prç. mrg. zero', 'Prç. venda'
                ]
                for c in cols_float:
                    if c in df.columns:
                        df[c] = df[c].apply(conv_num)
                        
                if 'EAN' in df.columns:
                    df['EAN'] = pd.to_numeric(df['EAN'], errors='coerce').fillna(0).astype('int64')
                    
                if 'Código' in df.columns:
                    df['Código'] = pd.to_numeric(df['Código'], errors='coerce').fillna(0).astype('int64')
                    
                return [df]
            else:
                return []
                
        except Exception as e:
            print(f"Error in KiJoiaExtractor: {e}")
            return []


class KiJoiaPedidoExtractor(PdfExtractor):
    """Extrator para o formato KI JOIA PEDIDO (Pedidos de Compra)"""

    _RE_PRODUTO = re.compile(
        r'^(\d+)\s+'                         # 1. Código
        r'(\d{8,14})\s+'                     # 2. GTIN (EAN)
        r'(.+?)\s+'                          # 3. Descrição
        r'([A-Z/]+)\s+'                      # 4. Cmp (Uni)
        r'(\d+)\s+'                          # 5. Quant Pedida
        r'([\d\.,\-]+)\s+'                   # 6. Preço Compra
        r'([\d\.,\-]+)\s+'                   # 7. Valor Desc (or Acrés)
        r'([\d\.,\-]+)\s+'                   # 8. Icms
        r'([\d\.,\-]+)$'                     # 9. Valor Líquido
    )

    def extract(self, file_path):
        produtos = []
        info_cabecalho = {
            'Nº Pedido': '',
            'CNPJ Loja': '',
            'Loja': '',
            'Fornecedor': '',
            'Data Pedido': '',
            'Previsão Entrega': ''
        }
        
        try:
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    text = page.extract_text() or ""
                    
                    m_pedido = re.search(r'N[uú]mero do Pedido:\s*(\d+)', text)
                    if m_pedido:
                        info_cabecalho['Nº Pedido'] = m_pedido.group(1).strip()
                        
                    m_cnpj = re.search(r'CNPJ:\s*([\d\.\/\-]+)', text)
                    if m_cnpj:
                        info_cabecalho['CNPJ Loja'] = m_cnpj.group(1).strip()
                        
                    m_loja = re.search(r'Empresa do Pedido:\s*(.+?)(?:\n|$)', text)
                    if m_loja:
                        info_cabecalho['Loja'] = m_loja.group(1).strip()
                        
                    m_forn = re.search(r'Fornecedor:\s*(.+?)(?:\n|$)', text)
                    if m_forn:
                        info_cabecalho['Fornecedor'] = m_forn.group(1).strip()
                        
                    m_data = re.search(r'Data do Pedido:\s*([\d\/]+)', text)
                    if m_data:
                        info_cabecalho['Data Pedido'] = m_data.group(1).strip()
                        
                    m_prev = re.search(r'Previs[aã]o de entrega:\s*([\d\/]+)', text)
                    if m_prev:
                        info_cabecalho['Previsão Entrega'] = m_prev.group(1).strip()

                    lines = text.split("\n")
                    for line in lines:
                        line_limpa = line.strip()
                        if not line_limpa:
                            continue
                        
                        if re.match(r'^\d+\s+\d+\s+', line_limpa):
                            match = self._RE_PRODUTO.match(line_limpa)
                            if match:
                                item = {
                                    'Código': match.group(1),
                                    'EAN': match.group(2),
                                    'Descrição': match.group(3),
                                    'Cmp': match.group(4),
                                    'Quant Pedida': match.group(5),
                                    'Preço Compra': match.group(6),
                                    'Valor Desc': match.group(7),
                                    'Icms': match.group(8),
                                    'Valor Líquido': match.group(9)
                                }
                                for k, v in info_cabecalho.items():
                                    item[k] = v
                                produtos.append(item)
                                
            if produtos:
                df = pd.DataFrame(produtos)
                
                # Conversion function for floating values
                def conv_num(val):
                    if isinstance(val, str):
                        val_clean = val.replace('.', '').replace(',', '.')
                        try:
                            return float(val_clean)
                        except ValueError:
                            return 0.0
                    return val
                
                cols_float = ['Quant Pedida', 'Preço Compra', 'Valor Desc', 'Icms', 'Valor Líquido']
                for c in cols_float:
                    if c in df.columns:
                        df[c] = df[c].apply(conv_num)
                        
                if 'EAN' in df.columns:
                    df['EAN'] = pd.to_numeric(df['EAN'], errors='coerce').fillna(0).astype('int64')
                    
                if 'Código' in df.columns:
                    df['Código'] = pd.to_numeric(df['Código'], errors='coerce').fillna(0).astype('int64')
                    
                return [df]
            else:
                return []
                
        except Exception as e:
            print(f"Error in KiJoiaPedidoExtractor: {e}")
            return []


class ZebuExtractor(PdfExtractor):
    """
    Extrator específico para pedidos de compra ZEBU CARNES SUPERMERCADOS LTDA
    gerados pelo sistema TOTVS via Rede Biz.

    Estrutura do PDF:
    - Cabeçalho: 'PEDIDO DE COMPRAS 985179/M' (número com sufixo /M, /L, etc.)
    - Fornecedor: REDE BIZ SERV.DISTRI.DE PRODUTOS S.A
    - Cliente: ZEBU CARNES SUPERMERCADOS LTDA com CNPJ e endereço
    - Produtos: CodForn  Tipo  Emb  QtdeEmb  Qtde  ValUnit  ValTotal  zeros...  Descrição
    - EANs: linha seguinte com 'EANs: <codigo>'
    - Totais e dados adicionais na última página
    """

    def _extract_text_by_coords(self, page):
        """Reconstrói linhas pelo eixo Y usando pdfplumber, evitando mistura de colunas."""
        try:
            words = page.extract_words(x_tolerance=3, y_tolerance=3)
            if not words:
                return ""
            words = sorted(words, key=lambda w: (w['top'], w['x0']))

            lines = []
            current_line = []
            current_top = words[0]['top']

            for word in words:
                if abs(word['top'] - current_top) <= 4:
                    current_line.append(word)
                else:
                    if current_line:
                        current_line.sort(key=lambda w: w['x0'])
                        lines.append(' '.join(w['text'] for w in current_line))
                    current_line = [word]
                    current_top = word['top']

            if current_line:
                current_line.sort(key=lambda w: w['x0'])
                lines.append(' '.join(w['text'] for w in current_line))

            return '\n'.join(lines)
        except Exception as e:
            print(f"Erro em _extract_text_by_coords: {e}")
            return page.extract_text() or ""

    def extract(self, file_path):
        try:
            texto_completo = ""
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    text = self._extract_text_by_coords(page)
                    if text:
                        texto_completo += text + "\n"

            self.debug_text = texto_completo
            linhas = texto_completo.split('\n')
            return self._process_text(linhas)
        except Exception as e:
            print(f"Erro no ZebuExtractor: {e}")
            return []

    def _novo_pedido(self, numero):
        return {
            'Número do Pedido': numero,
            'Fornecedor': 'REDE BIZ SERV.DISTRI.DE PRODUTOS S.A',
            'CNPJ Fornecedor': '09.201.728/0002-37',
            'Cliente': 'ZEBU CARNES SUPERMERCADOS LTDA',
            'CNPJ Cliente': '',
            'Endereço Entrega': '',
            'Cidade Entrega': '',
            'Data Emissão': '',
            'Previsão Entrega': '',
            'Data Limite Entrega': '',
            'Condição Frete': '',
            'Valor Total': '',
        }

    def _conv_num(self, val):
        if isinstance(val, str):
            val = val.strip().replace('.', '').replace(',', '.')
            try:
                return float(val)
            except ValueError:
                return 0.0
        return val

    def _process_text(self, linhas):
        print("--- [ZEBU EXTRACTOR] Iniciando processamento ---")

        pedidos = []
        produtos_list = []

        current_pedido = None
        current_produto = None
        in_produtos_section = False

        # Bloqueadores: linhas que encerram a seção de produtos ou devem ser ignoradas
        BLOQUEADORES = [
            'TOTAIS', 'DADOS ADICIONAIS', 'TOTVSVAREJO', 'RELPEDSUPRIM',
            'TOTVS Varejo', 'JUSTIFICATIVA', 'ADVERTÊNCIA', 'ADVERT',
        ]
        # Termos que indicam início de cabeçalho de página repetida (ignorar)
        CABECALHO_TERMOS = [
            'R. Social', 'Bairro', 'Cidade', 'Cep', 'Inscrição', 'Inscri',
            'ENDEREÇO PARA', 'Transportador', 'Cod Forn', 'Valor Unit',
            'FORNECEDOR', 'DADOS PARA FATURAMENTO', '(Unt.)', '(Tot.)',
        ]

        for linha in linhas:
            # Normalizar espaços
            linha_limpa = ' '.join(linha.split())
            if not linha_limpa:
                continue

            upper = linha_limpa.upper()

            # ── Detectar novo pedido ──────────────────────────────────────────
            match_pedido = re.search(
                r'PEDIDO\s+DE\s+COMPRAS\s+([\dA-Z\/]+)', linha_limpa, re.IGNORECASE
            )
            if match_pedido:
                novo_num = match_pedido.group(1).strip()

                if current_pedido is None:
                    current_pedido = self._novo_pedido(novo_num)
                    in_produtos_section = False
                elif current_pedido['Número do Pedido'] != novo_num:
                    # Salvar produto e pedido anteriores
                    if current_produto and current_produto.get('Código Fornecedor'):
                        produtos_list.append(current_produto.copy())
                        current_produto = None
                    pedidos.append(current_pedido)
                    current_pedido = self._novo_pedido(novo_num)
                    in_produtos_section = False
                # Mesmo número = continuação em nova página → apenas segue
                continue

            if current_pedido is None:
                continue

            # ── CNPJ Cliente ──────────────────────────────────────────────────
            if 'CNPJ' in linha_limpa and not current_pedido['CNPJ Cliente']:
                cnpjs = re.findall(r'\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2}', linha_limpa)
                for cnpj in cnpjs:
                    if cnpj != '09.201.728/0002-37':  # Não é o fornecedor
                        current_pedido['CNPJ Cliente'] = cnpj
                        break

            # ── Dados finais (última página) ──────────────────────────────────
            if 'Valor total do pedido' in linha_limpa:
                m = re.search(r'Valor total do pedido\s+([\d\.,]+)', linha_limpa)
                if m:
                    current_pedido['Valor Total'] = m.group(1)

            if 'Data da emiss' in linha_limpa:
                m = re.search(r'(\d{2}/\d{2}/\d{4})', linha_limpa)
                if m:
                    current_pedido['Data Emissão'] = m.group(1)

            if 'Previs' in linha_limpa and 'entrega' in linha_limpa.lower():
                m = re.search(r'(\d{2}/\d{2}/\d{4})', linha_limpa)
                if m:
                    current_pedido['Previsão Entrega'] = m.group(1)

            if 'Data limite para entrega' in linha_limpa:
                m = re.search(r'(\d{2}/\d{2}/\d{4})', linha_limpa)
                if m:
                    current_pedido['Data Limite Entrega'] = m.group(1)

            if 'Condi' in linha_limpa and 'frete' in linha_limpa.lower():
                m = re.search(r'frete\s+(\w+)', linha_limpa, re.IGNORECASE)
                if m:
                    current_pedido['Condição Frete'] = m.group(1)

            # ── Fim da seção de produtos ──────────────────────────────────────
            if any(b.upper() in upper for b in BLOQUEADORES):
                if current_produto and current_produto.get('Código Fornecedor'):
                    produtos_list.append(current_produto.copy())
                    current_produto = None
                in_produtos_section = False

                # Capturar TOTAIS da linha
                if 'TOTAIS' in upper:
                    nums = re.findall(r'[\d]+,[\d]+', linha_limpa)
                    if len(nums) >= 2 and not current_pedido['Valor Total']:
                        current_pedido['Valor Total'] = nums[1]  # Segundo = valor bruto
                continue

            # ── Pular cabeçalhos repetidos ────────────────────────────────────
            if any(t in linha_limpa for t in CABECALHO_TERMOS):
                continue

            # ── Detectar início de seção de produtos ──────────────────────────
            # Linha que começa com código (5-6 dígitos) seguida de tipo de produto
            # e embalagem e números: ex: "8643 EXTRATO TOM CX 48 2,00 155,5200 ..."
            # Formato: <CodForn> <Desc...> <Emb> <QtdEmb> <Qtde> <ValUnit> <ValTotal> ...zeros
            regex_produto = re.compile(
                r'^(\d{4,6})\s+'          # Código Fornecedor (4-6 dígitos)
                r'(.+?)\s+'               # Descrição (texto)
                r'(CX|UN|PC|KG|LT)\s+'   # Tipo embalagem
                r'(\d+)\s+'              # Qtde por embalagem
                r'([\d]+,[\d]+)\s+'      # Quantidade pedida
                r'([\d]+,[\d]+)\s+'      # Valor unitário
                r'([\d]+,[\d]+)',         # Valor total
                re.IGNORECASE
            )

            m_prod = regex_produto.match(linha_limpa)

            if m_prod:
                in_produtos_section = True
                # Salvar produto anterior
                if current_produto and current_produto.get('Código Fornecedor'):
                    produtos_list.append(current_produto.copy())

                desc_raw = m_prod.group(2).strip()
                emb_tipo = m_prod.group(3).upper()
                emb_qtd = m_prod.group(4)
                embalagem = f"{emb_tipo} {emb_qtd}"

                current_produto = {
                    'Número do Pedido': current_pedido['Número do Pedido'],
                    'Código Fornecedor': m_prod.group(1),
                    'Descrição': desc_raw,
                    'Embalagem': embalagem,
                    'Quantidade': m_prod.group(5),
                    'Valor Unit.': m_prod.group(6),
                    'Valor Total Item': m_prod.group(7),
                    'EAN': '',
                }
                continue

            # ── Linha de EAN ──────────────────────────────────────────────────
            if 'EANs:' in linha_limpa and current_produto:
                m_ean = re.search(r'EANs?:\s*([\d,\s]+)', linha_limpa)
                if m_ean:
                    # Pega o primeiro EAN (pode haver múltiplos separados por vírgula)
                    eans = m_ean.group(1).replace(' ', '').split(',')
                    # Filtra EANs válidos (>= 8 dígitos)
                    eans_validos = [e.strip() for e in eans if len(e.strip()) >= 8]
                    current_produto['EAN'] = eans_validos[0] if eans_validos else m_ean.group(1).strip()

                # Verificar se a linha de EAN vem junto com próximo produto
                # ex: "EANs: 7896036000793  36130  EXTRATO TOM  CX  24  1,00  ..."
                resto = re.sub(r'EANs?:\s*[\d,\s]+', '', linha_limpa).strip()
                if resto:
                    m_prox = regex_produto.match(resto)
                    if m_prox:
                        if current_produto and current_produto.get('Código Fornecedor'):
                            produtos_list.append(current_produto.copy())
                        desc_raw = m_prox.group(2).strip()
                        emb_tipo = m_prox.group(3).upper()
                        emb_qtd = m_prox.group(4)
                        embalagem = f"{emb_tipo} {emb_qtd}"
                        current_produto = {
                            'Número do Pedido': current_pedido['Número do Pedido'],
                            'Código Fornecedor': m_prox.group(1),
                            'Descrição': desc_raw,
                            'Embalagem': embalagem,
                            'Quantidade': m_prox.group(5),
                            'Valor Unit.': m_prox.group(6),
                            'Valor Total Item': m_prox.group(7),
                            'EAN': '',
                        }
                continue

            # ── Continuação de descrição (linha sem número no início) ─────────
            if in_produtos_section and current_produto:
                # Ignorar linhas que são claramente dados de rodapé
                ignorar = [
                    'Prazo', 'Desconto', 'Taxa', 'Data', 'Previsão', 'Volume',
                    'Peso', 'UBERABA', 'ZEBU CARNES', 'Nro pedido', 'OBSERVA',
                ]
                if any(ig in linha_limpa for ig in ignorar):
                    continue
                # Linha de continuação da descrição (não começa com número de produto)
                if not re.match(r'^\d{4,6}\s', linha_limpa) and 'EANs:' not in linha_limpa:
                    # Checar se é texto descritivo (tem pelo menos uma letra)
                    if re.search(r'[A-Za-z]', linha_limpa) and len(linha_limpa) > 2:
                        current_produto['Descrição'] += ' ' + linha_limpa

        # Salvar últimos registros
        if current_produto and current_produto.get('Código Fornecedor'):
            produtos_list.append(current_produto.copy())
        if current_pedido:
            pedidos.append(current_pedido)

        # ── Montar DataFrames ─────────────────────────────────────────────────
        dfs = []

        if pedidos:
            df_pedidos = pd.DataFrame(pedidos)
            dfs.append(df_pedidos)

        if produtos_list:
            df_produtos = pd.DataFrame(produtos_list)

            # Limpar descrição (remover texto de rodapé que possa ter vazado)
            if 'Descrição' in df_produtos.columns:
                df_produtos['Descrição'] = df_produtos['Descrição'].str.strip()

            # Converter colunas numéricas
            for col in ['Quantidade', 'Valor Unit.', 'Valor Total Item']:
                if col in df_produtos.columns:
                    df_produtos[col] = df_produtos[col].apply(self._conv_num)

            # Converter Código Fornecedor para inteiro
            if 'Código Fornecedor' in df_produtos.columns:
                df_produtos['Código Fornecedor'] = pd.to_numeric(
                    df_produtos['Código Fornecedor'], errors='coerce'
                ).fillna(0).astype('int64')

            # Converter EAN para inteiro
            if 'EAN' in df_produtos.columns:
                df_produtos['EAN'] = pd.to_numeric(
                    df_produtos['EAN'], errors='coerce'
                ).fillna(0).astype('int64')

            dfs.append(df_produtos)

        return dfs


class KehdiExtractor(PdfExtractor):
    """Extrator para o Pedido de Compra da Irmãos Kehdi.

    Neste layout a descrição do produto é quebrada em duas linhas pelo PDF,
    com a linha de dados (código, quantidade, valores) intercalada entre elas:
        BARBECUE ELEFANTE
        39267 CX 2,00 143,92 0,00 0,00 0,00 0,00 6,46 42,44 287,84
        SQUEEZE 6X190 GR(4)
    """

    _RE_PRODUTO = re.compile(
        r'^(\d+)\s+([A-Z]{2,3})\s+'         # 1. Código  2. Unidade (CX/UN)
        r'([\d\.,]+)\s+([\d\.,]+)\s+'       # 3. Qtde    4. Valor Unitário
        r'([\d\.,]+)\s+([\d\.,]+)\s+'       # 5. %Desc   6. %Bon
        r'([\d\.,]+)\s+([\d\.,]+)\s+'       # 7. Vlr Bon 8. Vlr IPI
        r'([\d\.,]+)\s+([\d\.,]+)\s+'       # 9. Vlr ST  10. Custo
        r'([\d\.,]+)$'                       # 11. Total
    )

    _MARCADORES_RODAPE = (
        'PEDIDO DE COMPRA', 'EMISS', 'FORNECEDOR', 'CIDADE', 'TIPO VENDA',
        'DADOS DO PEDIDO', 'PROPOSTA', 'COMPRADOR', 'COD.', 'ROD BR', 'FONE',
        'FAX', 'CEP', 'BASE AL', 'TOTAL PEDIDO', 'OBSERVA', 'FORMA DE',
        'PRAZO DE', 'TERMO DE', 'CASO AS', 'RESPONSABILIZ', 'DESCARGA DA',
        'OBS.', 'ENVIO DO', 'OBRIGAT', '@', 'REDE BIZ SERVICOS',
    )

    def _extrair_cabecalho(self, texto):
        info = {
            'Número do Pedido': '',
            'Data Emissão': '',
            'Fornecedor': '',
            'Comprador': '',
            'Total Pedido': '',
        }

        m = re.search(r'N.mero:?\s*(\d+)', texto)
        if m:
            info['Número do Pedido'] = m.group(1)

        m = re.search(r'Emiss.o:\s*([\d\/]+)', texto)
        if m:
            info['Data Emissão'] = m.group(1)

        m = re.search(r'FORNECEDOR\s+(.+)', texto)
        if m:
            info['Fornecedor'] = m.group(1).strip()

        m = re.search(r'COMPRADOR\s+(.+)', texto)
        if m:
            info['Comprador'] = m.group(1).strip()

        m = re.search(r'(?:FOB|CIF)\s+\S+\s+([\d\.,]+)\s*$', texto, re.MULTILINE)
        if m:
            info['Total Pedido'] = m.group(1)

        return info

    def extract(self, file_path):
        produtos = []

        try:
            with pdfplumber.open(file_path) as pdf:
                texto_completo = '\n'.join(page.extract_text() or '' for page in pdf.pages)

            cabecalho = self._extrair_cabecalho(texto_completo)

            linhas = texto_completo.split('\n')
            in_produtos = False
            buffer_desc = []

            i = 0
            while i < len(linhas):
                linha = linhas[i].strip()

                if 'DADOS DO PEDIDO' in linha:
                    in_produtos = True
                    buffer_desc = []
                    i += 1
                    continue

                if linha.startswith('Cod.') and 'Qtde' in linha:
                    in_produtos = True
                    buffer_desc = []
                    i += 1
                    continue

                if any(marc in linha.upper() for marc in ('BASE AL', 'TOTAL PEDIDO')):
                    in_produtos = False
                    buffer_desc = []
                    i += 1
                    continue

                if not in_produtos or not linha:
                    i += 1
                    continue

                m = self._RE_PRODUTO.match(linha)
                if m:
                    (cod, un, qtde, unit, pdesc, pbon, vbon, vipi, vst,
                     custo, total) = m.groups()

                    descricao = ' '.join(buffer_desc).strip()
                    buffer_desc = []

                    # A descrição pode continuar na linha seguinte
                    if i + 1 < len(linhas):
                        prox = linhas[i + 1].strip()
                        if (prox and not self._RE_PRODUTO.match(prox)
                                and not any(marc in prox.upper() for marc in self._MARCADORES_RODAPE)):
                            descricao = f'{descricao} {prox}'.strip()
                            i += 1

                    produtos.append({
                        'Número do Pedido': cabecalho['Número do Pedido'],
                        'Data Emissão': cabecalho['Data Emissão'],
                        'Fornecedor': cabecalho['Fornecedor'],
                        'Comprador': cabecalho['Comprador'],
                        'Código': cod,
                        'Descrição': descricao,
                        'UN': un,
                        'Quantidade': qtde,
                        'Valor Unitário': unit,
                        '% Desc': pdesc,
                        '% Bonificação': pbon,
                        'Valor Bonificação': vbon,
                        'Valor IPI': vipi,
                        'Valor ST': vst,
                        'Custo': custo,
                        'Valor Total': total,
                        'Total Pedido': cabecalho['Total Pedido'],
                    })
                else:
                    buffer_desc.append(linha)

                i += 1
        except Exception as e:
            print(f"Erro no KehdiExtractor: {e}")
            return []

        if not produtos:
            return []

        df = pd.DataFrame(produtos)

        def conv_num(val):
            if isinstance(val, str) and val:
                try:
                    return float(val.replace('.', '').replace(',', '.'))
                except ValueError:
                    return val
            return val

        cols_valor = [
            'Quantidade', 'Valor Unitário', '% Desc', '% Bonificação',
            'Valor Bonificação', 'Valor IPI', 'Valor ST', 'Custo',
            'Valor Total', 'Total Pedido',
        ]
        for col in cols_valor:
            if col in df.columns:
                df[col] = df[col].apply(conv_num)

        if 'Código' in df.columns:
            df['Código'] = pd.to_numeric(df['Código'], errors='coerce').fillna(0).astype('int64')

        return [df]


class AntonioDePaduaExtractor(PdfExtractor):
    """Extrator para o formato de Pedido de Compra Antonio de Pádua (sistema Apollo)"""

    _RE_PRODUTO = re.compile(
        r'^(\d{8,14})\s+'                  # 1. EAN
        r'(.+?)\s+'                         # 2. Descrição
        r'([A-Z]{2})\s+'                    # 3. Unidade (UN, FD, CX, etc)
        r'([\d\.,\-]+)\s+'                  # 4. Quantidade
        r'([\d\.,\-]+)\s+'                  # 5. Fator/Embalagem
        r'([\d\.,\-]+)\s+'                  # 6. Preço Unitário
        r'([\d\.,\-]+)\s+'                  # 7. Valor Embalagem
        r'([\d\.,\-]+)$'                    # 8. Valor Total
    )

    def extract(self, file_path):
        produtos = []
        info_cabecalho = {
            'Nº Pedido': '',
            'Data Emissão': '',
            'Fornecedor': '',
            'Cliente': '',
            'CNPJ Cliente': '',
            'Fantasia': '',
            'Inscrição Estadual': '',
            'Vencimento': ''
        }
        
        try:
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    # We first extract text lines with 1-decimal rounding of top coordinate to handle promotion overlap
                    lines = self._extract_lines_round1(page)
                    
                    # Extract header info
                    for line in lines:
                        if 'Pedido:' in line and 'Data:' in line:
                            m_ped = re.search(r'Pedido:\s*(\d+)', line)
                            if m_ped:
                                info_cabecalho['Nº Pedido'] = m_ped.group(1).strip()
                            m_data = re.search(r'Data:\s*([\d\/]+)', line)
                            if m_data:
                                info_cabecalho['Data Emissão'] = m_data.group(1).strip()
                                
                        if 'Fornecedor:' in line and 'Comprador:' in line:
                            m_forn = re.search(r'Fornecedor:\s*(.+?)\s+Comprador:', line)
                            if m_forn:
                                info_cabecalho['Fornecedor'] = m_forn.group(1).strip()
                                
                        if 'Razão:' in line or 'Razo:' in line:
                            m_raz = re.search(r'(?:Razão|Razo):\s*(.+?)\s+Cnpj:', line)
                            if m_raz:
                                info_cabecalho['Cliente'] = m_raz.group(1).strip()
                            m_cnpj = re.search(r'Cnpj:\s*([\d\.\/\-]+)', line)
                            if m_cnpj:
                                info_cabecalho['CNPJ Cliente'] = m_cnpj.group(1).strip()
                                
                        if 'Fantasia:' in line and 'Insc:' in line:
                            m_fant = re.search(r'Fantasia:\s*(.+?)\s+Insc:', line)
                            if m_fant:
                                info_cabecalho['Fantasia'] = m_fant.group(1).strip()
                            m_insc = re.search(r'Insc:\s*(\d+)', line)
                            if m_insc:
                                info_cabecalho['Inscrição Estadual'] = m_insc.group(1).strip()
                                
                        if 'Vencimento:' in line:
                            m_venc = re.search(r'Vencimento:\s*([\d\/]+)', line)
                            if m_venc:
                                info_cabecalho['Vencimento'] = m_venc.group(1).strip()

                    # Parse product lines
                    for line in lines:
                        if re.match(r'^\d{8,14}\s+', line):
                            match = self._RE_PRODUTO.match(line)
                            if match:
                                item = {
                                    'EAN': match.group(1),
                                    'Descrição': match.group(2),
                                    'Unidade': match.group(3),
                                    'Quant Pedida': match.group(4),
                                    'Fator': match.group(5),
                                    'Preço Compra': match.group(6),
                                    'Valor Embalagem': match.group(7),
                                    'Valor Total': match.group(8)
                                }
                                for k, v in info_cabecalho.items():
                                    item[k] = v
                                produtos.append(item)
                                
            if produtos:
                df = pd.DataFrame(produtos)
                
                # Conversion function for floating values
                def conv_num(val):
                    if isinstance(val, str):
                        val_clean = val.replace('.', '').replace(',', '.')
                        try:
                            return float(val_clean)
                        except ValueError:
                            return 0.0
                    return val
                
                cols_float = ['Quant Pedida', 'Fator', 'Preço Compra', 'Valor Embalagem', 'Valor Total']
                for c in cols_float:
                    if c in df.columns:
                        df[c] = df[c].apply(conv_num)
                        
                if 'EAN' in df.columns:
                    df['EAN'] = pd.to_numeric(df['EAN'], errors='coerce').fillna(0).astype('int64')
                    
                return [df]
            else:
                return []
                
        except Exception as e:
            print(f"Error in AntonioDePaduaExtractor: {e}")
            return []

    def _extract_lines_round1(self, page):
        chars = page.chars
        if not chars:
            return []
        
        # Group characters by round(top, 1)
        lines_dict = {}
        for c in chars:
            if not c['text'].strip() and c['text'] != ' ':
                continue
            top_rounded = round(c['top'], 1)
            if top_rounded not in lines_dict:
                lines_dict[top_rounded] = []
            lines_dict[top_rounded].append(c)
            
        text_lines = []
        for top in sorted(lines_dict.keys()):
            line_chars = lines_dict[top]
            sorted_line = sorted(line_chars, key=lambda c: c['x0'])
            
            line_str = ""
            last_x1 = None
            for c in sorted_line:
                if last_x1 is not None and c['x0'] - last_x1 > 3.0:
                    if not line_str.endswith(' ') and c['text'] != ' ':
                        line_str += ' '
                line_str += c['text']
                last_x1 = c['x1']
            
            text_lines.append(line_str.strip())

        return text_lines


class PoliequipesExtractor(PdfExtractor):
    """Extrator para o formato Pedido Poliequipes (Espelho do Pedido - sistema PolibrasNet)"""

    _RE_ITEM = re.compile(
        r'^(\d+)\s+'                # 1. Item
        r'(\d+)\s+'                 # 2. Código
        r'(.+?)\s+'                 # 3. Produto (SKU)
        r'(\d{8,14})\s+'            # 4. EAN
        r'([A-Z]+)\s+'              # 5. Embalagem
        r'([\d\.,]+)\s+'            # 6. Qtd
        r'([\d\.,]+)\s+'            # 7. Preço
        r'([\d\.,]+)$'              # 8. Valor
    )

    @staticmethod
    def _flex(label):
        """Regex tolerante a letras duplicadas (os rótulos em negrito do PDF saem com cada caractere repetido)"""
        return ''.join(f'{re.escape(ch)}{{1,2}}' for ch in label)

    def _extrair_cabecalho(self, text, info):
        padroes = {
            'Cliente': self._flex('Cliente') + r'[.:]+\s*(.+?)\s+' + self._flex('No.Interno'),
            'Nº Interno': self._flex('No.Interno') + r'\s*(\d+)',
            'Nº Pedido': self._flex('No.Pedido') + r'[.:]+\s*(\d+)',
            'CNPJ': self._flex('CNPJ') + r'[.:]+\s*([\d\./\-]+)',
            'Cidade': self._flex('Cidade') + r'[.:]+\s*(.+?)\s+' + self._flex('CEP'),
            'UF': self._flex('UF') + r'[.:]+\s*([A-Z]{2})',
            'Emissão': self._flex('Emissao') + r'[.:]+\s*([\d/\-]+)',
            'Vendedor': self._flex('Venddor') + r'[.:]+\s*(.+)',
        }
        for campo, padrao in padroes.items():
            try:
                m = re.search(padrao, text)
                if m:
                    info[campo] = m.group(1).strip()
            except Exception:
                pass

    def extract(self, file_path):
        produtos = []
        info_cabecalho = {
            'Cliente': '', 'Nº Interno': '', 'Nº Pedido': '',
            'CNPJ': '', 'Cidade': '', 'UF': '', 'Emissão': '', 'Vendedor': ''
        }

        try:
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    text = page.extract_text() or ""
                    self._extrair_cabecalho(text, info_cabecalho)

                    for line in text.split("\n"):
                        linha = line.strip()
                        if not linha:
                            continue

                        match = self._RE_ITEM.match(linha)
                        if match:
                            item = {
                                'ITEM': match.group(1),
                                'CODIGO': match.group(2),
                                'PRODUTO (SKU)': match.group(3),
                                'EAN': match.group(4),
                                'EMB': match.group(5),
                                'QTD': match.group(6),
                                'PRECO': match.group(7),
                                'VALOR': match.group(8),
                            }
                            for k, v in info_cabecalho.items():
                                item[k] = v
                            produtos.append(item)

            if not produtos:
                return []

            df = pd.DataFrame(produtos)

            # Conversion function for floating values
            def conv_num(val):
                if isinstance(val, str):
                    val_clean = val.replace('.', '').replace(',', '.')
                    try:
                        return float(val_clean)
                    except ValueError:
                        return 0.0
                return val

            for c in ['QTD', 'PRECO', 'VALOR']:
                if c in df.columns:
                    df[c] = df[c].apply(conv_num)

            if 'EAN' in df.columns:
                df['EAN'] = pd.to_numeric(df['EAN'], errors='coerce').fillna(0).astype('int64')

            for c in ['ITEM', 'CODIGO']:
                if c in df.columns:
                    df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0).astype('int64')

            return [df]

        except Exception as e:
            print(f"Error in PoliequipesExtractor: {e}")
            return []


class CooprataExtractor(PdfExtractor):
    """Extrator para o formato Pedido de Compras - REAL (Cooprata / REDE BIZ)"""

    _RE_ITEM = re.compile(
        r'^(\d{4})\s+'               # 1. Item
        r'(\d+)\s+'                  # 2. Produto (código interno)
        r'(\d{8,14})\s+'             # 3. Cod Barras (EAN)
        r'(.+?)\s+'                  # 4. Descrição
        r'([A-Z]{2,3})\s+'           # 5. UM
        r'([\d\.,]+)\s+'             # 6. Quantidade
        r'([\d\.,]+)\s+'             # 7. Valor Unitário
        r'([\d\.,]+)\s+'             # 8. Valor Total
        r'(\d{2}/\d{2}/\d{4})$'      # 9. Dt. Entrega
    )

    def _extrair_cabecalho(self, text, info):
        padroes = {
            'Nº Pedido': r'REAL\s+(\S+\s*/\s*\d+)',
            'Cliente': r'Empresa:(.+?)\s+Raz',
            'Fornecedor': r'Social:(.+?)\s+Codigo:',
            'CNPJ Fornecedor': r'CEP:\d[\d\.\-]*\s+CNPJ/CPF:\s*([\d\./\-]+)',
            'CNPJ Cliente': r'\n\s*CNPJ/CPF:\s*([\d\./\-]+)\s+IE:',
            'Cidade': r'Cidade:\s*(\S+)',
            'UF': r'\bUF:(\w+)',
            'Data Emissão': r'(\d{2}/\d{2}/\d{4})\s+Total com Impostos',
            'Total Mercadorias': r'Total das Mercadorias\s*:\s*([\d\.,]+)',
            'Total Impostos': r'Total com Impostos\s*:\s*([\d\.,]+)',
        }
        for campo, padrao in padroes.items():
            try:
                m = re.search(padrao, text)
                if m:
                    info[campo] = m.group(1).strip()
            except Exception:
                pass

    def extract(self, file_path):
        produtos = []
        info_cabecalho = {
            'Nº Pedido': '', 'Cliente': '', 'Fornecedor': '',
            'CNPJ Fornecedor': '', 'CNPJ Cliente': '', 'Cidade': '', 'UF': '',
            'Data Emissão': '', 'Total Mercadorias': '', 'Total Impostos': ''
        }

        try:
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    text = page.extract_text() or ""
                    self._extrair_cabecalho(text, info_cabecalho)

                    for line in text.split("\n"):
                        linha = line.strip()
                        if not linha:
                            continue

                        match = self._RE_ITEM.match(linha)
                        if match:
                            item = {
                                'ITEM': match.group(1),
                                'CODIGO': match.group(2),
                                'EAN': match.group(3),
                                'DESCRICAO': match.group(4),
                                'UM': match.group(5),
                                'QUANTIDADE': match.group(6),
                                'VALOR UNITARIO': match.group(7),
                                'VALOR TOTAL': match.group(8),
                                'DT ENTREGA': match.group(9),
                            }
                            for k, v in info_cabecalho.items():
                                item[k] = v
                            produtos.append(item)

            if not produtos:
                return []

            df = pd.DataFrame(produtos)

            # Conversion function for floating values
            def conv_num(val):
                if isinstance(val, str):
                    val_clean = val.replace('.', '').replace(',', '.')
                    try:
                        return float(val_clean)
                    except ValueError:
                        return 0.0
                return val

            for c in ['QUANTIDADE', 'VALOR UNITARIO', 'VALOR TOTAL']:
                if c in df.columns:
                    df[c] = df[c].apply(conv_num)

            if 'EAN' in df.columns:
                df['EAN'] = pd.to_numeric(df['EAN'], errors='coerce').fillna(0).astype('int64')

            for c in ['ITEM', 'CODIGO']:
                if c in df.columns:
                    df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0).astype('int64')

            return [df]

        except Exception as e:
            print(f"Error in CooprataExtractor: {e}")
            return []

