
import time
import requests
import pandas as pd


ARQUIVO_ENTRADA = "livros.xlsx"
ARQUIVO_SAIDA   = "livros_com_sinopse.xlsx"

COLUNA_TITULO  = "Título"   # Coluna com o nome do livro
COLUNA_AUTOR   = "Autor"    # Coluna com o autor (deixe "" se não tiver)
COLUNA_ISBN    = "ISBN"     # Coluna com ISBN (deixe "" se não tiver — melhora muito a precisão)
COLUNA_SINOPSE = "Sinopse"  # Coluna que será criada/preenchida

# Chave da Google Books API (opcional, mas recomendada)
# Deixe "" para usar sem chave (limite menor)
GOOGLE_API_KEY = ""

PAUSA = 1.0

# GOOGLE BOOKS API

def buscar_google_books(titulo: str, autor: str = "", isbn: str = "") -> str:
    """Busca sinopse na Google Books API. Retorna string vazia se não encontrar."""

    # Monta a query — ISBN é o mais preciso
    if isbn and str(isbn).strip():
        query = f"isbn:{str(isbn).strip()}"
    else:
        query = f'intitle:"{titulo}"'
        if autor:
            query += f' inauthor:"{autor}"'

    params = {"q": query, "maxResults": 1, "langRestrict": "pt"}
    if GOOGLE_API_KEY:
        params["key"] = GOOGLE_API_KEY

    try:
        resp = requests.get(
            "https://www.googleapis.com/books/v1/volumes",
            params=params,
            timeout=10
        )
        resp.raise_for_status()
        data = resp.json()

        if data.get("totalItems", 0) == 0:
            # Tenta sem restrição de idioma
            params.pop("langRestrict", None)
            resp = requests.get(
                "https://www.googleapis.com/books/v1/volumes",
                params=params,
                timeout=10
            )
            data = resp.json()

        items = data.get("items", [])
        if not items:
            return ""

        info = items[0].get("volumeInfo", {})
        return info.get("description", "")

    except Exception as e:
        print(f"           ⚠️  Google Books erro: {e}")
        return ""


# OPEN LIBRARY API

def buscar_open_library(titulo: str, autor: str = "", isbn: str = "") -> str:
    """Busca sinopse na Open Library. Retorna string vazia se não encontrar."""

    try:
        # Busca por ISBN se disponível
        if isbn and str(isbn).strip():
            isbn_limpo = str(isbn).strip().replace("-", "").replace(" ", "")
            url = f"https://openlibrary.org/api/books?bibkeys=ISBN:{isbn_limpo}&format=json&jscmd=data"
            resp = requests.get(url, timeout=10)
            data = resp.json()
            livro = data.get(f"ISBN:{isbn_limpo}", {})
            if livro.get("excerpts"):
                return livro["excerpts"][0].get("text", "")

        # Busca por título e autor
        params = {"title": titulo, "limit": 1}
        if autor:
            params["author"] = autor

        resp = requests.get(
            "https://openlibrary.org/search.json",
            params=params,
            timeout=10
        )
        resp.raise_for_status()
        docs = resp.json().get("docs", [])

        if not docs:
            return ""

        # Busca detalhes da obra para pegar a descrição
        work_key = docs[0].get("key", "")
        if not work_key:
            return ""

        resp2 = requests.get(
            f"https://openlibrary.org{work_key}.json",
            timeout=10
        )
        work = resp2.json()
        desc = work.get("description", "")

        # A descrição pode vir como string ou como dict com chave "value"
        if isinstance(desc, dict):
            desc = desc.get("value", "")

        return desc or ""

    except Exception as e:
        print(f"           ⚠️  Open Library erro: {e}")
        return ""


# FUNÇÃO PRINCIPAL
def processar_planilha():
    print(f"📖 Lendo '{ARQUIVO_ENTRADA}'...")
    df = pd.read_excel(ARQUIVO_ENTRADA)

    # Valida coluna de título
    if COLUNA_TITULO not in df.columns:
        disponiveis = ", ".join(df.columns.tolist())
        raise ValueError(
            f"Coluna '{COLUNA_TITULO}' não encontrada.\n"
            f"Colunas disponíveis: {disponiveis}\n"
            f"Ajuste a variável COLUNA_TITULO no script."
        )

    # Cria coluna de sinopse se não existir
    if COLUNA_SINOPSE not in df.columns:
        df[COLUNA_SINOPSE] = ""

    total = len(df)
    encontradas = 0
    nao_encontradas = []

    print(f"📚 {total} livro(s) encontrado(s). Buscando sinopses...\n")

    for i, row in df.iterrows():
        titulo = str(row.get(COLUNA_TITULO, "")).strip()

        if not titulo or titulo.lower() == "nan":
            continue

        # Pula se já tiver sinopse
        sinopse_atual = str(row.get(COLUNA_SINOPSE, "")).strip()
        if sinopse_atual and sinopse_atual.lower() != "nan":
            print(f"  [{i+1}/{total}] ✅ '{titulo}' — já preenchida, pulando.")
            encontradas += 1
            continue

        # Extrai autor e ISBN (se as colunas existirem)
        autor = ""
        if COLUNA_AUTOR and COLUNA_AUTOR in df.columns:
            autor = str(row[COLUNA_AUTOR]) if pd.notna(row.get(COLUNA_AUTOR)) else ""
            autor = "" if autor.lower() == "nan" else autor

        isbn = ""
        if COLUNA_ISBN and COLUNA_ISBN in df.columns:
            isbn = str(row[COLUNA_ISBN]) if pd.notna(row.get(COLUNA_ISBN)) else ""
            isbn = "" if isbn.lower() == "nan" else isbn

        print(f"  [{i+1}/{total}] 🔍 Buscando: '{titulo}'" + (f" ({autor})" if autor else ""))

        # 1ª tentativa: Google Books
        sinopse = buscar_google_books(titulo, autor, isbn)
        fonte = "Google Books"

        # 2ª tentativa: Open Library (fallback)
        if not sinopse:
            sinopse = buscar_open_library(titulo, autor, isbn)
            fonte = "Open Library"

        if sinopse:
            df.at[i, COLUNA_SINOPSE] = sinopse
            encontradas += 1
            print(f"           ✅ Encontrada via {fonte}.")
        else:
            nao_encontradas.append(titulo)
            df.at[i, COLUNA_SINOPSE] = "[Sinopse não encontrada]"
            print(f"           ❌ Não encontrada em nenhuma fonte.")

        time.sleep(PAUSA)

    # Salva resultado
    df.to_excel(ARQUIVO_SAIDA, index=False)

    # Resumo final
    print(f"\n{'─'*50}")
    print(f"✅ Encontradas:     {encontradas}/{total}")
    print(f"❌ Não encontradas: {len(nao_encontradas)}/{total}")
    if nao_encontradas:
        print(f"\nLivros sem sinopse:")
        for livro in nao_encontradas:
            print(f"  • {livro}")
    print(f"\n🎉 Arquivo salvo em '{ARQUIVO_SAIDA}'")


if __name__ == "__main__":
    processar_planilha()