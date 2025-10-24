import tkinter as tk
from tkinter import filedialog

def escolher_pdf():
    """Abre uma janela para selecionar um arquivo PDF e retorna o caminho completo."""
    # Cria a janela principal do Tkinter
    root = tk.Tk()
    root.title("Selecionar PDF")
    root.geometry("0x0+0+0")  # Minimiza a janela principal
    root.attributes("-topmost", True)  # Garante que o filedialog fique na frente
    root.withdraw()  # Esconde a janela principal

    try:
        arquivo_pdf = filedialog.askopenfilename(
            title="Selecione o PDF",
            filetypes=[("Arquivos PDF", "*.pdf")],
        )
        if arquivo_pdf:
            print(f"Arquivo Selecionado: {arquivo_pdf}")
            return arquivo_pdf
        else:
            print("Nenhum arquivo selecionado")
            return None
    finally:
        root.destroy()  # Garante que a janela principal seja fechada mesmo se der erro

# Para teste direto
if __name__ == "__main__":
    caminho = escolher_pdf()
    if caminho:
        print("PDF retornado com sucesso!")
    else:
        print("Nenhum PDF selecionado.")