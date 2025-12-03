
import tkinter as tk
from tkinter import messagebox, simpledialog
from openpyxl import Workbook, load_workbook
from datetime import datetime
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def ask_binary(title, prompt):
    """Pergunta repetidamente até receber 0 ou 1; trata Cancel."""
    while True:
        resposta = simpledialog.askinteger(title, prompt + "\nSe sim digite 1 caso não digite 0.", minvalue=0, maxvalue=1)
        if resposta is None:
            if messagebox.askyesno("Confirmar", "Deseja cancelar o monitoramento e voltar ao menu?"):
                return 0
            else:
                continue
        return resposta

def mostrar_orientacoes():
    orientacoes = (
        "Kinguio diário - Orientações básicas\n\n\n"
        "Este programa foi desenvolvido para ajudar os donos de peixes kinguio com os cuidados iniciais de seus peixes.\n\n"
        "1 - Tenha um aquário com pelo menos 80 litros para um peixe e 30 litros a cada peixe que for adicionado.\n\n"
        "2 - Mantenha a temperatura da água entre 18 e 20 graus Celsius. Pode ser prejudicial ao peixe temperatura maior que 26 graus.\n\n"
        "3 - Não pode dar muita comida ao peixe, pois causa problemas na bexiga natatória.\n\n"
        "4 - Não coloque plantas naturais no aquário, apenas se forem folhas grossas. O peixe pode acabar comendo as plantas.\n\n"
        "5 - Escolha uma ração que afunde na água, para evitar que ele engula ar.\n\n"
        "6 - PH da água deve estar alcalino, entre 6.8 e 7.4.\n\n"
        "7 - A reserva alcalina deve estar entre 3 à 4 dKH. A reserva alcalina mede a capacidade da água de resistir a variações de pH.\n\n"
        "8 - A dureza da água deve estar entre 5 à 15 dGH. A dureza da água mede a concentração de minerais como cálcio e magnésio.\n\n"
        "9 - Faça trocas parciais de água semanalmente para não ter problemas com amônia e nitritos.\n\n"
        "10 - Preferencialmente não ultilize pedras no aquário, os peixes podem se machucar ou acabar ingerindo elas.\n\n"
        "11 - Dê vegetais no máximo 2 à 3 vezes por semana. Como ervilha, espinafre, brócolis, batata e cenoura."
    )
    messagebox.showinfo("Kinguio diário - Orientações básicas", orientacoes)

def iniciar_monitoramento():
    respostas = {
        "Comportamento": [],
        "Aspectos fisiológicos": [],
        "Aspectos da água": []
    }

    messagebox.showinfo("Comportamento", "\nComo o peixe está agindo hoje ?\n\n Clique em Ok para continuar.")

    perguntas_comportamento = [
        "Está mais parado no fundo do aquário ?",
        "Ele está nadando de lado ? Nado de lado pode indicar problemas na bexiga natatória.",
        "Ele está nadando próximo da superfície ? Nadar próximo da superfície pode indicar falta de oxigênio na água."
    ]

    respostas_texto_comportamento = [
        "Ficou mais parado no fundo do aquário.",
        "Nadou de lado.",
        "Nadou próximo da superfície."
    ]

    for i, pergunta in enumerate(perguntas_comportamento):
        resposta = ask_binary("Comportamento", pergunta)
        if resposta == 1:
            respostas["Comportamento"].append(respostas_texto_comportamento[i])

    messagebox.showinfo("Aspectos fisiológicos", "\nAnálise o ambiente do aquário.\n\n Clique em Ok para continuar.")

    perguntas_fisiologicos = [
        "As fezes do peixe estão mais brancas ou transparentes ? Caso esteja, pode indicar problemas digestivos.",
        "A cor do peixe está desbotada ?",
        "As escamas do peixe estão eriçadas ?",
        "O peixe está com manchas, feridas ou pontos brancos no corpo ?"
    ]

    respostas_texto_fisiologicos = [
        "Fezes estavam brancas ou transparentes.",
        "Cor do peixe estava desbotada.",
        "Escamas do peixe estavam eriçadas.",
        "Peixe estava com manchas, feridas ou pontos brancos no corpo."
    ]

    for i, pergunta in enumerate(perguntas_fisiologicos):
        resposta = ask_binary("Aspectos fisiológicos", pergunta)
        if resposta == 1:
            respostas["Aspectos fisiológicos"].append(respostas_texto_fisiologicos[i])

    messagebox.showinfo("Aspectos da água", "\nAnálise do aspecto da água.\n\n Clique em Ok para continuar.")
    
    perguntas_agua = [
        "A água do aquário está turva ou com cheiro forte ?",
        "Há bolhas persistentes na superfície da água ?"
    ]

    respostas_texto_agua = [
        "Água do aquário estava turva ou com cheiro forte.",
        "Havia bolhas persistentes na superfície da água."
    ]

    for i, pergunta in enumerate(perguntas_agua):
        resposta = ask_binary("Aspectos da água", pergunta)
        if resposta == 1:
            respostas["Aspectos da água"].append(respostas_texto_agua[i])

    salvar_respostas(respostas)
    
    mostrar_resultados(respostas)

    opcao_final = simpledialog.askinteger("Finalizar", "Escolha uma opção:\n1 - Ver os últimos 30 dias de monitoramento\n2 - Voltar ao menu principal", minvalue=1, maxvalue=2)
    if opcao_final == 1:
        ver_ultimos_monitoramentos()

def salvar_respostas(respostas):
    arquivo_excel = os.path.join(BASE_DIR, "kinguio_diario.xlsx")
    if os.path.exists(arquivo_excel):
        workbook = load_workbook(arquivo_excel)
        sheet = workbook.active
    else:
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Data", "Comportamento", "Aspectos fisiológicos", "Aspectos da água"])

    data_atual = datetime.now().strftime("%d/%m/%Y")
    comportamento = "; ".join(respostas["Comportamento"])
    aspectos_fisiologicos = "; ".join(respostas["Aspectos fisiológicos"])
    aspectos_agua = "; ".join(respostas["Aspectos da água"])

    sheet.append([data_atual, comportamento, aspectos_fisiologicos, aspectos_agua])
    workbook.save(arquivo_excel)

def mostrar_resultados(respostas):
    resultado = (
        "Resultados do Monitoramento Diário:\n\n"
        f"Comportamento: {'; '.join(respostas['Comportamento']) or 'Nenhum problema detectado.'}\n\n"
        f"Aspectos fisiológicos: {'; '.join(respostas['Aspectos fisiológicos']) or 'Nenhum problema detectado.'}\n\n"
        f"Aspectos da água: {'; '.join(respostas['Aspectos da água']) or 'Nenhum problema detectado.'}"
    )
    messagebox.showinfo("Resultados do Monitoramento Diário", resultado)

def ver_ultimos_monitoramentos():
    arquivo_excel = os.path.join(BASE_DIR, "kinguio_diario.xlsx")
    if not os.path.exists(arquivo_excel):
        messagebox.showinfo("Ver Monitoramentos", "Nenhum monitoramento encontrado.")
        return

    workbook = load_workbook(arquivo_excel)
    sheet = workbook.active

    ultimos_dias = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        ultimos_dias.append(row)
    
    ultimos_dias = ultimos_dias[-30:]

    resultado = "Últimos 30 dias de monitoramento:\n\n"
    for dia in ultimos_dias:
        resultado += f"Data: {dia[0]}\nComportamento: {dia[1]}\nAspectos fisiológicos: {dia[2]}\nAspectos da água: {dia[3]}\n\n"

    messagebox.showinfo("Últimos 30 dias de monitoramento", resultado)

def criar_anotacao():
    anotacao = simpledialog.askstring("Inserir Anotação", "Digite sua anotação sobre seu peixe kinguio:")
    if anotacao:
        data_atual = datetime.now().strftime("%d_%m_%Y")
        nome_arquivo = os.path.join(BASE_DIR, f"anotacao_{data_atual}.txt")
        with open(nome_arquivo, "a", encoding="utf-8") as arquivo:
            arquivo.write(f"{datetime.now().strftime('%d/%m/%Y %H:%M:%S')} - {anotacao}\n")
        messagebox.showinfo("Anotação Salva", f"Sua anotação foi salva em {nome_arquivo}.")
def ver_anotacoes():
    arquivos = [f for f in os.listdir(BASE_DIR) if f.startswith("anotacao_") and f.endswith(".txt")]
    if not arquivos:
        messagebox.showinfo("Ver Anotações", "Nenhuma anotação encontrada.")
        return

    todas_anotacoes = ""
    for arquivo_nome in arquivos:
        caminho = os.path.join(BASE_DIR, arquivo_nome)
        with open(caminho, "r", encoding="utf-8") as arquivo:
            todas_anotacoes += f"Anotações do arquivo {arquivo_nome}:\n"
            todas_anotacoes += arquivo.read() + "\n"

    messagebox.showinfo("Anotações Anteriores", todas_anotacoes)

def abrir_menu_anotacoes():
    opcao = simpledialog.askinteger("Anotações", "Escolha uma opção:\n1 - Inserir anotação\n2 - Ver anotações anteriores")
    if opcao == 1:
        criar_anotacao()
    elif opcao == 2:
        ver_anotacoes()
    else:
        messagebox.showinfo("Anotações", "Opção inválida.")

def criar_interface():
    root = tk.Tk()
    root.title("Kinguio diário")

    btn_orientacoes = tk.Button(root, text="1 - Orientações básicas", command=mostrar_orientacoes)
    btn_orientacoes.pack(pady=10)

    btn_monitoramento = tk.Button(root, text="2 - Monitoramento diário", command=iniciar_monitoramento)
    btn_monitoramento.pack(pady=10)

    btn_anotacoes = tk.Button(root, text="3 - Anotações", command=abrir_menu_anotacoes)
    btn_anotacoes.pack(pady=10)

    btn_sair = tk.Button(root, text="4 - Sair", command=root.quit)
    btn_sair.pack(pady=10)

    root.mainloop()

if __name__ == "__main__":
    criar_interface()                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                