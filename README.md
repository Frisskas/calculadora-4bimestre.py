# Calculadora em Python com CustomTkinter

Desenvolvido por um grupo de estudantes do ensino médio para um trabalho escolar durante o curso de **Desenvolvimento de Sistemas** integrado ao ensino médio integral.

Uma calculadora moderna, estilizada e completa desenvolvida em Python, utilizando a biblioteca **CustomTkinter** para criar uma interface gráfica elegante com suporte a múltiplos temas (modo escuro e claro), histórico persistente e recursos avançados.

---

## Funcionalidades

- **Interface Moderna:** Desenvolvida com CustomTkinter, oferecendo um design limpo e suporte a 10 temas de cores diferentes (Escuro, Claro, Azul, Vermelho, Amarelo, Verde, Roxo, Rosa, Laranja e Cinza).
- **Avaliação Segura de Expressões:** Utiliza a árvore de sintaxe abstrata do Python (`ast`) para calcular expressões matemáticas com total segurança, evitando o uso da função `eval()`.
- **Histórico Persistente:** Salva automaticamente o histórico de cálculos e o tema escolhido em um arquivo local (`based_calc_dados.json`).
- **Notas no Histórico:** Permite adicionar anotações personalizadas em cada item salvo no histórico (ex: *"R$ 450 - luz"*).
- **Exportação de Dados:** Capacidade de exportar o histórico de cálculos para arquivos **PDF** (`fpdf2`) e planilhas **Excel** (`openpyxl`).
- **Fixar na Tela:** Botão para manter a janela da calculadora sempre no topo (`always on top`).
- **Suporte a Teclado:** Atalhos completos para operações, cópia (`Ctrl+C`), colar (`Ctrl+V`), enter para calcular e ESC para limpar.

---

## Tecnologias Utilizadas

- **Linguagem:** [Python](https://www.python.org/) (versão 3.x)
- **Interface Gráfica (GUI):** [CustomTkinter](https://github.com/TomSchimansky/CustomTkinter)
- **Segurança de Código:** Módulo nativo `ast` (Abstract Syntax Tree) e `operator`
- **Manipulação e Armazenamento:** Módulos `json`, `os`, `datetime` e `re` (Expressões Regulares)
- **Exportadores Opcionais:** `fpdf2` (para PDF) e `openpyxl` (para Excel)

---

## Nosso Diferencial

- **Histórico Inteligente:** Salva os cálculos mesmo após fechar o programa e permite adicionar notas explicativas em cada registro.
- **Exportação Profissional:** Facilidade para gerar relatórios do histórico em PDF ou planilhas do Excel para trabalhos ou estudos.
- **Personalização Visual:** Variedade de temas e cores ajustáveis para agradar a preferência visual de qualquer usuário.
- **Evolução Contínua:** Projeto escolar em constante atualização com novas ferramentas e melhorias.

---

## Como Executar o Projeto

Siga os passos abaixo para rodar a calculadora no seu computador:

### 1. Pré-requisitos
Certifique-se de ter o [Python](https://www.python.org/downloads/) instalado no seu computador. *(Dica: Durante a instalação no Windows, marque a caixinha "Add Python to PATH").*

### 2. Clonar ou baixar o repositório
Baixe os arquivos do projeto e salve-os em uma pasta dedicada no seu computador. O código principal deve se chamar algo como `calculadora.py`.

### 3. Instalar as Dependências
Abra o **Prompt de Comando** (no Windows) ou o **Terminal** (no Mac/Linux), navegue até a pasta do projeto e execute os comandos abaixo para instalar a interface gráfica e as bibliotecas de exportação opcionais:

```bash
pip install customtkinter
pip install fpdf2
pip install openpyxl
4. Executar a Calculadora
Com tudo instalado, rode o script através do terminal:

Bash
python calculadora.py
(Se no seu ambiente o comando padrão for o Python 3, utilize python3 calculadora.py)

📄 Licença
Este projeto foi desenvolvido com fins educacionais para o curso técnico de Desenvolvimento de Sistemas. Sinta-se à vontade para utilizar, estudar e contribuir!


---

Basta copiar esse conteúdo e colá-lo diretamente dentro do arquivo `README.md` na página principal
