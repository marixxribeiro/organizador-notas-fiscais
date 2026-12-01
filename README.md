![Organizador de Notas Fiscais](github-capa-organizador-nf@2x.png)

# 🧾 Organizador de Notas Fiscais

Programa em Python que transforma uma pasta bagunçada de notas fiscais eletrônicas (NF-e) em arquivos **organizados por fornecedor**, com **nomes padronizados** e um **relatório em Excel** pronto para a contabilidade.

## 💡 Por que eu fiz

Antes de migrar para a tecnologia, trabalhei 4 anos como assistente contábil. Organizar notas fiscais era uma tarefa manual, repetitiva e fácil de errar: arquivos com nomes como `download.xml` ou `nota final (2).xml`, que só dava pra identificar abrindo um por um.

Este projeto automatiza esse processo: o programa **lê o conteúdo de cada nota** (e não confia no nome do arquivo) e organiza tudo em segundos.

## 🔄 Antes e depois

**Antes:**
```
notas/
├── download.xml
├── NF digitalizada (1).xml
├── nota fiscal novembro.xml   ← na verdade é de outubro!
├── nota_cafe.xml              ← na verdade é de uma loja de informática!
└── ...
```

**Depois:**
```
notas_organizadas/
├── relatorio.xlsx
├── Café Serra Verde Comércio ME/
│   ├── 2026-10-08_Café Serra Verde Comércio ME_NF1008.xml
│   └── 2026-11-10_Café Serra Verde Comércio ME_NF1043.xml
├── Gráfica Pão de Queijo Ltda/
│   ├── 2026-10-29_Gráfica Pão de Queijo Ltda_NF1032.xml
│   └── 2026-11-27_Gráfica Pão de Queijo Ltda_NF1067.xml
└── ...
```

## ✨ Funcionalidades

- Lê os dados de cada NF-e em XML: emitente, número, data de emissão e valor
- Renomeia os arquivos no padrão `AAAA-MM-DD_Fornecedor_NFnúmero.xml`
- Organiza as notas em pastas por fornecedor
- **Não altera os arquivos originais**: trabalha com cópias
- Gera um relatório em Excel ordenado por data, com valores em reais e linha de total (com fórmula)
- Detecta arquivos corrompidos, avisa e continua processando os demais

## 🚀 Como usar

1. Instale a dependência:
```
pip install -r requirements.txt
```

2. Coloque os XMLs das notas na pasta `notas/` e rode:
```
python organizador.py
```

3. O resultado aparece na pasta `notas_organizadas/`.

> A pasta `notas/` já vem com 10 notas **fictícias** para teste, além de um arquivo corrompido de propósito, para demonstrar o tratamento de erros.

## 🛠️ Tecnologias

- **Python**
- `xml.etree.ElementTree`: leitura dos XMLs
- `pathlib` e `shutil`: manipulação de pastas e arquivos
- `openpyxl`: geração da planilha Excel

## 📚 O que aprendi

- Ler e navegar em arquivos XML com namespaces
- Usar loops, listas, condicionais e funções para organizar o código
- Tratar erros com `try`/`except` para o programa não parar com um arquivo inválido
- Gerar planilhas Excel formatadas com Python

## 🔮 Próximos passos

- [ ] Organizar também por ano e mês
- [ ] Ler notas em PDF (DANFE)
- [ ] Validar o CNPJ do emitente
- [ ] Criar uma interface visual

## 📊 Relatório gerado

![Relatório em Excel gerado pelo programa](relatorio.png)

---

Feito por **Mari Ribeiro** 🌸
[Portfólio](https://mariribeiro.com.br) · [LinkedIn](https://linkedin.com/in/mari-ribeiro) · [GitHub](https://github.com/marixxribeiro)
