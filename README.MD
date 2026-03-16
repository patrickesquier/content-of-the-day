# Gerador de Roteiros Escolares 2026

Interface web local para gerar documentos de roteiro escolar a partir do modelo `.docx`.

## Estrutura esperada

```
pasta/
├── app.py
├── modelo.docx          ← SEU MODELO (obrigatório)
├── requirements.txt
└── templates/
    └── index.html
```

## Como usar

### 1. Instalar dependências
```bash
pip install -r requirements.txt
```

### 2. Colocar o modelo
Coloque o arquivo `modelo.docx` na mesma pasta do `app.py`.

O modelo deve conter as seguintes tags de substituição:
- `[TURMA DO COLÉGIO]` → nome da turma
- `[DATA DO DIA]` → data no formato DD/MM/AAAA
- `[PROF_1]` até `[PROF_7]` → professor de cada aula
- `[DISC_1]` até `[DISC_7]` → disciplina de cada aula

### 3. Iniciar o servidor
```bash
python app.py
```

### 4. Acessar
Abra o navegador em: **http://localhost:5000**

## Funcionalidades

- **Visualizar preview** das aulas antes de gerar
- **Gerar documento individual** por turma/dia
- **Gerar ZIP com todas as turmas** de um dia (para impressão em lote)