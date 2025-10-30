# API PPT

API em Node.js que recebe um arquivo Excel em formato base64, extrai os dados da aba `ppt` e retorna o conteúdo em JSON.

## Requisitos

- Node.js 18+ (recomendado)

## Instalação

```bash
npm install
```

## Execução

```bash
npm start
```

O servidor sobe na porta `3000` por padrão. Ajuste a porta definindo a variável de ambiente `PORT`.

## Uso

Endpoint principal:

- `POST /extract-ppt`

Body esperado (JSON):

```json
{
  "arquivoBase64": "BASE64_DO_ARQUIVO_EXCEL"
}
```

Resposta (exemplo):

```json
{
  "aba": "ppt",
  "dados": [
    {
      "Coluna1": "Valor 1",
      "Coluna2": "Valor 2"
    }
  ]
}
```

Caso a planilha não contenha uma aba denominada `ppt`, o endpoint retorna `404`.
