# Comandos cURL para API PPT

## Endpoint: GET / (Status)
Verifica se a API está funcionando:

```bash
curl -X GET http://localhost:3000/
```

## Endpoint: POST /extract-ppt
Extrai dados de um arquivo Excel em base64:

### Exemplo Básico
```bash
curl -X POST http://localhost:3000/extract-ppt \
  -H "Content-Type: application/json" \
  -d "{\"arquivoBase64\": \"SEU_ARQUIVO_BASE64_AQUI\"}"
```

### Exemplo Completo (Windows PowerShell)
```powershell
$body = @{
    arquivoBase64 = "SEU_ARQUIVO_BASE64_AQUI"
} | ConvertTo-Json

curl.exe -X POST http://localhost:3000/extract-ppt `
  -H "Content-Type: application/json" `
  -d $body
```

### Exemplo com arquivo local (converte para base64)
```bash
# Linux/Mac/Git Bash
curl -X POST http://localhost:3000/extract-ppt \
  -H "Content-Type: application/json" \
  -d "{\"arquivoBase64\": \"$(base64 -i arquivo.xlsx)\"}"
```

### Exemplo PowerShell (Windows) - Convertendo arquivo para base64
```powershell
$filePath = "C:\caminho\para\arquivo.xlsx"
$fileContent = [System.IO.File]::ReadAllBytes($filePath)
$base64 = [System.Convert]::ToBase64String($fileContent)

$body = @{
    arquivoBase64 = $base64
} | ConvertTo-Json

Invoke-RestMethod -Uri "http://localhost:3000/extract-ppt" `
  -Method POST `
  -ContentType "application/json" `
  -Body $body
```

### Exemplo com arquivo JSON
```bash
# Criar arquivo request.json
echo '{"arquivoBase64": "SEU_ARQUIVO_BASE64_AQUI"}' > request.json

# Fazer requisição
curl -X POST http://localhost:3000/extract-ppt \
  -H "Content-Type: application/json" \
  -d @request.json
```

## Notas
- Por padrão, a API roda na porta `3000`
- O campo `arquivoBase64` é obrigatório
- O arquivo Excel deve conter uma aba chamada "ppt" (case-insensitive)
- O limite de tamanho do body é de 25MB

