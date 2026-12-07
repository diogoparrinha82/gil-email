# Gil · conector de email

Conector MCP que liga o Gil (o agente da Central da Claudya) à caixa info@claudyamoreira.com, alojada na GoDaddy.

O que faz: listar pastas, listar, ler e procurar emails, e criar rascunhos na pasta Rascunhos.
O que nunca faz: enviar emails. Não existe nenhuma ferramenta de envio.

Segredos (escritos só no Render, nunca neste repositório):
- `EMAIL_PASSWORD`: palavra-passe do info@
- `MCP_TOKEN`: chave secreta que faz parte do endereço do conector

O endereço do conector é `https://<serviço>.onrender.com/<MCP_TOKEN>/mcp`.
Sem a chave, qualquer pedido dá 404.
