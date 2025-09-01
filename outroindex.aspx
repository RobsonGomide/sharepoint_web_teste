<%@ Page Language="C#" %>
<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8">
  <title>CRUD SharePoint - sistema_web_teste</title>
  <script src="https://alcdn.msauth.net/browser/2.32.2/js/msal-browser.min.js"></script>
</head>
<body>
  <h2>CRUD - SharePoint Lista: sistema_web_teste</h2>
  <button onclick="login()">Login</button>
  <button onclick="lerItens()">Ler Itens</button>
  <button onclick="criarItem()">Criar Item</button>
  <button onclick="atualizarItem(2)">Atualizar Item ID=2</button>
  <button onclick="deletarItem(2)">Deletar Item ID=2</button>

  <pre id="saida"></pre>

  <script src="./assets/js/sharepoint_api.js"></script>
</body>
</html>
