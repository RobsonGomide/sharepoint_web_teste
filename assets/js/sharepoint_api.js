// 🔹 Configuração MSAL
const msalConfig = {
    auth: {
        clientId: "ec80a6ac-1cb3-4a5e-a3ad-3448587a3a97", // App ID
        authority: "https://login.microsoftonline.com/583be083-2b01-49ff-8ba1-0b92801f49f7", // Tenant ID
        redirectUri: window.location.origin
    }
};

const msalInstance = new msal.PublicClientApplication(msalConfig);

const request = {
    scopes: ["https://gomidesistemacombr.sharepoint.com/.default"]
};

let accessToken = null;
const siteUrl = "https://gomidesistemacombr.sharepoint.com/sites/DesenvolvimentoGDM";
const lista = "sistema_web_teste";

// 🔹 Login e pegar token
async function login() {
    try {
    const loginResponse = await msalInstance.loginPopup(request);
    console.log("Login:", loginResponse);

    msalInstance.setActiveAccount(loginResponse.account);

    const tokenResponse = await msalInstance.acquireTokenSilent({
        ...request,
        account: loginResponse.account
    });

    accessToken = tokenResponse.accessToken;
    document.getElementById("saida").textContent = "Token obtido com sucesso!";
    } catch (err) {
        console.error("Erro ao logar: ", err);
    }
}

// 🔹 Ler itens
async function lerItens() {
    const url = `${siteUrl}/_api/web/lists/getbytitle('${lista}')/items`;
    const res = await fetch(url, {
    headers: { "Authorization": `Bearer ${accessToken}`, "Accept": "application/json;odata=nometadata" }
    });
    const data = await res.json();
    document.getElementById("saida").textContent = JSON.stringify(data.value, null, 2);
}

// 🔹 Criar item
async function criarItem() {
    const url = `${siteUrl}/_api/web/lists/getbytitle('${lista}')/items`;
    const res = await fetch(url, {
    method: "POST",
    headers: {
        "Authorization": `Bearer ${accessToken}`,
        "Accept": "application/json;odata=nometadata",
        "Content-Type": "application/json;odata=nometadata"
    },
    body: JSON.stringify({
        Title: "Novo Projeto",
        Descricao: "Descrição do projeto",
        Status: "Ativo"
    })
    });
    const data = await res.json();
    document.getElementById("saida").textContent = "Item criado:\n" + JSON.stringify(data, null, 2);
}

// 🔹 Atualizar item
async function atualizarItem(id) {
    const url = `${siteUrl}/_api/web/lists/getbytitle('${lista}')/items(${id})`;
    const res = await fetch(url, {
    method: "PATCH",
    headers: {
        "Authorization": `Bearer ${accessToken}`,
        "Accept": "application/json;odata=nometadata",
        "Content-Type": "application/json;odata=nometadata",
        "IF-MATCH": "*"
    },
    body: JSON.stringify({
        Descricao: "Descrição em análise",
        Status: "Em andamento"
    })
    });
    document.getElementById("saida").textContent = "Item atualizado (ID=" + id + ")";
}

// 🔹 Deletar item
async function deletarItem(id) {
    const url = `${siteUrl}/_api/web/lists/getbytitle('${lista}')/items(${id})`;
    await fetch(url, {
    method: "DELETE",
    headers: {
        "Authorization": `Bearer ${accessToken}`,
        "IF-MATCH": "*"
    }
    });
    document.getElementById("saida").textContent = "Item deletado (ID=" + id + ")";
}