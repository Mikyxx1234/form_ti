import express from "express";
import path from "path";
import { createServer as createViteServer } from "vite";

async function startServer() {
  const app = express();
  const PORT = 3000;

  // Crucial: Use express JSON and URLencoded middleware to parse payloads
  app.use(express.json());
  app.use(express.urlencoded({ extended: true }));

  // API Route: Proxy request to Google Apps Script to completely bypass browser CORS/sandbox limitations!
  app.post("/api/proxy-tickets", async (req, res) => {
    const { appsScriptUrl, ticket } = req.body;

    if (!appsScriptUrl) {
      return res.status(400).json({
        status: "error",
        message: "O URL do Google Apps Script (Webhook) é obrigatório no corpo da requisição."
      });
    }

    if (!ticket) {
      return res.status(400).json({
        status: "error",
        message: "Os dados do chamado (ticket) são obrigatórios."
      });
    }

    try {
      console.log(`[Proxy] Encaminhando chamado para o Google Apps Script: ${appsScriptUrl}`);
      
      // Execute post to Google Apps Script via Node server fetch (redirects are followed automatically by fetch in Node v18+)
      const response = await fetch(appsScriptUrl, {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify(ticket)
      });

      const responseText = await response.text();
      console.log(`[Proxy] Resposta recebida do Apps Script:`, responseText.substring(0, 500) + (responseText.length > 500 ? "..." : ""));

      let responseJson;
      const isHtml = responseText.trim().startsWith("<!DOCTYPE html>") || responseText.includes("<html") || responseText.includes("Page Not Found") || responseText.includes("Sorry, unable to open the file");

      if (isHtml) {
        return res.status(400).json({
          status: "error",
          message: "A URL do Apps Script retornou uma página de erro do Google (Page Not Found ou Arquivo não encontrado). Isso ocorre por dois motivos comuns: 1) O ID da Planilha configurado em 'Configurar' é inválido ou sem acesso de edição; ou 2) Você está rodando a versão antiga do Apps Script com o bug do '.setHeaders()'. Como corrigimos esse bug no nosso código gerador, vá na aba 'Guia de Integração' no topo, copie o código atualizado, cole no seu Google Sheets e crie uma NOVA Implantação (New Deployment)!"
        });
      }

      try {
        responseJson = JSON.parse(responseText);
      } catch (e) {
        responseJson = { status: "success_raw", message: responseText };
      }

      return res.status(response.status || 200).json(responseJson);

    } catch (error: any) {
      console.error("[Proxy] Erro ao fazer requisição para o Apps Script:", error);
      return res.status(500).json({
        status: "error",
        message: error.message || "Erro interno ao se comunicar com o Google Apps Script."
      });
    }
  });

  // Healthcheck endpoint
  app.get("/api/health", (req, res) => {
    res.json({ status: "ok" });
  });

  // Vite development middleware versus production assets serving
  if (process.env.NODE_ENV !== "production") {
    console.log("Iniciando Vite em modo de desenvolvimento...");
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    console.log("Servindo arquivos estáticos em modo de produção...");
    const distPath = path.join(process.cwd(), "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on port ${PORT}`);
  });
}

startServer().catch((err) => {
  console.error("Critical error starting backend server:", err);
});
