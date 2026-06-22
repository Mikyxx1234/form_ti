import React, { useState, useEffect } from "react";
import { 
  FileSpreadsheet, 
  User, 
  Building2, 
  Layers, 
  AlertTriangle, 
  Terminal, 
  CheckCircle2, 
  Settings, 
  ExternalLink, 
  Copy, 
  Plus, 
  Check, 
  Settings2, 
  HelpCircle, 
  Server, 
  ChevronRight, 
  Activity, 
  Clock,
  Briefcase,
  Database,
  Trash2,
  Lock,
  Wifi,
  Mail,
  ShieldAlert
} from "lucide-react";

// Types for Tickets
interface ITTicket {
  id: string;
  timestamp: string;
  solicitante: string;
  setor: string;
  categoria: string;
  urgencia: "Baixa" | "Média" | "Alta" | "Crítica";
  titulo: string;
  descricao: string;
  observacoes?: string;
  status: "Pendente" | "Em Atendimento" | "Resolvido";
}

// Default Google Spreadsheet details
const DEFAULT_SPREADSHEET_ID = "1FvpQRTpb5I3-Pwtmf7LK3Zmk4nkSjQuOTqy06RWN5I0";
const DEFAULT_SHEET_NAME = "Solicitações";

// Predefined Sectors
const SECTORS = [
  "Marketing",
  "Comercial",
  "Acadêmico"
];

// Predefined Categories of Demand
const CATEGORIES = [
  { id: "erros_bugs", name: "Erros/Bugs", icon: "🐛" },
  { id: "processos_novos", name: "Processos Novos", icon: "⚙️" },
  { id: "ideias_novas", name: "Ideias Novas", icon: "💡" }
];

export default function App() {
  // Config state
  const [spreadsheetId, setSpreadsheetId] = useState(() => {
    return localStorage.getItem("ti_spreadsheet_id") || DEFAULT_SPREADSHEET_ID;
  });
  const [sheetName, setSheetName] = useState(() => {
    return localStorage.getItem("ti_sheet_name") || DEFAULT_SHEET_NAME;
  });
  
  // Selection of submission method: 'apps_script' or 'oauth_direct'
  const [submissionMethod, setSubmissionMethod] = useState<"apps_script" | "oauth_direct">(() => {
    return (localStorage.getItem("ti_submission_method") as "apps_script" | "oauth_direct") || "apps_script";
  });
  
  // Apps Script Webhook URL
  const [appsScriptUrl, setAppsScriptUrl] = useState(() => {
    return localStorage.getItem("ti_apps_script_url") || "";
  });

  // Client-side OAuth state (if they choose direct OAuth)
  const [oauthClientId, setOauthClientId] = useState(() => {
    return localStorage.getItem("ti_oauth_client_id") || "";
  });
  const [accessToken, setAccessToken] = useState<string | null>(null);
  const [isLoggingIn, setIsLoggingIn] = useState(false);

  // Form State
  const [formData, setFormData] = useState({
    solicitante: "",
    setor: "",
    categoria: "",
    urgencia: "Média" as "Baixa" | "Média" | "Alta" | "Crítica",
    titulo: "",
    descricao: "",
    observacoes: ""
  });

  // General app state
  const [copiedCode, setCopiedCode] = useState(false);
  const [copiedUrl, setCopiedUrl] = useState(false);
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [submissionSuccess, setSubmissionSuccess] = useState<boolean | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [showConfig, setShowConfig] = useState(false);
  const [activeTab, setActiveTab] = useState<"form" | "setup">("form");

  // Administrador state: If true, show settings, sheets integration tabs etc.
  const [isAdmin, setIsAdmin] = useState(() => {
    if (typeof window !== "undefined") {
      const params = new URLSearchParams(window.location.search);
      return params.get("admin") === "true" || params.get("config") === "true" || window.location.hash === "#admin";
    }
    return false;
  });
  const [logoClicks, setLogoClicks] = useState(0);

  const handleLogoClick = () => {
    setLogoClicks((prev) => {
      const next = prev + 1;
      if (next >= 5) {
        setIsAdmin((curr) => !curr);
        // Show a temporary alert or message? We can just toggle it silently to keep it clean.
        return 0;
      }
      return next;
    });
  };

  // Submitted tickets log in localStorage
  const [localTickets, setLocalTickets] = useState<ITTicket[]>([]);

  useEffect(() => {
    const cached = localStorage.getItem("ti_local_tickets");
    if (cached) {
      try {
        setLocalTickets(JSON.parse(cached));
      } catch (e) {
        setLocalTickets([]);
      }
    }
  }, []);

  // Sync cache settings of Excel spreadsheet
  useEffect(() => {
    localStorage.setItem("ti_spreadsheet_id", spreadsheetId);
    localStorage.setItem("ti_sheet_name", sheetName);
    localStorage.setItem("ti_submission_method", submissionMethod);
    localStorage.setItem("ti_apps_script_url", appsScriptUrl);
    localStorage.setItem("ti_oauth_client_id", oauthClientId);
  }, [spreadsheetId, sheetName, submissionMethod, appsScriptUrl, oauthClientId]);

  // Code for Google Apps Script
  const googleAppsScriptCode = `function doPost(e) {
  try {
    // Extrai dados enviados na requisição POST primeiro
    var data = {};
    if (e && e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    }

    // Função para limpar o ID da planilha caso venha a URL completa
    function cleanId(idOrUrl) {
      if (!idOrUrl) return "";
      var match = idOrUrl.toString().match(/\\/spreadsheets\\/d\\/([a-zA-Z0-9-_]+)/);
      return match ? match[1] : idOrUrl.toString().trim();
    }

    // Tenta abrir a planilha por ID dinâmico enviado ou ID configurado de fallback
    var targetSpreadsheetId = cleanId(data.spreadsheetId || "${spreadsheetId}");
    var spreadsheet = null;

    if (targetSpreadsheetId) {
      try {
        spreadsheet = SpreadsheetApp.openById(targetSpreadsheetId);
      } catch (errOpen) {
        try {
          spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
        } catch (errActive) {
          // se falhar, aguarda validação de erro logo abaixo
        }
      }
    } else {
      try {
        spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
      } catch (errActive) {
        // se falhar, aguarda validação de erro logo abaixo
      }
    }

    if (!spreadsheet) {
      throw new Error("Não foi possível conectar à planilha. Certifique-se de que o ID '" + targetSpreadsheetId + "' está correto e que a conta que publicou o script (" + Session.getActiveUser().getEmail() + ") tem permissão de editor nessa planilha.");
    }

    var sheetName = data.sheetName || "${sheetName}";
    var sheet = spreadsheet.getSheetByName(sheetName);
    
    // Se a aba não existir, tenta obter a primeira aba ou cria uma nova com essa aba
    if (!sheet) {
      sheet = spreadsheet.getSheets()[0] || spreadsheet.insertSheet(sheetName);
    }
    
    // Lê os cabeçalhos existentes na linha 1 para fazer mapeamento flexível (ou cria se estiver vazio)
    var lastColumn = Math.max(1, sheet.getLastColumn());
    var headerRow = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
    
    var isEmpty = true;
    for (var i = 0; i < headerRow.length; i++) {
      if (headerRow[i]) {
        isEmpty = false;
        break;
      }
    }
    
    // Se a planilha estiver vazia, cria o padrão de 5 colunas idêntico ao seu screenshot:
    if (isEmpty) {
      sheet.getRange(1, 1, 1, 5).setValues([["Nome", "Solicitação", "Data", "Descrição", "Status"]]);
      sheet.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#f1f5f9");
      headerRow = ["Nome", "Solicitação", "Data", "Descrição", "Status"];
    }
    
    // Função auxiliar para normalizar e comparar cabeçalhos sem distinção de acentos ou maiúsculas/minúsculas
    function normalize(str) {
      if (!str) return "";
      return str.toString().toLowerCase()
        .replace(/[áàâã]/g, "a")
        .replace(/[éèê]/g, "e")
        .replace(/[íìî]/g, "i")
        .replace(/[óòôõ]/g, "o")
        .replace(/[úùû]/g, "u")
        .replace(/ç/g, "c")
        .trim();
    }
    
    function headerHas(headers, textToFind) {
      for (var h = 0; h < headers.length; h++) {
        if (normalize(headers[h]) === textToFind) return true;
      }
      return false;
    }
    
    // Mapeia os dados informados para as colunas reais da planilha
    var rowToAppend = [];
    for (var col = 0; col < headerRow.length; col++) {
      var headerVal = normalize(headerRow[col]);
      var value = "";
      
      if (headerVal === "nome" || headerVal === "solicitante") {
        value = data.solicitante;
      } else if (headerVal === "solicitacao" || headerVal === "titulo" || headerVal === "assunto") {
        value = data.titulo;
      } else if (headerVal === "data" || headerVal === "timestamp" || headerVal === "data/hora") {
        value = data.timestamp || new Date().toLocaleString("pt-BR");
      } else if (headerVal === "descricao" || headerVal === "detalhes") {
        // Se a planilha NÃO tiver colunas como "Setor", "Urgência" ou "Categoria", concatena-os na descrição para manter os dados salvos!
        var desc = data.descricao;
        var details = [];
        if (!headerHas(headerRow, "setor") && data.setor) {
          details.push("Setor: " + data.setor);
        }
        if (!headerHas(headerRow, "urgencia") && !headerHas(headerRow, "prioridade") && data.urgencia) {
          details.push("Prioridade: " + data.urgencia);
        }
        if (!headerHas(headerRow, "categoria") && data.categoria) {
          details.push("Categoria: " + data.categoria);
        }
        if (data.observacoes) {
          details.push("Obs: " + data.observacoes);
        }
        
        if (details.length > 0) {
          value = desc + "\\n\\n[Informações Adicionais: " + details.join(" | ") + "]";
        } else {
          value = desc;
        }
      } else if (headerVal === "status" || headerVal === "situacao" || headerVal === "estado") {
        value = data.status || "Pendente";
      } else if (headerVal === "setor") {
        value = data.setor || "";
      } else if (headerVal === "categoria") {
        value = data.categoria || "";
      } else if (headerVal === "urgencia" || headerVal === "prioridade") {
        value = data.urgencia || "";
      } else if (headerVal === "observacoes" || headerVal === "observacao" || headerVal === "patrimonio" || headerVal === "obs") {
        value = data.observacoes || "";
      } else if (headerVal === "id" || headerVal === "codigo" || headerVal === "id do chamado") {
        value = data.id || "";
      }
      
      rowToAppend.push(value);
    }
    
    // Adiciona a linha preenchida na planilha
    sheet.appendRow(rowToAppend);
    
    // Retorna resposta de sucesso
    return ContentService.createTextOutput(JSON.stringify({
      status: "success", 
      message: "Chamado registrado no Google Sheets com sucesso!"
    }))
    .setMimeType(ContentService.MimeType.JSON);

  } catch(error) {
    return ContentService.createTextOutput(JSON.stringify({
      status: "error", 
      message: error.toString()
    }))
    .setMimeType(ContentService.MimeType.JSON);
  }
}

// Método de fallback para requisições GET simples
function doGet(e) {
  return ContentService.createTextOutput(JSON.stringify({
    status: "online",
    message: "O Webhook de recepção de chamados de TI está ativo e operacional!"
  }))
  .setMimeType(ContentService.MimeType.JSON);
}`;

  const copyToClipboard = (text: string, type: "code" | "url") => {
    navigator.clipboard.writeText(text);
    if (type === "code") {
      setCopiedCode(true);
      setTimeout(() => setCopiedCode(false), 2000);
    } else {
      setCopiedUrl(true);
      setTimeout(() => setCopiedUrl(false), 2000);
    }
  };

  // Run direct sign in using custom OAuth client ID
  const handleOauthLogin = () => {
    if (!oauthClientId) {
      alert("Por favor, configure o seu Client ID do Google Cloud Console primeiro nas configurações.");
      setShowConfig(true);
      return;
    }

    setIsLoggingIn(true);
    try {
      const redirectUri = window.location.href.split("?")[0];
      const authUrl = `https://accounts.google.com/o/oauth2/v2/auth?` +
        `client_id=${encodeURIComponent(oauthClientId)}&` +
        `redirect_uri=${encodeURIComponent(redirectUri)}&` +
        `response_type=token&` +
        `scope=https://www.googleapis.com/auth/spreadsheets&` +
        `prompt=consent`;
      
      window.location.href = authUrl;
    } catch (err) {
      console.error(err);
      setIsLoggingIn(false);
    }
  };

  // Listen for accessToken in redirected hash parameters
  useEffect(() => {
    const hash = window.location.hash;
    if (hash) {
      const params = new URLSearchParams(hash.substring(1));
      const token = params.get("access_token");
      if (token) {
        setAccessToken(token);
        window.history.replaceState(null, "", window.location.pathname);
        setSubmissionMethod("oauth_direct");
        setErrorMessage(null);
      }
    }
  }, []);

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement>) => {
    const { name, value } = e.target;
    setFormData(prev => ({
      ...prev,
      [name]: value
    }));
  };

  const handleUrgencyChange = (urgency: "Baixa" | "Média" | "Alta" | "Crítica") => {
    setFormData(prev => ({
      ...prev,
      urgencia: urgency
    }));
  };

  const cleanIdOrUrl = (val: string): string => {
    const cleaned = val.trim();
    const match = cleaned.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
    if (match && match[1]) {
      return match[1];
    }
    return cleaned;
  };

  const handleSpreadsheetIdChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const val = e.target.value;
    const cleaned = cleanIdOrUrl(val);
    setSpreadsheetId(cleaned);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMessage(null);
    setSubmissionSuccess(null);

    if (!formData.solicitante || !formData.setor || !formData.categoria || !formData.titulo || !formData.descricao) {
      setErrorMessage("Por favor, preencha todos os campos obrigatórios marcados com asterisco (*).");
      return;
    }

    setIsSubmitting(true);
    
    const ticketId = `CH-${Math.floor(1000 + Math.random() * 9000)}`;
    const timestampLocal = new Date().toLocaleString("pt-BR");
    const newTicket: ITTicket = {
      id: ticketId,
      timestamp: timestampLocal,
      solicitante: formData.solicitante,
      setor: formData.setor,
      categoria: formData.categoria,
      urgencia: formData.urgencia,
      titulo: formData.titulo,
      descricao: formData.descricao,
      observacoes: formData.observacoes,
      status: "Pendente"
    };

    try {
      if (submissionMethod === "apps_script") {
        if (!appsScriptUrl) {
          throw new Error("O URL do Google Apps Script não foi configurado. Vá para a aba 'Guia de Integração' ou abra as Configurações para definir.");
        }

        // Usamos o nosso proxy de servidor interno para evitar problemas de CORS e restrições de sandbox no navegador.
        const response = await fetch("/api/proxy-tickets", {
          method: "POST",
          headers: {
            "Content-Type": "application/json"
          },
          body: JSON.stringify({
            appsScriptUrl: appsScriptUrl.trim(),
            ticket: {
              ...newTicket,
              spreadsheetId: spreadsheetId.trim(),
              sheetName: sheetName.trim()
            }
          })
        });

        if (!response.ok) {
          const errBody = await response.json().catch(() => ({}));
          throw new Error(errBody.message || "A requisição falhou através do servidor proxy de TI. Verifique o URL do Apps Script.");
        }

        const resData = await response.json();
        if (resData.status === "error") {
          throw new Error(`Erro retornado do Apps Script: ${resData.message}`);
        }
      } else {
        if (!accessToken) {
          throw new Error("Você precisa estar autenticado por Google para usar o envio direto. Clique no botão de Autenticação.");
        }

        const appendUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(sheetName)}!A1:append?valueInputOption=USER_ENTERED`;
        
        const response = await fetch(appendUrl, {
          method: "POST",
          headers: {
            "Authorization": `Bearer ${accessToken}`,
            "Content-Type": "application/json"
          },
          body: JSON.stringify({
            range: `${sheetName}!A1`,
            majorDimension: "ROWS",
            values: [[
              newTicket.id,
              newTicket.timestamp,
              newTicket.solicitante,
              newTicket.setor,
              newTicket.categoria,
              newTicket.urgencia,
              newTicket.titulo,
              newTicket.descricao,
              newTicket.observacoes || "",
              newTicket.status
            ]]
          })
        });

        if (!response.ok) {
          const errBody = await response.json().catch(() => ({}));
          throw new Error(errBody.error?.message || "Erro de permissão ou de conexão com as planilhas do Google. Certifique-se de que o ID da Planilha está correto e que sua conta tem acesso de edição.");
        }
      }

      setSubmissionSuccess(true);
      
      const updatedTickets = [newTicket, ...localTickets].slice(0, 50);
      setLocalTickets(updatedTickets);
      localStorage.setItem("ti_local_tickets", JSON.stringify(updatedTickets));

      setFormData(prev => ({
        ...prev,
        titulo: "",
        descricao: "",
        observacoes: ""
      }));

    } catch (err: any) {
      console.error(err);
      setErrorMessage(err.message || "Erro desconhecido ao tentar preencher o Google Sheets.");
      setSubmissionSuccess(false);
    } finally {
      setIsSubmitting(false);
    }
  };

  const handleTestConnection = async () => {
    if (submissionMethod === "apps_script") {
      if (!appsScriptUrl) {
        alert("Forneça o URL do seu Apps Script no painel de configurações para testar.");
        return;
      }
      setIsSubmitting(true);
      try {
        // Envia um chamado rápido de teste ao proxy do servidor privado para validação imediata
        const response = await fetch("/api/proxy-tickets", {
          method: "POST",
          headers: {
            "Content-Type": "application/json"
          },
          body: JSON.stringify({
            appsScriptUrl: appsScriptUrl.trim(),
            ticket: {
              id: "TESTE-CONEXÃO",
              timestamp: new Date().toLocaleString("pt-BR"),
              solicitante: "Robô de Teste de TI",
              setor: "Tecnologia da Informação",
              categoria: "Teste de Conexão",
              urgencia: "Baixa",
              titulo: "Chamado de Teste - Conectividade OK",
              descricao: "Este é um disparo automático de diagnóstico para testar o webhook sem passar pelo CORS.",
              status: "Pendente",
              spreadsheetId: spreadsheetId.trim(),
              sheetName: sheetName.trim()
            }
          })
        });

        if (response.ok) {
          const resData = await response.json();
          alert(`Conectado com sucesso! Resposta do Google Sheets: ${resData.message || "OK"}`);
        } else {
          const errData = await response.json().catch(() => ({}));
          throw new Error(errData.message || `Status HTTP ${response.status}`);
        }
      } catch (e: any) {
        console.error(e);
        alert(`Erro ao conectar: ${e.message}. Certifique-se de que o Apps Script foi publicado como "Qualquer pessoa/Anyone" e que o URL inserido está correto.`);
      } finally {
        setIsSubmitting(false);
      }
    } else {
      if (!accessToken) {
        alert("Faça login com sua conta Google primeiro!");
        return;
      }
      setIsSubmitting(true);
      try {
        const res = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}`);
        if (res.ok) {
          const data = await res.json();
          alert(`Planilha encontrada com sucesso! Título: "${data.properties.title}"`);
        } else {
          throw new Error(`Código de status HTTP: ${res.status}`);
        }
      } catch (err: any) {
        console.error(err);
        alert(`Erro de teste: Não foi possível conectar à Planilha. Verifique as credenciais, o ID "${spreadsheetId}" e permissões do usuário.`);
      } finally {
        setIsSubmitting(false);
      }
    }
  };

  const clearLocalHistory = () => {
    if (window.confirm("Deseja realmente limpar o histórico local de chamados salvos? (Os registros no Google Sheets NÃO serão afetados)")) {
      setLocalTickets([]);
      localStorage.removeItem("ti_local_tickets");
    }
  };

  const getUrgencyBadgeColor = (urgency: string) => {
    switch (urgency) {
      case "Baixa":
        return "bg-slate-100/80 text-slate-600 border border-slate-200";
      case "Média":
        return "bg-blue-50 text-blue-700 border border-blue-200/60";
      case "Alta":
        return "bg-amber-50 text-amber-700 border border-amber-200/60";
      case "Crítica":
        return "bg-red-50 text-red-700 border border-red-200/60 font-semibold animate-pulse";
      default:
        return "bg-slate-100 text-slate-600 border border-slate-200";
    }
  };

  return (
    <div className="w-full min-h-screen bg-slate-50 font-sans flex flex-col text-slate-900" id="main-theme-container">
      
      {/* Header Navigation following the "Clean Minimalism" style */}
      <nav id="app-nav" className="h-16 bg-white border-b border-slate-200 px-6 md:px-8 flex items-center justify-between flex-shrink-0 shadow-sm">
        <div 
          onClick={handleLogoClick}
          className="flex items-center gap-3 cursor-pointer select-none group" 
          id="ti-logo-container"
          title="Clique 5 vezes para alternar o modo Administrador/Configurações"
        >
          <div className="w-8 h-8 bg-blue-600 group-hover:bg-blue-700 transition-colors rounded-lg flex items-center justify-center text-white font-bold select-none shadow-sm font-sans" id="ti-logo">
            TI
          </div>
          <div>
            <span className="font-semibold text-base md:text-lg tracking-tight text-slate-800 flex items-center gap-1.5">
              Central de Solicitações TI
              {isAdmin && (
                <span className="text-[9px] bg-blue-50 text-blue-600 border border-blue-200 px-1 py-0.5 rounded font-bold uppercase tracking-wider">
                  Admin
                </span>
              )}
            </span>
          </div>
        </div>

        {/* Tab Selection directly on the Header Navigation */}
        <div className="flex items-center gap-4 md:gap-6 text-sm font-medium text-slate-500">
          <button
            onClick={() => setActiveTab("form")}
            className={`h-16 flex items-center transition-all cursor-pointer relative px-2 ${
              activeTab === "form" 
                ? "text-blue-600 font-semibold border-b-2 border-blue-600" 
                : "hover:text-slate-800"
			}`}
          >
            Nova Solicitação
          </button>
          
          {isAdmin && (
            <>
              <button
                onClick={() => setActiveTab("setup")}
                className={`h-16 flex items-center transition-all cursor-pointer relative px-2 ${
                  activeTab === "setup" 
                    ? "text-blue-600 font-semibold border-b-2 border-blue-600" 
                    : "hover:text-slate-800"
                }`}
              >
                Guia de Integração
              </button>

              <button
                onClick={() => setShowConfig(!showConfig)}
                className={`hidden sm:flex items-center gap-1 hover:text-slate-800 transition-all text-xs font-semibold px-2 py-1.5 rounded-md border ${
                  showConfig ? "bg-slate-100 text-blue-600 border-slate-300" : "border-slate-200 text-slate-500"
                }`}
              >
                <Settings className="w-3.5 h-3.5" />
                <span>Configurar</span>
              </button>

              <a 
                href={`https://docs.google.com/spreadsheets/d/${spreadsheetId}`}
                target="_blank" 
                rel="noopener noreferrer"
                className="hidden md:flex items-center gap-1.5 text-xs font-semibold text-slate-500 hover:text-slate-755 border border-slate-200 hover:border-slate-300 bg-white shadow-sm px-2.5 py-1.5 rounded-lg transition-all"
              >
                <ExternalLink className="w-3.5 h-3.5 text-blue-600" />
                <span>Ver Planilha</span>
              </a>
            </>
          )}
        </div>
      </nav>

      {/* Main Container */}
      <main id="main-workspace" className="flex-1 p-4 md:p-8 grid grid-cols-1 lg:grid-cols-12 gap-8 max-w-7xl mx-auto w-full">
        
        {/* Left column - Content & Forms */}
        <section id="left-content-area" className="lg:col-span-8 flex flex-col gap-6">

          {/* Quick configure toggle button for mobile screens */}
          {isAdmin && (
            <div className="sm:hidden flex justify-between gap-3">
              <button
                onClick={() => setShowConfig(!showConfig)}
                className="flex-1 flex items-center justify-center gap-2 text-xs font-semibold py-2.5 px-4 bg-white border border-slate-200 rounded-lg text-slate-700 hover:bg-slate-50"
              >
                <Settings className="w-4 h-4 text-blue-600" />
                <span>{showConfig ? "Esconder Configurações" : "Ajustar Planilha Google"}</span>
              </button>
              <a 
                href={`https://docs.google.com/spreadsheets/d/${spreadsheetId}`}
                target="_blank" 
                rel="noopener noreferrer"
                className="flex items-center justify-center p-2 px-3 bg-white border border-slate-200 rounded-lg text-slate-700"
              >
                <ExternalLink className="w-4 h-4 text-blue-600" />
              </a>
            </div>
          )}

          {/* Settings Panel Styled under Clean Minimalism */}
          {showConfig && (
            <div id="settings-panel" className="bg-white rounded-2xl border border-slate-200 shadow-sm p-6 animate-fade-in space-y-6">
              <div className="flex justify-between items-center pb-3 border-b border-slate-100">
                <div className="flex items-center gap-2">
                  <Settings2 className="w-5 h-5 text-blue-600" />
                  <h2 className="font-bold text-slate-800 text-sm">Configurações de Destino da Planilha</h2>
                </div>
                <button 
                  onClick={() => setShowConfig(false)}
                  className="text-xs font-semibold text-slate-400 hover:text-slate-600 cursor-pointer"
                >
                  Esconder
                </button>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
                
                {/* ID and Tab parameters */}
                <div className="space-y-4">
                  <div className="flex items-center gap-1 text-xs font-bold uppercase tracking-wider text-slate-400">
                    <Database className="w-3.5 h-3.5 text-blue-600" />
                    <span>Planilha de Destino</span>
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-600 mb-1">Google Sheet ID</label>
                    <input
                      type="text"
                      value={spreadsheetId}
                      onChange={handleSpreadsheetIdChange}
                      className="w-full h-10 text-xs font-mono bg-slate-50 border border-slate-200 rounded-lg px-3 focus:outline-none focus:ring-2 focus:ring-blue-500/10 focus:border-blue-500 focus:bg-white transition-all"
                      placeholder="E.g. 1FvpQRTpb5I3-..."
                    />
                    {spreadsheetId === DEFAULT_SPREADSHEET_ID && (
                      <p className="text-[10px] text-amber-600 font-medium mt-1 leading-tight">
                        ⚠️ Você está usando o ID de teste de exemplo. Para gravar na sua própria planilha, altere este campo para o ID da sua planilha (contida no link do seu navegador).
                      </p>
                    )}
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-slate-600 mb-1">Nome da Aba (Tab)</label>
                    <input
                      type="text"
                      value={sheetName}
                      onChange={(e) => setSheetName(e.target.value)}
                      className="w-full h-10 text-xs bg-slate-50 border border-slate-200 rounded-lg px-3 focus:outline-none focus:ring-2 focus:ring-blue-500/10 focus:border-blue-500 focus:bg-white transition-all"
                      placeholder="E.g. Solicitações"
                    />
                  </div>
                </div>

                {/* Submission Modes */}
                <div className="space-y-4">
                  <div className="flex items-center gap-1 text-xs font-bold uppercase tracking-wider text-slate-400">
                    <Server className="w-3.5 h-3.5 text-blue-600" />
                    <span>Canal de Transporte</span>
                  </div>
                  <div className="space-y-2">
                    <label className={`flex items-start gap-2.5 p-2.5 rounded-lg border cursor-pointer transition-all ${
                      submissionMethod === "apps_script" ? "border-blue-200 bg-blue-50/40" : "border-slate-200 hover:bg-slate-50/50"
                    }`}>
                      <input
                        type="radio"
                        name="submission_method"
                        checked={submissionMethod === "apps_script"}
                        onChange={() => setSubmissionMethod("apps_script")}
                        className="text-blue-600 focus:ring-blue-600 mt-0.5"
                      />
                      <div>
                        <p className="text-xs font-bold text-slate-800">Apps Script (Nenhum login)</p>
                        <p className="text-[10px] text-slate-500 leading-tight">Melhor para uso geral do escritório. Envio anônimo ou em nome do colega.</p>
                      </div>
                    </label>

                    <label className={`flex items-start gap-2.5 p-2.5 rounded-lg border cursor-pointer transition-all ${
                      submissionMethod === "oauth_direct" ? "border-blue-200 bg-blue-50/40" : "border-slate-200 hover:bg-slate-50/50"
                    }`}>
                      <input
                        type="radio"
                        name="submission_method"
                        checked={submissionMethod === "oauth_direct"}
                        onChange={() => setSubmissionMethod("oauth_direct")}
                        className="text-blue-600 focus:ring-blue-600 mt-0.5"
                      />
                      <div>
                        <p className="text-xs font-bold text-slate-800">Direct Google API (OAuth)</p>
                        <p className="text-[10px] text-slate-500 leading-tight">Envia direto através do navegador usando token do próprio Google Drive.</p>
                      </div>
                    </label>
                  </div>
                </div>

                {/* Specific setups based on chosen method */}
                <div className="space-y-3 bg-slate-50 rounded-xl p-4 border border-slate-200">
                  <span className="text-[11px] font-bold text-slate-600 uppercase tracking-wide block">Configurar selecionado</span>
                  
                  {submissionMethod === "apps_script" ? (
                    <div className="space-y-1.5">
                      <label className="block text-[10px] font-bold text-slate-500 uppercase">Apps Script Web App URL</label>
                      <input
                        type="text"
                        value={appsScriptUrl}
                        onChange={(e) => setAppsScriptUrl(e.target.value)}
                        className="w-full text-xs font-mono bg-white border border-slate-200 rounded px-2 py-1.5 focus:border-blue-500 outline-none"
                        placeholder="https://script.google.com/macros/s/.../exec"
                      />
                      <p className="text-[10px] text-slate-400 leading-tight">
                        Cole o URL do script publicado. Para o código pronto, veja a aba <span className="text-blue-600 font-bold cursor-pointer underline" onClick={() => setActiveTab("setup")}>Guia de Integração</span>.
                      </p>
                    </div>
                  ) : (
                    <div className="space-y-1.5">
                      <label className="block text-[10px] font-bold text-slate-500 uppercase">Google Client ID</label>
                      <input
                        type="text"
                        value={oauthClientId}
                        onChange={(e) => setOauthClientId(e.target.value)}
                        className="w-full text-xs font-mono bg-white border border-slate-200 rounded px-2 py-1.5 focus:border-blue-500 outline-none"
                        placeholder="Ex: XXXXX.apps.googleusercontent.com"
                      />
                      {accessToken ? (
                        <div className="text-[10px] text-emerald-800 bg-emerald-50 px-2 py-1.5 rounded border border-emerald-250 flex items-center gap-1 mt-1">
                          <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600" />
                          <span>Google Autenticado!</span>
                        </div>
                      ) : (
                        <button
                          type="button"
                          onClick={handleOauthLogin}
                          className="w-full bg-blue-600 hover:bg-blue-700 text-white font-bold text-[10px] py-1.5 rounded cursor-pointer transition-all mt-1"
                        >
                          Efetuar Autenticação Google
                        </button>
                      )}
                    </div>
                  )}

                  <div className="pt-2 border-t border-slate-200 flex gap-2">
                    <button
                      type="button"
                      onClick={handleTestConnection}
                      className="flex-1 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 font-bold text-[10px] py-1 text-center rounded transition-all cursor-pointer"
                      disabled={isSubmitting}
                    >
                      Testar Conexão
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setSpreadsheetId(DEFAULT_SPREADSHEET_ID);
                        setSheetName(DEFAULT_SHEET_NAME);
                        setAppsScriptUrl("");
                        setOauthClientId("");
                        alert("Parâmetros originais restaurados!");
                      }}
                      className="text-[10px] text-rose-600 hover:text-rose-800 hover:bg-rose-50 px-2 rounded font-semibold transition-all"
                    >
                      Resetar
                    </button>
                  </div>
                </div>

              </div>
            </div>
          )}

          {/* Form Tab - Styled mimicking the Clean Minimalism form template perfectly */}
          {activeTab === "form" ? (
            <div id="form-container" className="bg-white rounded-2xl border border-slate-200 shadow-sm p-6 md:p-8 flex flex-col h-full animate-fade-in">
              
              <header className="mb-6">
                <h1 className="text-2xl font-bold text-slate-800">Abertura de Chamado</h1>
                <p className="text-slate-500 mt-1">Preencha os dados abaixo para enviar sua solicitação diretamente para o setor de TI.</p>
              </header>

              {errorMessage && (
                <div className="mb-6 p-4 bg-red-50 border border-red-200/50 rounded-xl text-red-700 text-sm flex items-start gap-3">
                  <AlertTriangle className="w-4.5 h-4.5 mt-0.5 flex-shrink-0 text-red-600" />
                  <div>
                    <span className="font-bold">Atenção:</span> {errorMessage}
                  </div>
                </div>
              )}

              {submissionSuccess === true ? (
                <div className="my-8 py-8 text-center max-w-lg mx-auto space-y-4">
                  <div className="w-14 h-14 bg-emerald-50 border border-emerald-200 rounded-full flex items-center justify-center text-emerald-600 mx-auto shadow-sm">
                    <CheckCircle2 className="w-8 h-8" />
                  </div>
                  <div>
                    <h2 className="text-lg font-bold text-slate-800">Chamado Enviado com Sucesso!</h2>
                    <p className="text-sm text-slate-500 mt-1.5">
                      Sua solicitação foi registrada na aba <code className="bg-slate-100 px-1 py-0.5 rounded font-mono text-xs">{sheetName}</code> do Google Sheets.
                    </p>
                  </div>

                  <div className="p-4 bg-amber-50 border border-amber-200/60 rounded-xl text-left text-xs text-amber-900 space-y-2 max-w-md mx-auto shadow-sm">
                    <p className="font-bold flex items-center gap-1.5 text-amber-800">
                      <span>⚠️ Não viu as informações entrarem na planilha?</span>
                    </p>
                    <ul className="list-disc list-inside space-y-1.5 text-amber-700 leading-relaxed pl-1">
                      <li>
                        <b>Nova aba criada:</b> O script original cria uma aba secundária chamada <span className="font-black bg-amber-100/60 px-1 rounded">"Solicitações"</span> no canto inferior se não achar os cabeçalhos na principal. Dê uma olhada se ela apareceu aí!
                      </li>
                      <li>
                        <b>Aba Personalizada:</b> Caso queira salvar na aba ativa aberta na sua tela (como <span className="font-bold">"Página1"</span>), mude o campo <b>"Nome da Aba (Tab)"</b> nas configurações acima para coincidir exatamente.
                      </li>
                      <li>
                        <b>Atualize o Apps Script:</b> Certifique-se de copiar o novo código na aba principal <b>"Guia de Integração"</b> e criar uma <b>Nova Implantação (New Deployment/Version)</b> no Google Sheets! Se não atualizar a versão e apenas salvar, o Google continuará rodando a versão antiga.
                      </li>
                    </ul>
                  </div>

                  <div className="pt-2">
                    <button
                      type="button"
                      onClick={() => setSubmissionSuccess(null)}
                      className="bg-blue-600 text-white font-bold text-xs py-2.5 px-6 rounded-lg tracking-wide shadow-md shadow-blue-200 hover:bg-blue-700 active:scale-95 cursor-pointer transition-all"
                    >
                      Abrir Novo Chamado de TI
                    </button>
                  </div>
                </div>
              ) : isSubmitting ? (
                <div className="my-12 py-16 text-center space-y-3">
                  <div className="animate-spin rounded-full h-10 w-10 border-2 border-blue-600 border-t-transparent mx-auto"></div>
                  <p className="text-xs text-slate-500 font-mono">Conectando e preenchendo planilha {sheetName}...</p>
                </div>
              ) : (
                <form onSubmit={handleSubmit} className="grid grid-cols-1 md:grid-cols-2 gap-6">
                  
                  {/* Solicitation author */}
                  <div className="flex flex-col gap-2">
                    <label className="text-xs font-bold uppercase tracking-wider text-slate-400">Nome Completo <span className="text-red-500">*</span></label>
                    <div className="relative">
                      <span className="absolute left-3.5 top-3.5 text-slate-400">
                        <User className="w-4 h-4" />
                      </span>
                      <input
                        type="text"
                        name="solicitante"
                        value={formData.solicitante}
                        onChange={handleInputChange}
                        required
                        placeholder="Ex: João Silva"
                        className="h-11 pl-10 pr-4 rounded-lg border border-slate-200 bg-slate-50 w-full focus:outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 transition-all text-sm font-medium"
                      />
                    </div>
                  </div>

                  {/* Sector selector */}
                  <div className="flex flex-col gap-2">
                    <label className="text-xs font-bold uppercase tracking-wider text-slate-400">Setor Solicitante <span className="text-red-500">*</span></label>
                    <div className="relative">
                      <span className="absolute left-3.5 top-3.5 text-slate-400">
                        <Building2 className="w-4 h-4" />
                      </span>
                      <select
                        name="setor"
                        value={formData.setor}
                        onChange={handleInputChange}
                        required
                        className="h-11 pl-10 pr-4 rounded-lg border border-slate-200 bg-slate-50 w-full focus:outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 transition-all text-sm font-medium cursor-pointer"
                      >
                        <option value="">Selecione o setor...</option>
                        {SECTORS.map((sector) => (
                          <option key={sector} value={sector}>{sector}</option>
                        ))}
                      </select>
                    </div>
                  </div>

                  {/* Requistion Type Categoria */}
                  <div className="flex flex-col gap-2">
                    <label className="text-xs font-bold uppercase tracking-wider text-slate-400">Tipo de Requisição / Categoria <span className="text-red-500">*</span></label>
                    <div className="relative">
                      <span className="absolute left-3.5 top-3.5 text-slate-450 text-xs">🛠️</span>
                      <select
                        name="categoria"
                        value={formData.categoria}
                        onChange={handleInputChange}
                        required
                        className="h-11 pl-10 pr-4 rounded-lg border border-slate-200 bg-slate-50 w-full focus:outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 transition-all text-sm font-medium cursor-pointer"
                      >
                        <option value="">Selecione a categoria técnica...</option>
                        {CATEGORIES.map((cat) => (
                          <option key={cat.id} value={cat.name}>
                            {cat.icon} {cat.name}
                          </option>
                        ))}
                      </select>
                    </div>
                  </div>

                  {/* Urgência / Prioridade picker */}
                  <div className="flex flex-col gap-2">
                    <label className="text-xs font-bold uppercase tracking-wider text-slate-400">Prioridade Estimada <span className="text-red-500">*</span></label>
                    <div className="flex gap-2">
                      {(["Baixa", "Média", "Alta", "Crítica"] as const).map((level) => {
                        const isSelected = formData.urgencia === level;
                        let btnStyle = "border-slate-200 text-slate-600 hover:bg-slate-100";
                        if (isSelected) {
                          if (level === "Baixa") btnStyle = "border-slate-400 bg-slate-100 text-slate-800 font-bold";
                          if (level === "Média") btnStyle = "border-blue-200 bg-blue-50 text-blue-700 font-bold";
                          if (level === "Alta") btnStyle = "border-amber-200 bg-amber-50 text-amber-700 font-bold";
                          if (level === "Crítica") btnStyle = "border-rose-200 bg-red-50 text-rose-700 font-bold animate-pulse";
                        }
                        
                        return (
                          <button
                            type="button"
                            key={level}
                            onClick={() => handleUrgencyChange(level)}
                            className={`flex-1 h-11 text-xs rounded-lg border font-medium cursor-pointer transition-all ${btnStyle}`}
                          >
                            {level}
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  {/* Assunto da Solicitação */}
                  <div className="col-span-1 md:col-span-2 flex flex-col gap-2">
                    <label className="text-xs font-bold uppercase tracking-wider text-slate-400">Título Resumido / Assunto <span className="text-red-500">*</span></label>
                    <input
                      type="text"
                      name="titulo"
                      value={formData.titulo}
                      onChange={handleInputChange}
                      required
                      placeholder="Ex: Não consigo conectar na VPN corporativa"
                      className="h-11 px-4 rounded-lg border border-slate-200 bg-slate-50 w-full focus:outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 transition-all text-sm font-medium"
                    />
                  </div>

                  {/* Descrição do problema */}
                  <div className="col-span-1 md:col-span-2 flex flex-col gap-2">
                    <label className="text-xs font-bold uppercase tracking-wider text-slate-400">Descrição Detalhada <span className="text-red-500">*</span></label>
                    <textarea
                      name="descricao"
                      required
                      value={formData.descricao}
                      onChange={handleInputChange}
                      placeholder="Descreva detalhadamente sua solicitação..."
                      className="h-32 p-4 rounded-lg border border-slate-200 bg-slate-50 w-full focus:outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 transition-all resize-none text-sm font-medium font-sans"
                    />
                  </div>

                  {/* Observações */}
                  <div className="col-span-1 md:col-span-2 flex flex-col gap-2">
                    <label className="text-xs font-bold uppercase tracking-wider text-slate-400">Observações Extras / Patrimônio (opcional)</label>
                    <input
                      type="text"
                      name="observacoes"
                      value={formData.observacoes}
                      onChange={handleInputChange}
                      placeholder="Ex: Patrimônio nº 8574-A ou RAMAL 415"
                      className="h-11 px-4 rounded-lg border border-slate-200 bg-slate-50 w-full focus:outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 transition-all text-sm font-medium"
                    />
                  </div>

                  {/* Actions row */}
                  <div className="col-span-1 md:col-span-2 flex flex-col sm:flex-row items-center justify-between gap-4 mt-4 border-t border-slate-100 pt-6">
                    <div className="text-slate-400 text-xs italic text-center sm:text-left flex items-center gap-1.5">
                      <CheckCircle2 className="w-4.5 h-4.5 text-blue-500" />
                      <span>Registrará automaticamente na aba '{sheetName}' da planilha corporativa.</span>
                    </div>
                    
                    <button 
                      type="submit" 
                      className="bg-blue-600 text-white px-8 h-12 rounded-xl font-bold shadow-lg shadow-blue-100 hover:bg-blue-700 hover:shadow-xl active:scale-95 transition-all text-xs cursor-pointer w-full sm:w-auto"
                    >
                      Enviar Chamado de TI
                    </button>
                  </div>

                </form>
              )}

            </div>
          ) : (
            /* Guia de Integração - Passo a passo completo para o Apps Script Webhook */
            <div id="guide-container" className="bg-white rounded-2xl border border-slate-200 shadow-sm p-6 md:p-8 flex flex-col h-full animate-fade-in spacing-y-6">
              <header className="mb-6">
                <h1 className="text-xl font-bold text-slate-800">Guia de Integração do Google Sheets</h1>
                <p className="text-slate-500 mt-1">Siga este guia simples para sincronizar as chamados que os outros setores fizerem na aba <code className="bg-slate-150 px-1 py-0.5 rounded font-mono text-xs">{sheetName}</code> sem precisar de login.</p>
              </header>

              <div className="space-y-6 text-sm text-slate-650">
                <div className="flex gap-4">
                  <span className="w-6 h-6 rounded-full bg-blue-100 text-blue-600 font-extrabold text-xs flex items-center justify-center flex-shrink-0 mt-0.5">1</span>
                  <div>
                    <h4 className="font-bold text-slate-850">Acesse a sua Planilha no Google Sheets</h4>
                    <p className="text-slate-500 text-xs mt-1">
                      Acesse a planilha pelo ID fornecido clicando no link abaixo:
                    </p>
                    <a 
                      href={`https://docs.google.com/spreadsheets/d/${spreadsheetId}`} 
                      target="_blank" 
                      rel="noopener noreferrer" 
                      className="inline-flex items-center gap-1.5 text-blue-600 font-bold underline text-xs mt-1.5"
                    >
                      <span>Abrir Planilha do Google ({spreadsheetId.substring(0, 10)}...)</span>
                      <ExternalLink className="w-3.5 h-3.5" />
                    </a>
                  </div>
                </div>

                <div className="flex gap-4">
                  <span className="w-6 h-6 rounded-full bg-blue-100 text-blue-600 font-extrabold text-xs flex items-center justify-center flex-shrink-0 mt-0.5">2</span>
                  <div>
                    <h4 className="font-bold text-slate-850">Abra o editor de scripts</h4>
                    <p className="text-slate-500 text-xs mt-1">
                      No menu superior da planilha, clique em <strong>Extensões / Extensions</strong> e em seguida escolha <strong>Apps Script</strong>.
                    </p>
                  </div>
                </div>

                <div className="flex gap-4">
                  <span className="w-6 h-6 rounded-full bg-blue-100 text-blue-600 font-extrabold text-xs flex items-center justify-center flex-shrink-0 mt-0.5">3</span>
                  <div className="flex-1 min-w-0">
                    <h4 className="font-bold text-slate-850">Cole o código integrador</h4>
                    <p className="text-slate-500 text-xs mt-1 mb-2">
                      Apague todos os códigos da tela do editor de scripts e cole o código pronto abaixo que já está personalizado para a sua aba <code className="font-mono bg-slate-100 px-1">{sheetName}</code>:
                    </p>

                    <div className="relative border border-slate-200 rounded-xl overflow-hidden bg-slate-900 text-slate-300 font-mono text-[11px] p-4 text-left">
                      <button
                        type="button"
                        onClick={() => copyToClipboard(googleAppsScriptCode, "code")}
                        className="absolute right-3 top-3 bg-slate-800 hover:bg-slate-700 text-white text-[10px] hover:text-white border border-slate-700 py-1.5 px-3 rounded-lg flex items-center space-x-1 cursor-pointer transition-all active:scale-95 z-10"
                      >
                        {copiedCode ? <Check className="w-3.5 h-3.5 text-emerald-400" /> : <Copy className="w-3.5 h-3.5 text-slate-300" />}
                        <span>{copiedCode ? "Copiado!" : "Copiar Código"}</span>
                      </button>
                      <pre className="max-h-64 overflow-y-auto whitespace-pre pr-4 text-slate-200">{googleAppsScriptCode}</pre>
                    </div>
                  </div>
                </div>

                <div className="flex gap-4">
                  <span className="w-6 h-6 rounded-full bg-blue-100 text-blue-600 font-extrabold text-xs flex items-center justify-center flex-shrink-0 mt-0.5">4</span>
                  <div>
                    <h4 className="font-bold text-slate-850">Efetue a Publicação / Implantação</h4>
                    <p className="text-slate-550 text-xs mt-1 leading-relaxed">
                      Siga os seguintes passos exatos no painel do Apps Script:
                    </p>
                    <ul className="list-disc pl-5 mt-1.5 text-xs text-slate-500 space-y-1">
                      <li>Clique no ícone de disquete cinza para <strong>Salvar</strong> o projeto.</li>
                      <li>No canto superior direito, clique em <strong>Implantar / Deploy</strong> &gt; <strong>Nova implantação</strong>.</li>
                      <li>Selecione <strong>App da Web / Web App</strong> como o tipo de engrenagem.</li>
                      <li>No campo <strong>Executar como</strong>: escolha <strong>Eu (seu-email)</strong>.</li>
                      <li>No campo <strong>Quem tem acesso</strong>: selecione <strong>Qualquer pessoa / Anyone</strong> (isso permite que os outros setores preencham sem problemas).</li>
                      <li>Clique em <strong>Implantar</strong> e autorize as permissões de gravação na planilha.</li>
                    </ul>
                  </div>
                </div>

                <div className="flex gap-4">
                  <span className="w-6 h-6 rounded-full bg-blue-100 text-blue-600 font-extrabold text-xs flex items-center justify-center flex-shrink-0 mt-0.5">5</span>
                  <div>
                    <h4 className="font-bold text-slate-850">Cole a URL gerada aqui!</h4>
                    <p className="text-slate-500 text-xs mt-1.5">
                      Após o deploy, o Google fornecerá a <strong>URL do App da Web</strong>. Copie este endereço (que possui o final <code className="font-mono text-xs bg-slate-100 px-1">/exec</code>), clique em <strong>Configurar</strong> no topo deste site e sintonize colar esta URL para receber as chamados imediatamente!
                    </p>
                  </div>
                </div>
              </div>

              <div className="pt-6 mt-6 border-t border-slate-100 flex justify-end">
                <button
                  type="button"
                  onClick={() => setActiveTab("form")}
                  className="bg-blue-600 text-white text-xs font-bold py-2.5 px-5 rounded-lg cursor-pointer transition-all flex items-center shadow"
                >
                  Ir para o Formulário de Solicitação <ChevronRight className="w-4 h-4 ml-1" />
                </button>
              </div>
            </div>
          )}

        </section>

        {/* Right column - Side Info panels (mimicking the theme exactly) */}
        <section id="right-panels" className="lg:col-span-4 flex flex-col gap-6">

          {/* Interactive Submitted Tickets Drawer (Local Control) */}
          <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-4">
            
            <div className="flex justify-between items-center pb-2 border-b border-slate-150">
              <div className="flex items-center gap-1.5 text-slate-800 font-bold text-xs uppercase tracking-wider">
                <Clock className="w-4 h-4 text-blue-600" />
                <span>Chamados Enviados Recentemente</span>
              </div>
              <span className="bg-blue-50 text-blue-600 text-[10px] px-2 py-0.5 rounded-full font-mono font-bold">
                {localTickets.length}
              </span>
            </div>

            {localTickets.length === 0 ? (
              <div className="text-center py-6 text-slate-400 space-y-2">
                <Briefcase className="w-6 h-6 mx-auto stroke-[1.5] text-slate-300" />
                <p className="text-[11px] leading-relaxed">Nenhum chamado enviado desta máquina nas últimas horas.</p>
                <p className="text-[10px] text-slate-400 leading-normal">Os chamados que você preencher no formulário ao lado serão salvos aqui no navegador para controle rápido.</p>
              </div>
            ) : (
              <div className="space-y-2.5 max-h-72 overflow-y-auto pr-1">
                {localTickets.map((ticket) => (
                  <div 
                    key={ticket.id} 
                    className="text-xs p-3 border border-slate-100 rounded-xl hover:border-slate-200 hover:bg-slate-50/50 transition-all space-y-2 relative"
                  >
                    <div className="flex justify-between items-center">
                      <span className="font-mono font-bold text-slate-800 bg-slate-100 px-2 py-0.5 rounded text-[10px]">{ticket.id}</span>
                      <span className={`text-[10px] font-bold px-1.5 py-0.5 rounded-full ${getUrgencyBadgeColor(ticket.urgencia)}`}>
                        {ticket.urgencia}
                      </span>
                    </div>

                    <div className="space-y-0.5">
                      <h5 className="font-bold text-slate-800 text-xs truncate">{ticket.titulo}</h5>
                      <p className="text-slate-500 text-[11px] line-clamp-2 leading-snug">{ticket.descricao}</p>
                    </div>

                    <div className="flex justify-between items-center text-[10px] text-slate-400 border-t border-slate-50 pt-1.5">
                      <span className="truncate max-w-[120px] font-medium">{ticket.solicitante} ({ticket.setor.split(" ")[0]})</span>
                      <span className="font-mono">{ticket.timestamp.split(" ")[1] || ticket.timestamp}</span>
                    </div>
                  </div>
                ))}

                <div className="pt-2">
                  <button
                    type="button"
                    onClick={clearLocalHistory}
                    className="w-full text-center text-[10px] text-rose-500 hover:text-rose-700 font-bold flex items-center justify-center gap-1 py-1 hover:bg-rose-50/50 rounded-lg cursor-pointer transition-all"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    <span>Limpar Histórico Local</span>
                  </button>
                </div>
              </div>
            )}
          </div>

        </section>

      </main>
    </div>
  );
}
