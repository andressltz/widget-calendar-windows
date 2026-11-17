# Unified Calendar Widget for Windows 11 (WinUI 3 / Windows App SDK)

Provedor de Widget nativo para Windows 11 que exibe em uma lista unificada os próximos eventos do **Outlook Calendar** (via Microsoft Graph) e do **Google Calendar** (via Google Calendar API), utilizando **Adaptive Cards**.

---

## 📁 Estrutura do Projeto

```
widget-calendar-win/
│
├── UnifiedCalendarWidget.csproj     # Definição do projeto WinUI 3 / .NET 8 / MSIX
├── Package.appxmanifest             # Manifesto MSIX com registro COM e extensão de Widget
├── app.manifest                     # Manifesto de compatibilidade do Windows e DPI awareness
├── Program.cs                       # Ponto de entrada COM Server (CoRegisterClassObject)
│
├── Models/
│   └── CalendarEvent.cs             # Modelo unificado de evento
│
├── Services/
│   ├── OutlookCalendarService.cs    # Autenticação MSAL.NET e chamadas ao Microsoft Graph
│   ├── GoogleCalendarService.cs     # Autenticação OAuth2 Desktop e Google Calendar API v3
│   └── CalendarAggregator.cs        # Agregação e ordenação cronológica dos eventos
│
├── Widgets/
│   └── CalendarWidgetProvider.cs    # Implementação de IWidgetProvider (ciclo de vida e timer)
│
└── Templates/
    └── CalendarTemplate.json        # Template Adaptive Card responsivo (Small, Medium, Large)
```

---

## ⚙️ Pré-requisitos e Configuração de APIs

### 1. Microsoft Entra ID (Outlook Calendar)
1. Acesse o [Portal do Microsoft Entra](https://entra.microsoft.com/) e registre um novo aplicativo:
   - **Supported account types**: Contas corporativas e pessoais (*Accounts in any organizational directory and personal Microsoft accounts*).
   - **Redirect URI**: Plataforma *Mobile and desktop applications* com URI `http://localhost`.
2. Em **API Permissions**, adicione `Calendars.Read` (Microsoft Graph).
3. Abra `Services/OutlookCalendarService.cs` e substitua:
   ```csharp
   private const string ClientId = "SEU_AZURE_CLIENT_ID";
   ```

### 2. Google Cloud Console (Google Calendar)
1. Acesse o [Google Cloud Console](https://console.cloud.google.com/) e crie um projeto.
2. Habilite a **Google Calendar API**.
3. Em **Credentials**, crie uma credencial OAuth 2.0 Client ID:
   - **Application type**: *Desktop app*.
4. Abra `Services/GoogleCalendarService.cs` e substitua:
   ```csharp
   private const string ClientId = "SEU_GOOGLE_CLIENT_ID.apps.googleusercontent.com";
   private const string ClientSecret = "SEU_GOOGLE_CLIENT_SECRET";
   ```

---

## 🚀 Compilação e Implantação

1. Abra a pasta ou crie uma solução no **Visual Studio 2022** (com as cargas de trabalho *.NET Desktop Development* e *Windows App SDK C# Templates* instaladas).
2. Adicione os ícones necessários em uma pasta `Assets/`:
   - `Square44x44Logo.png` (44x44)
   - `Square150x150Logo.png` (150x150)
   - `StoreLogo.png` (50x50)
3. Defina a configuração como **Debug** ou **Release** e arquitetura compatível (`x64` ou `arm64`).
4. Clique com o botão direito no projeto no Solution Explorer e selecione **Deploy** (Implantar).
5. Abra o painel de widgets do Windows 11 com o atalho:
   $$\text{Win} + \text{W}$$
6. Clique no botão `+` (Adicionar widgets) e selecione **Próximos Eventos (Calendário Unificado)**.

dotnet add package System.Security.Permissions
dotnet build c:\Users\andreswinck\.gemini\antigravity\scratch\widget-calendar-win\UnifiedCalendarWidget.csproj /property:GenerateFullPaths=true /p:Configuration=Debug /p:Platform=x64 /consoleloggerparameters:NoSummary 