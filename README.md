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
│   ├── OutlookWebViewSession.cs     # Sessão WebView2 oculta com SSO do Windows/Edge
│   ├── OutlookCalendarService.cs    # Leitura de eventos do Outlook via WebView2 / Graph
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

## 🛠️ Configuração do Ambiente (.NET e Windows 11)

Este projeto utiliza **.NET 8.0**, **WinUI 3 (Windows App SDK 1.5)** e empacotamento **MSIX** (`net8.0-windows10.0.22621.0`, plataforma `x64`).

**Não é necessário instalar o Visual Studio.** Como o arquivo [UnifiedCalendarWidget.csproj](UnifiedCalendarWidget.csproj) já está configurado com `<EnableMsixTooling>true</EnableMsixTooling>` e inclui o pacote NuGet `Microsoft.Windows.SDK.BuildTools`, você pode programar, compilar e implantar usando apenas o **VS Code** ou o **Antigravity IDE** junto ao terminal (`.NET CLI`).

### 1. Sistema Operacional e Modo de Desenvolvedor
- **Windows 11** (obrigatório para o painel de Widgets e registro de extensões `com.microsoft.windows.widgets`).
- Ative o **Modo de Desenvolvedor** (necessário para registrar o widget localmente via PowerShell sem precisar publicar na Microsoft Store):
  1. Abra **Configurações** (`Win + I`) > **Sistema** > **Para desenvolvedores** (ou **Privacidade e segurança** > **Para desenvolvedores**).
  2. Ative a opção **Modo de desenvolvedor**.

### 2. Instalar o .NET 8.0 SDK
O projeto tem como alvo o `net8.0-windows10.0.22621.0`. Instale o SDK via `winget` no PowerShell ou pelo instalador oficial:

```powershell
winget install Microsoft.DotNet.SDK.8
```

Ou baixe manualmente em: [Download .NET 8.0](https://dotnet.microsoft.com/download/dotnet/8.0).

Após instalar, abra um novo terminal e confirme a instalação:

```powershell
dotnet --version
```
*(Deve retornar uma versão `8.0.x`.)*

### 3. Editor (VS Code ou Antigravity IDE)
Você pode editar e rodar os comandos diretamente no **Antigravity IDE** ou no **Visual Studio Code**:
- Caso use o **VS Code** (ou extensões compatíveis no Antigravity IDE), instale a extensão **C# Dev Kit** (`ms-dotnettools.csdevkit`) ou **C#** (`ms-dotnettools.csharp`) para ter IntelliSense, navegação de código e depuração.

> **Observação:** caso durante a compilação ou geração de pacote MSIX ocorra algum erro por ausência de ferramentas nativas do Windows SDK, instale apenas o **Windows 11 SDK (10.0.22621.0)** avulso (sem o Visual Studio):
> ```powershell
> winget install Microsoft.WindowsSDK.10.0.22621
> ```

### 4. Windows App Runtime 1.5
O projeto referencia `Microsoft.WindowsAppSDK` (`1.5.240404000`). Como o deploy será feito via CLI (sem o Visual Studio), instale o **Windows App Runtime 1.5 (x64)** na máquina antes de registrar o widget:
- Baixe em: [Downloads do SDK do Aplicativo do Windows](https://learn.microsoft.com/windows/apps/windows-app-sdk/downloads) (selecione o instalador **x64** da versão **1.5**).

### 5. Validar o ambiente e restaurar pacotes
Na raiz do repositório, execute no terminal:

```powershell
dotnet restore UnifiedCalendarWidget.csproj
dotnet build UnifiedCalendarWidget.csproj -c Debug -p:Platform=x64
```

*(Lembre-se de adicionar os ícones exigidos na pasta `Assets/` conforme descrito na seção de Compilação e Implantação antes de registrar o widget no Windows.)*

---

## ⚙️ Pré-requisitos e Configuração de APIs

### 1. Outlook Calendar (WebView2 + SSO do Windows / Edge)
- **Não é necessário registrar aplicativo no Microsoft Entra ID nem informar `ClientId`.**
- O serviço utiliza o **WebView2** (`CoreWebView2`) com `AllowSingleSignOnUsingOSPrimaryAccount = true`, aproveitando automaticamente a conta Microsoft conectada no Windows / Edge para carregar sua agenda do Outlook Web em segundo plano (mantendo eventuais tokens apenas em memória).
- Caso a conta ainda exija confirmação inicial ou MFA, uma janela do WebView2 será exibida apenas na primeira vez; após o login, a sessão fica salva no perfil local do WebView2 em `%LocalAppData%\UnifiedCalendarWidget\WebView2`.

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

## 🚀 Compilação e Implantação (VS Code / Antigravity IDE / CLI)

1. Adicione os ícones necessários na pasta `Assets/`:
   - `Square44x44Logo.png` (44x44)
   - `Square150x150Logo.png` (150x150)
   - `StoreLogo.png` (50x50)
2. Se o widget já estiver rodando em segundo plano, encerre-o antes de recompilar; depois restaure e compile no terminal integrado (VS Code ou Antigravity IDE):
   ```powershell
   Stop-Process -Name UnifiedCalendarWidget -Force -ErrorAction SilentlyContinue
   dotnet restore UnifiedCalendarWidget.csproj
   dotnet build UnifiedCalendarWidget.csproj -c Debug -p:Platform=x64
   ```
3. Registre o aplicativo e o provedor de widget localmente no Windows 11 via PowerShell (substitui o botão *Deploy* do Visual Studio, requer o **Modo de Desenvolvedor** ativado):
   ```powershell
   $manifest = Get-ChildItem .\bin -Filter AppxManifest.xml -Recurse | Select-Object -First 1 -ExpandProperty FullName
   Add-AppxPackage -Register $manifest -ForceApplicationShutdown
   ```
4. Abra o painel de widgets do Windows 11 com o atalho `Win + W`.
5. Clique no botão `+` (Adicionar widgets) e selecione **Próximos Eventos (Calendário Unificado)**.

*(Opcional: caso utilize o Visual Studio 2022, também é possível implantar diretamente clicando com o botão direito no projeto no Solution Explorer e selecionando **Deploy**.)*