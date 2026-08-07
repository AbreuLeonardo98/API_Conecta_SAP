# SAP Business One - Picking, Stock Transfer & Inventory API

Esta é uma Web API desenvolvida em **ASP.NET Core (.NET 8)** para integração de alta performance com o ERP **SAP Business One (SBO)** rodando em banco de dados **SAP HANA**. 

O objetivo do projeto é servir como o back-end para um aplicativo coletor móvel / WMS, permitindo a separação física de mercadorias (Picking / Separação de Pedidos), contagem e controle de estoque (Inventário Rotativo/Geral), conferência de carregamento e efetivação de movimentações internas (Transferência de Estoque) diretamente no ERP.

---

## 🚀 Funcionalidades

- **Mapeamento e Autenticação de Usuários**: Login integrado que mapeia o usuário do Windows às credenciais correspondentes do SAP Business One (`@TBUSUARIOS`).
- **Separação de Pedidos (Picking)**:
  - Criação automática e direcionamento de listas de separação (*PickLists*) por depósito e zonas.
  - Registro de separação por item, controle de fracionamento de caixas e posições no estoque.
  - Tratamento de divergências e reabertura de itens pendentes.
- **Transferência de Estoque**:
  - Consulta de necessidades de estoque por regras de negócio (Garante, Completa, Distribui).
  - Validação em tempo real de posições e saldos (origem/destino).
  - Efetivação das transferências no SAP via DI API (`SAPbobsCOM.StockTransfer`).
- **Gestão de Inventário**:
  - Abertura e acompanhamento de sessões de inventário (Rotativo e Geral).
  - Seleção e direcionamento de endereços por equipes (Equipe A, B, C).
  - Validação de código de barras de produtos/caixas, conferência de quantidades e controle de validade.
- **Conferência de Carregamento e Sobra**:
  - Validação de expedição e carregamento por viagem/pista de transporte.
  - Registro e tratamento de sobras de pedidos.
- **Registro de Etiquetas de Pedido**:
  - Leitura e vinculação de etiquetas com conferência de duplicidade.

---

## 🛠️ Tecnologias Utilizadas

- **Back-end**: .NET 8 / ASP.NET Core (Web API)
- **Integração ERP**: SAP Business One DI API SDK (`Interop.SAPbobsCOM.dll`)
- **Acesso ao Banco de Dados**: ADODB COM Interop para consultas de alta performance no banco de dados SAP HANA.
- **Servidor de Banco**: SAP HANA (HDB)

---

## ⚙️ Configuração

Para executar o projeto, você deve configurar as credenciais do seu ambiente no arquivo `appsettings.json`. O repositório vem com um template contendo placeholders:

```json
{
  "Logging": {
    "LogLevel": {
      "Default": "Information",
      "Microsoft.AspNetCore": "Warning"
    }
  },
  "AllowedHosts": "*",
  "ConnectionStrings": {
    "HanaDbConnection": "DSN=YOUR_DSN;UID=YOUR_USER;PWD=YOUR_PASSWORD;"
  },
  "SapSettings": {
    "Server": "YOUR_SERVER:30013",
    "DbUserName": "SYSTEM",
    "DbPassword": "YOUR_PASSWORD",
    "CompanyDB": "YOUR_COMPANY_DB"
  }
}
```

> 💡 **Nota**: O projeto foi projetado para ler essas configurações dinamicamente através de injeção de dependência (`IConfiguration`), protegendo quaisquer credenciais sensíveis e permitindo uma fácil transição entre ambientes de desenvolvimento, homologação e produção.

---

## 🏗️ Pré-requisitos para Execução

1. **SDK do SAP Business One**: A máquina servidora ou de desenvolvimento precisa ter o cliente do SAP Business One instalado para disponibilizar as DLLs de comunicação COM (`SAPbobsCOM`).
2. **Driver ODBC do SAP HANA**: Necessário para que a string de conexão DSN do ADODB funcione corretamente.
3. **SDK do .NET 8**: Instalado na máquina para compilar e rodar o projeto.

---

## 🏃 Como Rodar o Projeto

1. Restaure as dependências do NuGet:
   ```bash
   dotnet restore
   ```
2. Compile a aplicação:
   ```bash
   dotnet build
   ```
3. Execute o servidor de desenvolvimento:
   ```bash
   dotnet run
   ```
   
A API estará acessível por padrão em `http://localhost:5241`.

