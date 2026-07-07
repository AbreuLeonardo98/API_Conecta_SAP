# TI Picking & Stock Transfer API

Esta é uma Web API desenvolvida em **ASP.NET Core** para integração com o **SAP Business One (SBO)** rodando em banco de dados **SAP HANA**. 

O objetivo do projeto é servir como o back-end para um aplicativo coletor móvel, permitindo a separação física de mercadorias (Picking / Separação de Pedidos) e a confirmação de movimentações internas (Transferência de Estoque) diretamente no ERP.

---

## 🚀 Funcionalidades

- **Mapeamento e Autenticação de Usuários**: Login integrado que mapeia o usuário do Windows às credenciais correspondentes do SAP Business One.
- **Separação de Pedidos (Picking)**:
  - Criação automática e direcionamento de listas de separação (*PickLists*) com base no depósito e zonas específicas.
  - Registro de separação por item e controle de fracionamento de caixas.
  - Tratamento de divergências e reabertura de itens cortados ou pendentes.
- **Transferência de Estoque**:
  - Consulta de necessidades de estoque por regras de negócio (Garante, Completa, Distribui).
  - Consulta de dados de produto e validação em tempo real de posições de estoque (origem/destino).
  - Efetivação das transferências no SAP via DI API (`SAPbobsCOM.StockTransfer`).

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
    "HanaDbConnection": "DSN=NOME_DO_SEU_DSN;UID=USUARIO_HANA;PWD=SENHA_HANA;"
  },
  "SapSettings": {
    "Server": "IP_OU_HOST_DO_SAP_HANA:PORTA",
    "DbUserName": "USUARIO_SYSTEM_HANA",
    "DbPassword": "SENHA_DO_SYSTEM_HANA",
    "CompanyDB": "NOME_DO_BANCO_SAP"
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
