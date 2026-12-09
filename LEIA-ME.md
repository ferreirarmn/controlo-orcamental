# Execução Orçamental RH · versão SharePoint

Página web (HTML e JavaScript) para controlar a execução do orçamento de pessoal por unidade.
A página fica alojada no GitHub Pages e lê os ficheiros diretamente de uma pasta do SharePoint, com o login Microsoft de cada utilizador.

- **Só leitura**: a app só faz pedidos de leitura (GET) ao Microsoft Graph. Não grava nada no SharePoint, por isso não precisa de Power Automate.
- **Dados**: os ficheiros Excel são lidos no próprio browser. Para não voltar a descarregar ficheiros que não mudaram, a app guarda uma cópia do que já leu no browser de cada utilizador.
- **Acesso**: cada pessoa só vê as unidades cujas pastas consegue abrir no SharePoint. As permissões gerem-se na pasta, como em qualquer pasta do SharePoint.

## 1. Estrutura da pasta no SharePoint

Cria-se uma pasta raiz (por exemplo, `Controlo Orcamental`) com uma subpasta por unidade. O nome da subpasta é o código e o nome da unidade, separados por um hífen.

```
Controlo Orcamental/
├── GT - Vilalara/
│   ├── Orcamento/
│   │   └── Vilalara_Orcamento_2027_Base_Simplificada_v2.xlsx
│   └── FTE/
│       ├── FTE GT JAN 27.xlsx
│       └── FTE GT FEV 27.xlsx
└── PDR - Zona PDR/
    ├── Orcamento/
    │   └── ZonaPDR_Orcamento_2027_Base_Simplificada_v115.xlsx
    └── FTE/
        └── 2027-01/
            ├── FTE HP JAN 27.xlsx
            ├── FTE DR JAN 27.xlsx
            └── FTE CR JAN 27.xlsx
```

A app procura em todas as subpastas da unidade, até 4 níveis. Os nomes das subpastas (`Orcamento`, `FTE`, `2027-01`) são só para organização; a app identifica cada ficheiro pelo conteúdo.

| Ficheiro | Como é reconhecido | Regra |
|---|---|---|
| Base de orçamento | Excel com a folha `Orc_2027` | Se houver mais do que uma, usa a alterada mais recentemente; as outras aparecem como ignoradas. |
| Ficheiro de FTE | Excel com a folha `BASE` (e, se existir, a folha `FTE` com o trabalho temporário) | O mês vem da coluna `DATA_IMPUTACAO` e a sociedade da coluna `ID_SOCIEDADE`. |
| Outros ficheiros | — | São ignorados (Word, PDF, Excel sem as folhas acima). |

### Vários ficheiros por mês (Zona PDR)

- **Um ficheiro por sociedade**: num mês podem entrar vários ficheiros de FTE, um por sociedade (HP, DR, CR), e a app soma-os.
- **Ficheiros repetidos**: se houver dois ficheiros da mesma sociedade para o mesmo mês, usa o alterado mais recentemente e assinala o outro como ignorado.
- **Corrigir um mês**: basta substituir o ficheiro na pasta e carregar em **Atualizar**.
- **Pastas e ficheiros ignorados**: a pasta `Arquivo` (ou `Archive`, `Old`, `Antigos`) e os ficheiros temporários do Excel (`~$…`).

No fim da página, a lista **Ficheiros lidos** mostra, para cada ficheiro, o tipo, a sociedade, o mês e se foi usado, ignorado ou tem erro.

## 2. Registo da aplicação no Entra ID

Feito uma vez, por um administrador do Entra ID (ou por quem tenha permissão para registar aplicações).

1. Abrir o centro de administração do Entra (entra.microsoft.com) e ir a **Identidade → Aplicações → Registos de aplicações → Novo registo**.
2. Preencher o registo:
   - **Nome**: `Controlo Orçamental RH`.
   - **Tipos de conta suportados**: *Apenas contas neste diretório organizacional*.
   - **URI de redirecionamento**: plataforma **Aplicação de página única (SPA)**, com o endereço exato da página no GitHub Pages, incluindo a barra final (por exemplo, `https://ferreirarmn.github.io/controlo-orcamental/`).
3. Em **Permissões de API → Adicionar uma permissão → Microsoft Graph → Permissões delegadas**, juntar `User.Read` e `Sites.Read.All`.
4. Se a organização não permitir que os utilizadores deem consentimento, carregar em **Conceder consentimento de administrador**.
5. Copiar o **ID da aplicação (cliente)** e o **ID do diretório (inquilino)** da página **Descrição geral**.

`Sites.Read.All` é uma permissão delegada: a app lê apenas o que o utilizador com sessão iniciada já consegue abrir no SharePoint.

## 3. Preencher o config.js

| Campo | O que é | Exemplo |
|---|---|---|
| `tenantId` | ID do diretório (inquilino) | `xxxxxxxx-…` |
| `clientId` | ID da aplicação (cliente) do registo acima | `xxxxxxxx-…` |
| `redirectUri` | Endereço da página; vazio usa o endereço atual | `''` |
| `sharepointHost` | Anfitrião do SharePoint | `blueandgreencorp.sharepoint.com` |
| `sitePath` | Caminho do site | `sites/RecursosHumanos` |
| `biblioteca` | Nome da biblioteca de documentos | `Documentos` |
| `pasta` | Pasta raiz dentro da biblioteca | `Controlo Orcamental` |
| `pastaUrl` | Alternativa: link de partilha da pasta raiz (substitui os 4 campos anteriores) | `''` |
| `sociedades` | Para cada sociedade do ficheiro de FTE, os universos onde o TT e as pessoas novas podem ser classificados | ver abaixo |

```js
sociedades: {
  HP: ['HP', 'DRS'],
  DR: ['DRS', 'West Cliffs'],
  CR: ['West Cliffs', 'DRS']
}
```

As pessoas que já constam da base de orçamento (folhas Orc_2027 e Real_2026) são sempre classificadas pelo NUF.

As linhas `TT …` da folha FTE são ligadas ao departamento do orçamento com o nome mais parecido, dentro dos universos da sociedade. Por exemplo, num ficheiro DR, `TT HSK RESORT` vai para a DRS e `TT HSK WC` para o West Cliffs.

## 4. Publicar no GitHub Pages

1. Criar um repositório (por exemplo, `controlo-orcamental`) e carregar todos os ficheiros desta pasta: `index.html`, `app.js`, `config.js`, a pasta `lib/` e este `LEIA-ME.md`.
2. Em **Settings → Pages**, escolher **Deploy from a branch**, ramo `main`, pasta `/ (root)`.
3. O endereço fica `https://<utilizador>.github.io/controlo-orcamental/`. Tem de ser igual ao URI de redirecionamento do registo.

Num repositório público, o código fica visível, mas não contém dados: os números só são lidos do SharePoint depois do login.

As bibliotecas (SheetJS, PptxGenJS e MSAL) estão na pasta `lib/`, para não depender de CDN externos na rede da empresa.

## 5. Mostrar dentro de uma página do SharePoint (opcional)

1. Em **Definições do site → Segurança do campo HTML**, permitir o domínio `github.io` (ou `<utilizador>.github.io`).
2. Na página do SharePoint, juntar a peça **Incorporar** com o endereço da app.

Dentro da página do SharePoint, o login abre numa janela pop-up; o browser tem de permitir pop-ups do SharePoint.

## 6. Utilização

- **Unidade**: cada subpasta da pasta raiz é uma unidade.
- **Mês**: os meses disponíveis são os dos ficheiros de FTE encontrados.
- **Mês, Acumulado e Estimativa de fecho**: as três visões. Na estimativa de fecho, os meses em falta seguem o orçamento ou o orçamento ajustado ao desvio acumulado de cada área.
- **Atualizar**: volta a ler a pasta. Só descarrega os ficheiros novos ou alterados.
- **Exportar Excel / Exportar PowerPoint**: gera os ficheiros de análise (mês, acumulado e estimativa de fecho) e descarrega-os para o computador.

## 7. Regras de cálculo

- **Orçamento**: custos próprios de cada linha da folha Orc_2027 (mais Outros_2027), antes das imputações entre universos e para fora da zona; FTE após absentismo.
- **Real**: CustoTotal da folha BASE das linhas imputadas ao mês, mais o trabalho temporário da folha FTE. Ficam fora os não recorrentes (banco de horas e indemnizações por caducidade, anulados contabilisticamente) e as comissões e gratificações.
- **Retroativos**: as linhas imputadas a meses anteriores não entram no mês; são indicadas à parte.
