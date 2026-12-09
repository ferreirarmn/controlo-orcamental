/* Configuração da app de controlo orçamental (preencher antes de publicar). Ver LEIA-ME.md. */
window.CONFIG = {
  // Entra ID (Azure AD): diretório (tenant) e registo da aplicação "Controlo Orçamental RH"
  tenantId: '3fbca4e7-1ecd-4c14-a323-4cbdfef6aea3',
  clientId: 'c2ff5c0f-0c18-46df-a7b1-c1dce6b26be4',
  // Endereço desta página (tem de ser igual ao URI de redirecionamento do registo). Vazio = endereço atual.
  redirectUri: '',

  // Pasta de controlo orçamental no SharePoint
  sharepointHost: 'blueandgreencorp.sharepoint.com',   // anfitrião do SharePoint
  sitePath: 'sites/GestodePessoas',                   // caminho do site (depois do anfitrião)
  biblioteca: 'Controlo Orcamental',                            // nome da biblioteca de documentos
  pasta: '',                        // pasta raiz dentro da biblioteca (uma subpasta por unidade)
  // Alternativa: link de partilha da pasta raiz (se preenchido, substitui os quatro campos acima)
  pastaUrl: '',

  // Sociedade do ficheiro de FTE (coluna ID_SOCIEDADE) → universos do orçamento onde o TT e as pessoas novas
  // podem ser classificados (por ordem de preferência). As pessoas já existentes são sempre classificadas pelo NUF.
  sociedades: {
    HP: ['HP', 'DRS'],
    DR: ['DRS', 'West Cliffs'],
    CR: ['West Cliffs', 'DRS']
  }
};
