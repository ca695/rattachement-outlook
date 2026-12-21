/* Réglages du module « Rattacher au dossier » — à compléter avec les identifiants fournis par Secib */
window.RATTACHEMENT_CONFIG = {
  clientId: "A-COMPLETER-ID-APPLICATION",   // ID d'application (client) de l'application déclarée dans Microsoft Entra ID
  tenantId: "A-COMPLETER-ID-LOCATAIRE",     // ID de locataire (tenant) du cabinet
  rootFolder: "DOSSIERS CABINET",           // dossier OneDrive qui contient un dossier par affaire
  categories: ["1-Correspondances", "2-Procédures", "3-Nos pièces", "4-Pièces adverses", "5-Financier", "6-RPVA", "7-Jurisprudence"],
  datePrefix: true                          // préfixer les fichiers par la date du courriel (AAAA-MM-JJ)
};
