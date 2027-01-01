// Configuration de l'application « Communication » de l'ASSDCA.
// Tant que clientId est vide, l'application fonctionne en MODE DÉMONSTRATION (données dans le navigateur).
window.APP_CONFIG = {
  // Annuaire Microsoft 365 de l'ASSDCA (Entra ID > Vue d'ensemble)
  tenantId: "f5b9fb83-9922-4855-92a2-fda22aeeb876",
  // Même inscription d'application que le suivi des projets (Entra ID > Inscriptions d'applications)
  clientId: "8f86bf1d-45cc-4bad-a587-dd7db05bd5e6",
  // Dossier SharePoint qui contient communication.json, les médias, les demandes et les justificatifs
  dossierUrl: "https://assdca76200.sharepoint.com/sites/intradoc/Documents%20partages/Forms/AllItems.aspx?id=%2Fsites%2Fintradoc%2FDocuments%20partages%2FDirection%20communication%2FApplication%20communication"
  ,
  // Identifiant de l'application Meta (developers.facebook.com) pour les statistiques Facebook et Instagram
  metaAppId: "1712658607057967"
  ,
  // Programme du relais Facebook et Instagram (identifiant public, sans secret)
  relaisAppId: "6b195da7-6179-4ea9-984a-8794fe46a607",
  // Administrateurs de secours : toujours administrateurs, même si la liste des personnes est modifiée
  // Suivi des projets : dossier des projets (même bibliothèque SharePoint) et adresse
  projetsDossier: "Direction Générale ASSDCA/Instances/Conseil d'administration/Projets ASSDCA/Projets",
  suiviUrl: "https://assdca-76.github.io/suivi-projets/",
  admins: ["morgan.jovelin@assdca.fr"]
};
