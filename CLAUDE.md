# Consignes pour Claude Code

## Signature des modifications (obligatoire)

Toutes les modifications de ce dépôt doivent être signées au nom de l'association.
Avant le premier commit de chaque session, exécuter :

```
git config user.name "ASSDCA"
git config user.email "contact@assdca.fr"
```

- Auteur et committer de chaque commit : `ASSDCA <contact@assdca.fr>`.
- Ne jamais utiliser une autre identité (ni « Claude », ni noreply@anthropic.com, ni un compte personnel).
- Ne pas ajouter de ligne `Co-Authored-By` ni d'autre mention d'attribution dans les messages de commit.
- Vérifier avant chaque push : `git log -1 --format='%an <%ae> / %cn <%ce>'` doit afficher deux fois `ASSDCA <contact@assdca.fr>`.

Raison : un contrôle de sécurité automatique vérifie que toutes les modifications des 8 derniers jours sont signées `ASSDCA <contact@assdca.fr>` ; toute autre signature déclenche une alerte grave.
