# Fonctionnalités prises en charge et garantie de préservation

Cette page est la liste écrite des fonctionnalités et la garantie de préservation que la [politique de stabilité](../../project/stability.md) demande à un produit avant qu'il soit déclaré stable. Elle couvre Word (`docx-core` et l'éditeur). Elle indique ce qui est modélisé et modifiable, ce qui est conservé à travers un enregistrement sans être compris, et ce qui est refusé, avec le diagnostic correspondant. Elle ne prétend pas que Word et cet éditeur mettent un document en page de la même façon, ni qu'un fichier enregistré est identique à celui que Word écrirait.

## Fonctionnement d'un enregistrement {#how-a-save-works}

Un fichier chargé avec `loadDocx` conserve son paquet d'origine. `save` rouvre ce paquet et ne modifie que les parties atteintes par les modifications :

- `word/document.xml` est analysé en DOM puis réécrit à partir de celui-ci. Le corps est corrigé bloc par bloc : un paragraphe, un tableau ou une section que le modèle n'a pas modifié conserve son XML source, et le balisage que le modèle ne contient pas à l'intérieur d'un bloc modifié (éléments inconnus, attributs d'extension, contenu alternatif `mc:`, signets, enveloppes de suivi des modifications) reste à sa place.
- Une partie n'est réécrite que lorsque le modèle a modifié ce qu'elle contient : une partie d'en-tête, de pied de page, de note de bas de page ou de fin de document, les commentaires et leurs parties de métadonnées étendues et d'identité, `word/numbering.xml`, les parties de styles pour les définitions de style modifiées et les styles latents, la partie de thème modifiée, `docProps/core.xml`, les indicateurs de `word/settings.xml` que l'éditeur gère, les parties de graphique et de SmartArt modifiées, et l'élément `customXml` lié d'un contrôle lié à des données modifié.
- `[Content_Types].xml` et les parties de relations ne changent que pour enregistrer une partie ou une relation ajoutée par l'enregistrement.
- Toute autre entrée est réécrite telle qu'elle a été lue : même nom, mêmes octets. L'enregistrement d'un modèle non modifié renvoie les octets d'origine.

Un paquet créé par l'éditeur (et non chargé) n'a aucune source à préserver : il est écrit à partir du modèle avec les styles par défaut intégrés.

## Conservé tel quel {#kept-verbatim}

Le test d'aller-retour [`preservation.test.ts`](../../../src/core/docx/preservation.test.ts) charge un paquet contenant ces éléments, modifie du texte, une cellule de tableau et les commentaires, enregistre, puis vérifie que chaque entrée que la modification ne possédait pas est identique octet pour octet (la liste des entrées est aussi inchangée, à part les parties de commentaires créées) :

| Conservé                                                                                                                                                                                                                        | Remarques                                                                                                                                                    |
| ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `customXml/*` : éléments, leurs propriétés et relations                                                                                                                                                                         | Réécrits uniquement pour un contrôle lié à des données modifié par l'utilisateur.                                                                            |
| `word/glossary/document.xml` et ses parties (blocs de construction)                                                                                                                                                             | Lu uniquement pour afficher le texte de substitution des contrôles de contenu.                                                                               |
| `word/vbaProject.bin` et le type de contenu avec macros                                                                                                                                                                         | Conservés, jamais exécutés. L'extension du fichier enregistré relève de l'hôte.                                                                              |
| `word/people.xml`                                                                                                                                                                                                               | Voir « Commentaires » ci-dessous.                                                                                                                            |
| `word/fontTable.xml` et polices intégrées (`word/fonts/*.odttf`)                                                                                                                                                                | Non utilisés pour le rendu ; conservés avec leurs relations.                                                                                                 |
| `word/settings.xml` (zoom, `w:extLst`, éléments de compatibilité et de protection)                                                                                                                                              | Seuls les indicateurs gérés par l'éditeur sont corrigés (suivi des modifications, en-têtes pair/impair, césure, ...).                                        |
| `word/theme/theme1.xml`, `word/webSettings.xml`, `docProps/custom.xml`, miniatures                                                                                                                                              | Le moteur enregistre les modifications du thème et conserve les autres parties.                                                                              |
| Images et autres médias qui ne sont pas remplacés                                                                                                                                                                               | Une image que l'utilisateur remplace reçoit une nouvelle partie.                                                                                             |
| Parties et relations inconnues de tout type                                                                                                                                                                                     | Tout ce que le paquet contient et dont l'éditeur n'a pas de lecteur.                                                                                         |
| Dans `document.xml` : `mc:AlternateContent`, listes d'extensions (`w:extLst`), balisage `w14:`/`w15:`, `w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`, signets, codes de champ, propriétés de série et de paragraphe inconnues | Dans les paragraphes et tableaux que l'utilisateur n'a pas restructurés. Les paragraphes modifiés conservent leurs enfants `w:pPr` et `w:rPr` non modélisés. |

## Commentaires {#comments}

Les modifications de commentaires corrigent les corps et les métadonnées d'origine à leurs cibles de relation. Un commentaire non modifié conserve ses paragraphes, sa mise en forme de série et son balisage inconnu. Les modifications de texte conservent les séries stylées qui subsistent. Le dernier identifiant de paragraphe et l'identifiant durable maintiennent alignées les réponses, les résolutions et les métadonnées de date UTC dans `commentsExtended.xml`, `commentsIds.xml` et `commentsExtensible.xml`. Les commentaires supprimés perdent leurs ancrages et leurs métadonnées ; les nouvelles réponses reçoivent des références dans la portée de leur parent. Les identifiants opaques de l'éditeur sont mis en correspondance avec des identifiants décimaux du paquet de façon cohérente avec leurs ancres dans le document. La partie des personnes reste telle quelle. Cela ne fournit pas de commandes de rédaction de commentaires en texte enrichi.

La couverture de non-régression utilise un fichier de test Word natif et mis en forme dans `comment-preservation.test.ts`. Des vérifications de réouverture et d'enregistrement avec Word 16 couvrent la résolution, la modification, la suppression et l'ajout de commentaires, y compris les réponses et les emplacements de parties non standard. Six adaptateurs de navigateur vérifient les ancrages des réponses enregistrées.

## Modélisé et modifiable {#modeled-and-editable}

Texte et mise en forme de caractères, mise en forme de paragraphes et styles (utilisation et modifications de la mise en forme par style), listes et définitions de numérotation, sections et mise en page, en-têtes, pieds de page et notes de bas de page, champs (résultats modifiables, Mettre à jour les champs), commentaires et suivi des modifications, contrôles de contenu et champs de formulaire, tableaux (ci-dessous), liens hypertextes et signets, images, formes simples et zones de texte, SmartArt, graphiques classiques et ChartEx admis, propriétés du document, et les restrictions de modification que lit Word (la protection des formulaires est appliquée ; les autres restrictions sont conservées mais non appliquées).

### Tableaux {#tables}

Les commandes de lignes et de colonnes, la fusion et le fractionnement, ainsi que la disposition des cellules fusionnées sont modifiés par le moteur de structure de tableau du cœur (`ooxml-core/docx`, `table-structure.ts`) et écrits par l'écrivain tenant compte des fusions (`write-table-structure.ts`). Le moteur suit Word : ses résultats pour l'insertion de ligne, l'insertion de colonne, la suppression de ligne, la suppression de colonne, la fusion et le fractionnement ont été relevés dans Word 16 sur de petits tableaux (`src/core/docx/__fixtures__/word-table-structure.json`, produit par `src/core/scripts/docx/table-structure-word-probe.ps1`), et un test vérifie chacun d'eux.

- Une ligne ou une cellule qui survit à une modification conserve son élément XML : les enfants `tblPr`, `trPr` et `tcPr` que le modèle ne contient pas, les attributs d'extension et les valeurs `w14:paraId` des lignes sont préservés. Seuls `tblGrid`, `gridSpan`, `vMerge`, `tcW`, les cellules créées par une modification, ainsi que les lignes ajoutées ou supprimées changent.
- Les nouvelles lignes copient la ligne dont elles sont issues (disposition des cellules, hauteur, répétition en tant qu'en-tête) ; les nouvelles cellules copient la mise en forme de la cellule voisine. La suppression de la première ligne d'une fusion verticale déplace la fusion vers la ligne suivante et vide son texte, comme le fait Word.
- Les tableaux imbriqués sont modifiés sur place : une modification du tableau interne ne change que le `w:tbl` interne.
- Les lignes peuvent commencer après le début de la grille ou se terminer avant sa fin (`gridBefore`, `gridAfter`, avec `wBefore`, `wAfter`). L’insertion et la suppression de lignes ou de colonnes suivent les positions de la grille. Une nouvelle colonne dans une zone vide élargit celle-ci. L’insertion ou la suppression de cellules avec décalage horizontal, ou la suppression d’une colonne qui ne couvre qu’une partie d’une cellule fusionnée (la cellule entière est supprimée), laissent des lignes incomplètes avec `gridAfter` et `wAfter`, comme dans Word 16.
- Distribuer les colonnes égalise les cellules de chaque ligne et reconstitue la grille à partir des nouveaux bords.
- Les anciennes fusions horizontales (`hMerge`) sont lues comme une seule cellule. Si le tableau est modifié, elles sont écrites avec `gridSpan` et le texte des cellules de continuation masquées est conservé. Dans un tableau non modifié, elles sont conservées à l’octet près.
- Le XML personnalisé (`w:customXml`) reste autour des lignes et des cellules qu’il contient ; les enveloppes devenues vides sont supprimées.
- Une modification de texte seul de n'importe quel tableau ne réécrit jamais sa structure.

Refusé (la commande est désactivée, et une modification du modèle que l'écrivain ne peut pas exprimer lève l'erreur ci-dessous). Chaque refus correspond à un tableau que Word transforme en quelque chose qu'une grille simple ne peut pas contenir :

| Modification                                                                                                                                                                                         | Raison                                                                                                                                                |
| ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------- |
| Insérer une colonne à gauche d'une cellule fusionnée (une cellule couvrant plusieurs colonnes), ou à travers elle                                                                                    | Word ajoute des lignes `gridAfter` et une nouvelle cellule aussi large que la cellule fusionnée.                                                      |
| Fractionner une cellule couvrant plusieurs colonnes en un nombre de colonnes différent, ou en plus de colonnes qu'elle n'en couvre lorsqu'elle en couvre plusieurs                                   | Word recalcule la grille du tableau. Le fractionnement en ses propres colonnes, et le fractionnement d'une cellule d'une seule colonne, fonctionnent. |
| Fractionner une fusion verticale en un nombre de lignes différent de sa hauteur                                                                                                                      | Word n'accepte que les diviseurs de la hauteur ; seule la défusion complète est implémentée.                                                          |
| Fusionner une plage avec une cellule qui déborde de celle-ci, ou avec des cellules contenant des tableaux imbriqués                                                                                  | Le résultat perdrait du contenu ou la forme de la fusion.                                                                                             |
| Toute modification structurelle d’un tableau avec des fusions de cellules suivies (`cellMerge`), des lignes plus larges que la grille ou des éléments non reconnus autour des lignes ou des cellules | L’avertissement au chargement en indique la raison. Le texte de ces cellules reste modifiable.                                                        |

`saveDocx` lève l'erreur `Cannot change the structure of a merged, nested, or complex table. The original DOCX package remains unchanged.` pour une modification de structure d'un tel tableau ; le paquet n'est pas modifié.

Les propriétés de tableau autres que les marges modifiées par la boîte de dialogue Propriétés du tableau (largeur, alignement, retrait, bordures, style, apparence) sont rendues et préservées, mais non modifiables par le modèle.

## Styles et thèmes {#styles-and-themes}

L'enregistrement met à jour les styles de paragraphe, de caractère, liés et de tableau ainsi que les paramètres des styles latents dans le paquet source. Les définitions de style conservées gardent leurs éléments enfants et extensions non modélisés. Le cœur écrit aussi les modifications des couleurs, des polices, de la combinaison de mise en forme et du mappage des couleurs du thème.

## Refusé avec un diagnostic {#refused-with-a-diagnostic}

L'enregistrement lève une erreur, qui nomme la raison et laisse le paquet source intact, lorsque le modèle :

- supprime le thème (`Removing a Word theme is unsupported.`) ;
- répète un identifiant de bloc ou de paragraphe (`Duplicate document block id` / `Duplicate document node id`) ;
- demande une image, un lien, une forme ou un graphique qui nécessite une relation que l'appelant ne peut pas allouer ;
- échoue à la validation du modèle (`assertValidDocumentModel`, par exemple un document sans section).

Le chargement est limité à 50 Mo par paquet, 5 000 entrées et 256 Mo décompressés (`DEFAULT_DOCX_LOAD_LIMITS`) ; un paquet qui dépasse une limite est rejeté avant la lecture de la moindre partie.

## Signalé au chargement, non modifié par un enregistrement {#reported-at-load-not-changed-by-a-save}

`model.warnings` liste les fonctionnalités qui se chargent sans se rendre ni se modifier comme dans Word, par exemple les modèles 3D (conservés avec leur image) et les objets Office incorporés (avec leur icône si elle est disponible), les champs `HYPERLINK` complexes (conservés comme codes de champ), les modifications suivies de structure de tableau (conservées dans le XML, non dans le modèle), les puces images et une partie de la numérotation liée au style, ainsi que les restrictions de modification conservées mais non appliquées.

Utilisez **Insertion > Modèles 3D** pour ajouter un GLB local autonome avec un aperçu statique et **Insertion > Objet** pour incorporer un DOCX, XLSX ou PPTX local sous forme d’icône. Le DOCX conserve les données d’origine. Word pour ordinateur permet de faire pivoter le modèle et d’activer l’objet. Le navigateur affiche l’aperçu ou un emplacement réservé, y compris pour les anciens objets OLE sans aperçu compatible.

## Limites connues de la garantie {#known-limits-of-the-guarantee}

- Dans les cas décrits ci-dessus, la structure n’est pas modifiable, mais le texte le reste.
- **La mise en page n'est pas une information préservée.** Les indications de saut de page mises en cache (`w:lastRenderedPageBreak`) dans les paragraphes modifiés sont supprimées ; Word les recalcule.
- Le contenu d'une partie pour laquelle l'éditeur n'a pas de lecteur est conservé, mais non validé. Une partie endommagée reste endommagée.
