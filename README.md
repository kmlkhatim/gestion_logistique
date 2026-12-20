# Gestion Logistique — WMS + ERP sous MS Access

Système de pilotage logistique intégré, conçu sous **Microsoft Access** et **Excel**, pour digitaliser le cycle complet : approvisionnement, stockage, préparation de commandes et distribution.

Projet personnel réalisé par **Kamal KHATIM** — Spécialiste Senior en Opérations, Logistique et Systèmes d'Information (14 ans d'expérience), 2024–2026.

> Je travaille sur ce projet personnel depuis 2024 et jusqu'en 2026. Les modules ci-dessous sont terminés ; les suivants sont en cours de développement.

---

## Objectif

Transformer une base de données en véritable outil de pilotage : savoir à tout moment **où se trouve chaque article, en quelle quantité, qui l'a préparé et vers où il part**.

| Maillon | Ce que couvre le système |
|---|---|
| Amont | Fournisseurs, réapprovisionnement, validation de réception |
| Stockage | Entrepôts, zones, secteurs, emplacements (bins), seuils min/max |
| Aval | Préparation de commandes, chargement camions, distribution par région |

## Modules réalisés

1. **Gestion des Articles** — `frm_Articles` + sous-formulaire des emplacements (stock mini, maxi, dernière mise à jour), avec recherche par code ou nom
2. **Gestion des Entrepôts** — `frm_Warehouses` → `frm_Bin_Detail` → `frm_Add_Article_To_Bin` (hiérarchie Entrepôt → Bin → Article, taux d'occupation par bin)
3. **Préparation de commandes** — `frm_Order_Preparation` + observations (écarts de stock, articles manquants) avec statuts colorés
4. **Distribution** — `frm_Distribution` + lignes de distribution par région et destination
5. **Réapprovisionnement** — `frm_Restocking` (saisie) et `frm_Restocking_Validation` (validation qui met à jour le stock avec transaction)

## Quelques chiffres (jeu de données de démonstration)

| Élément | Volume |
|---|---|
| Articles | 3 443 |
| Emplacements de stockage (bins) | 480 |
| Affectations bin / article | 5 015 |
| Commandes | 1 000 |
| Préparations | 966 |
| Distributions | 955 |
| Réapprovisionnements | 400 |
| Fournisseurs / Clients | 60 / 250 |
| Entrepôts / Régions | 4 / 8 |

## Structure du dépôt

```
.
├── Logistics_Management_database.accdb   # Base Access (formulaires, requêtes, VBA)
├── Données_Excel/                        # Les 23 tables au format .xlsx
├── imgs/                                 # Icônes utilisées dans les formulaires
├── docs/                                 # Captures d'écran et présentation (PDF)
└── README.md
```

## Modèle de données (extrait)

- `tb_Warehouses` → `tb_Storage_Bin` → `tb_Bin_Article` ← `tb_Articles`
- `tb_Zones` → `tb_Zone_sectors` → `tb_Storage_Bin`
- `tb_Orders` → `tb_Order_Preparation` → `tb_Observations`
- `tb_Truck_Laoding` → `tb_Distribution` → `tb_Distribution_Line`
- `tb_Supplier` → `tb_Restocking` → `tb_Restocking_Line`

## Points techniques notables

- Formulaires / sous-formulaires liés par clés étrangères, avec boutons contextuels (Nouveau, Enregistrer, Supprimer, navigation) codés en **VBA** avec gestion d'erreurs
- Mise en forme conditionnelle des statuts (Pending / In Progress / Completed / Cancelled)
- Requêtes de jointure pour afficher les noms (région, fournisseur, secteur) au lieu des identifiants
- Validation de réapprovisionnement en **transaction** (`BeginTrans` / `CommitTrans` / `Rollback`) pour éviter les doubles mises à jour de stock

## Utilisation

1. Cloner le dépôt ou télécharger le `.accdb`
2. Ouvrir avec Microsoft Access (version 2016 ou supérieure recommandée)
3. Activer le contenu (macros) à l'ouverture
4. Lancer les formulaires depuis le volet de navigation

## En cours de développement

- Module chargement camions
- Tableaux de bord (stock critique, taux d'occupation, délais de préparation)
- Rapports PDF pour les distributions

## Données

Les données fournies sont **fictives**, générées à des fins de démonstration. Toute ressemblance avec des entreprises ou personnes réelles est fortuite.

## Contact

Kamal KHATIM — Tétouan / Martil, Maroc
LinkedIn : https://www.linkedin.com/in/kmlkhatim/

#MSAccess #WMS #SupplyChain #Logistique #VBA
