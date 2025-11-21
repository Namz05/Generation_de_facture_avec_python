import pandas as pd
import os
from datetime import datetime
import uuid
from fpdf import FPDF
from num2words import num2words

CLIENTS_FILE = 'Clients.xlsx'
PRODUITS_FILE = 'Produits.xlsx'
CARTES_FILE = 'ReductionCartes.xlsx'
HISTORIQUE_FILE = 'HistoriqueFactures.xlsx'
FACTURES_DIR = 'factures/'

os.makedirs(FACTURES_DIR, exist_ok=True)

# Variables globales
globals().update({
    'clients': None,
    'produits': None,
    'cartes': None,
    'historique': None
})

def charger_tous():
    global clients, produits, cartes, historique
    clients = pd.read_excel(CLIENTS_FILE) if os.path.exists(CLIENTS_FILE) else pd.DataFrame(columns=['code_client', 'nom', 'contact', 'IFU'])
    produits = pd.read_excel(PRODUITS_FILE) if os.path.exists(PRODUITS_FILE) else pd.DataFrame(columns=['code_produit', 'libelle', 'prix_unitaire'])
    cartes = pd.read_excel(CARTES_FILE) if os.path.exists(CARTES_FILE) else pd.DataFrame(columns=['numero_carte', 'code_client', 'taux_reduction'])
    historique = pd.read_excel(HISTORIQUE_FILE) if os.path.exists(HISTORIQUE_FILE) else pd.DataFrame(columns=['numero_facture', 'date', 'code_client', 'nom_client', 'total_ttc'])

def sauvegarder_clients():
    clients.to_excel(CLIENTS_FILE, index=False)

def sauvegarder_produits():
    produits.to_excel(PRODUITS_FILE, index=False)

def sauvegarder_cartes():
    cartes.to_excel(CARTES_FILE, index=False)

def sauvegarder_historique():
    historique.to_excel(HISTORIQUE_FILE, index=False)


def valider_ifu(ifu):
    return isinstance(ifu, str) and len(ifu) == 13 and ifu.isdigit()

def ajouter_client():
    global clients
    print("\n--- AJOUT D'UN NOUVEAU CLIENT ---")
    if not clients.empty:
        dernier_num = max([int(code[1:]) for code in clients['code_client'] if code.startswith('C')])
        code_client = f"C{dernier_num + 1:03}"
    else:
        code_client = "C001"
    nom = input("Nom du client : ").strip()
    while not nom:
        print("Le nom ne peut pas être vide.")
        nom = input("Nom du client : ").strip()
    contact = input("Contact (téléphone) : ").strip()
    while not (contact.isdigit() and len(contact) == 9):
        print("Le contact doit être un numéro de 9 chiffres.")
        contact = input("Contact (téléphone) : ").strip()
    ifu = input("IFU (13 chiffres) : ").strip()
    while not valider_ifu(ifu):
        print("L'IFU doit contenir exactement 13 chiffres.")
        ifu = input("IFU (13 chiffres) : ").strip()
    if ifu in clients['IFU'].values:
        print("Cet IFU existe déjà.")
        return None
    nouveau_client = {
        'code_client': code_client,
        'nom': nom,
        'contact': contact,
        'IFU': ifu
    }
    clients = pd.concat([clients, pd.DataFrame([nouveau_client])], ignore_index=True)
    sauvegarder_clients()
    print(f"Client {nom} ajouté avec succès (Code: {code_client})")
    return nouveau_client

def selectionner_client():
    print("\n--- SÉLECTION DU CLIENT ---")
    print("1. Client existant")
    print("2. Nouveau client")
    while True:
        choix = input("Votre choix (1-2) : ").strip()
        if choix == "1":
            if clients.empty:
                print("Aucun client enregistré. Veuillez créer un nouveau client.")
                return ajouter_client()
            afficher_clients()
            code_client = input("Entrez le code du client : ").strip()
            client = clients[clients['code_client'] == code_client]
            if not client.empty:
                return client.iloc[0].to_dict()
            else:
                print("Code client introuvable.")
        elif choix == "2":
            return ajouter_client()
        else:
            print("Choix invalide. Veuillez entrer 1 ou 2.")

def selectionner_produits():
    print("\n--- SÉLECTION DES PRODUITS ---")
    afficher_produits()
    produits_selectionnes = []
    while True:
        code_produit = input("\nEntrez le code du produit (ou 'fin' pour terminer) : ").strip().upper()
        if code_produit.lower() == 'fin':
            if not produits_selectionnes:
                print("Vous devez sélectionner au moins un produit.")
                continue
            break
        produit = produits[produits['code_produit'] == code_produit]
        if produit.empty:
            print("Code produit introuvable.")
            continue
        try:
            quantite = int(input(f"Quantité pour {produit.iloc[0]['libelle']} : "))
            if quantite <= 0:
                print("La quantité doit être positive.")
                continue
        except ValueError:
            print("Veuillez entrer un nombre valide.")
            continue
        produit_info = produit.iloc[0]
        total_ligne = quantite * produit_info['prix_unitaire']
        produits_selectionnes.append({
            'code_produit': code_produit,
            'libelle': produit_info['libelle'],
            'prix_unitaire': produit_info['prix_unitaire'],
            'quantite': quantite,
            'total_ht': total_ligne
        })
        print(f"Produit ajouté : {produit_info['libelle']} ({quantite} × {produit_info['prix_unitaire']} = {total_ligne} F)")
    return produits_selectionnes

def calculer_totaux(produits_selectionnes, code_client):
    total_ht = sum(p['total_ht'] for p in produits_selectionnes)
    carte_client = cartes[cartes['code_client'] == code_client]
    taux_reduction = 0
    if not carte_client.empty:
        taux_reduction = carte_client.iloc[0]['taux_reduction']
    montant_reduction = (total_ht * taux_reduction) / 100
    total_ht_reduit = total_ht - montant_reduction
    tva = (total_ht_reduit * 18) / 100  # TVA 18%
    total_ttc = total_ht_reduit + tva
    return {
        'total_ht': total_ht,
        'taux_reduction': taux_reduction,
        'montant_reduction': montant_reduction,
        'total_ht_reduit': total_ht_reduit,
        'tva': tva,
        'total_ttc': total_ttc
    }

def verifier_et_ajouter_carte(code_client, total_ttc):
    global cartes
    carte_existante = cartes[cartes['code_client'] == code_client]
    if not carte_existante.empty:
        return
    taux_reduction = 0
    if total_ttc >= 500000:
        taux_reduction = 15
    elif total_ttc >= 300000:
        taux_reduction = 10
    elif total_ttc >= 100000:
        taux_reduction = 5
    if taux_reduction > 0:
        numero_carte = str(uuid.uuid4().int)[:10]
        nouvelle_carte = {
            'numero_carte': numero_carte,
            'code_client': code_client,
            'taux_reduction': taux_reduction
        }
        cartes = pd.concat([cartes, pd.DataFrame([nouvelle_carte])], ignore_index=True)
        sauvegarder_cartes()
        print(f"\n Félicitations ! Une carte de réduction de {taux_reduction}% a été créée pour ce client.")

def generer_facture_pdf(client, produits_selectionnes, totaux, numero_facture):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_font("Arial", "B", 14)
    pdf.cell(100, 10, "Groupe d'étudiants", ln=1)
    pdf.set_font("Arial", "", 10)
    pdf.cell(100, 6, "EHYSSE Noussiratou", ln=1)
    pdf.cell(100, 6, "ADJIBADE Housniyath", ln=1)
    pdf.cell(100, 6, "HOUETOHOSSOU Maureen", ln=1)
    pdf.cell(100, 6, "MESSOHOUNSOUNOU Caleb", ln=1)
    pdf.cell(100, 6, "AMOUZOU-ADOUN Nelson", ln=1)
    pdf.set_xy(130, 10)
    pdf.set_font("Arial", "", 10)
    pdf.cell(60, 6, f"Date d'émission : {datetime.now().strftime('%d/%m/%Y')}", ln=1)
    pdf.set_xy(10, 50)
    pdf.set_font("Arial", "B", 11)
    pdf.cell(0, 6, f"Client : {client['nom']}", ln=1)
    pdf.cell(0, 6, f"Contact : {client['contact']}", ln=1)
    pdf.cell(0, 6, f"IFU : {client['IFU']}", ln=1)
    pdf.cell(0, 6, "", ln=1)
    pdf.ln(5)
    pdf.set_font("Arial", "B", 14)
    pdf.cell(0, 10, f"FACTURE n° {numero_facture:06}", ln=1, align="C")
    pdf.set_font("Arial", "B", 10)
    headers = ["N°", "Code Produit", "Libellé", "P.U.", "Qté", "Total HT"]
    col_widths = [15, 30, 60, 25, 20, 30]
    for i, header in enumerate(headers):
        pdf.cell(col_widths[i], 8, header, 1, 0, 'C')
    pdf.ln()
    pdf.set_font("Arial", "", 9)
    for i, produit in enumerate(produits_selectionnes, 1):
        pdf.cell(col_widths[0], 8, str(i), 1, 0, 'C')
        pdf.cell(col_widths[1], 8, produit['code_produit'], 1, 0, 'C')
        pdf.cell(col_widths[2], 8, produit['libelle'][:25], 1, 0, 'L')
        pdf.cell(col_widths[3], 8, f"{produit['prix_unitaire']:.0f}", 1, 0, 'R')
        pdf.cell(col_widths[4], 8, str(produit['quantite']), 1, 0, 'C')
        pdf.cell(col_widths[5], 8, f"{produit['total_ht']:.0f}", 1, 0, 'R')
        pdf.ln()
    pdf.ln(5)
    resume_x = 120
    pdf.set_xy(resume_x, pdf.get_y())
    pdf.set_font("Arial", "", 10)
    pdf.cell(40, 6, "Total HT :", 0, 0, 'L')
    pdf.cell(30, 6, f"{totaux['total_ht']:.0f} F", 0, 1, 'R')
    if totaux['taux_reduction'] > 0:
        pdf.cell(40, 6, f"Remise ({totaux['taux_reduction']}%) :", 0, 0, 'L')
        pdf.cell(30, 6, f"{totaux['montant_reduction']:.0f} F", 0, 1, 'R')
        pdf.cell(40, 6, "Total HT remisé :", 0, 0, 'L')
        pdf.cell(30, 6, f"{totaux['total_ht_reduit']:.0f} F", 0, 1, 'R')
    pdf.cell(40, 6, "TVA (18%) :", 0, 0, 'L')
    pdf.cell(30, 6, f"{totaux['tva']:.0f} F", 0, 1, 'R')
    pdf.set_font("Arial", "B", 12)
    pdf.cell(40, 8, "Total TTC :", 0, 0, 'L')
    pdf.cell(30, 8, f"{totaux['total_ttc']:.0f} F", 0, 1, 'R')
    pdf.ln(10)
    pdf.set_font("Arial", "", 10)
    try:
        total_en_lettres = num2words(int(totaux['total_ttc']), lang='fr') + " francs CFA"
    except:
        total_en_lettres = f"{totaux['total_ttc']:.0f} francs CFA"
    pdf.cell(0, 6, f"Arrêtée, la présente facture à la somme de : {total_en_lettres}", ln=1)
    nom_fichier = f"{FACTURES_DIR}facture_{numero_facture:06}.pdf"
    pdf.output(nom_fichier)
    return nom_fichier

def enregistrer_historique(numero_facture, client, totaux):
    global historique
    nouvelle_facture = {
        'numero_facture': numero_facture,
        'date': datetime.now().strftime('%d/%m/%Y'),
        'code_client': client['code_client'],
        'nom_client': client['nom'],
        'total_ttc': totaux['total_ttc']
    }
    historique = pd.concat([historique, pd.DataFrame([nouvelle_facture])], ignore_index=True)
    sauvegarder_historique()

def generer_facture():
    print("\n=== GÉNÉRATION DE FACTURE ===")
    client = selectionner_client()
    if client is None:
        print("Erreur lors de la sélection du client.")
        return
    produits_selectionnes = selectionner_produits()
    if not produits_selectionnes:
        print("Aucun produit sélectionné.")
        return
    totaux = calculer_totaux(produits_selectionnes, client['code_client'])
    if not historique.empty:
        numero_facture = historique['numero_facture'].max() + 1
    else:
        numero_facture = 1
    nom_fichier = generer_facture_pdf(client, produits_selectionnes, totaux, numero_facture)
    enregistrer_historique(numero_facture, client, totaux)
    verifier_et_ajouter_carte(client['code_client'], totaux['total_ttc'])
    print(f"\n Facture générée avec succès : {nom_fichier}")
    print(f"Numéro de facture : {numero_facture:06}")
    print(f"Total TTC : {totaux['total_ttc']:.0f} F")

def ajouter_produit():
    global produits
    print("\n=== AJOUT D'UN NOUVEAU PRODUIT ===")
    if not produits.empty:
        dernier_num = max([int(code[1:]) for code in produits['code_produit'] if code.startswith('P')])
        code_produit = f"P{dernier_num + 1:03}"
    else:
        code_produit = "P001"
    libelle = input("Libellé du produit : ").strip()
    while not libelle:
        print("Le libellé ne peut pas être vide.")
        libelle = input("Libellé du produit : ").strip()
    if libelle.lower() in [p.lower() for p in produits['libelle']]:
        print("Ce libellé existe déjà.")
        return
    while True:
        try:
            prix_unitaire = float(input("Prix unitaire (en F) : "))
            if prix_unitaire <= 0:
                print("Le prix doit être positif.")
                continue
            break
        except ValueError:
            print("Veuillez entrer un nombre valide.")
    nouveau_produit = {
        'code_produit': code_produit,
        'libelle': libelle,
        'prix_unitaire': prix_unitaire
    }
    produits = pd.concat([produits, pd.DataFrame([nouveau_produit])], ignore_index=True)
    sauvegarder_produits()
    print(f"Produit {libelle} ajouté avec succès (Code: {code_produit})")

def afficher_statistiques():
    print("\n=== STATISTIQUES DE VENTES ===")
    if historique.empty:
        print("Aucune facture enregistrée.")
        return
    
    nb_factures = len(historique)
    print(f"Nombre de factures : {nb_factures}")
    
    print("\nTotal des ventes par client :")
    total_par_client = historique.groupby('nom_client')["total_ttc"].sum()
    for client, total in total_par_client.items():
        print(f"- {client} : {total:.0f} F")
    
    if 'produits' in historique.columns:
        
        from collections import Counter
        all_produits = []
        for p in historique['produits'].dropna():
            if isinstance(p, str):
                
                all_produits.extend([x.strip() for x in p.split(',')])
            elif isinstance(p, list):
                all_produits.extend(p)
        if all_produits:
            produit_plus_vendu = Counter(all_produits).most_common(1)[0][0]
            print(f"\nProduit le plus vendu : {produit_plus_vendu}")
        else:
            print("\nProduit le plus vendu : Donnée indisponible (aucun détail produit)")
    else:
        print("\nProduit le plus vendu : Donnée indisponible (détail produit non enregistré)")

def afficher_historique():
    print("\n=== HISTORIQUE DES FACTURES ===")
    if historique.empty:
        print("Aucune facture enregistrée.")
        return
    print(historique.to_string(index=False))

def afficher_clients():
        clients = pd.read_excel("Clients.xlsx")
        print("\n===Liste des clients===")
        print(clients.to_string(index=False))

  
def afficher_produits():
        produits = pd.read_excel("Produits.xlsx")
        print("\n===Listes des produits===")
        print(produits.to_string(index=False))

     
def afficher_cartes():
    cartes = pd.read_excel("CartesReduction.xlsx")
    print("\n=== Listes des reductions de cartes ===")
    if cartes.empty:
        print("Aucune carte enregistree")
    else:
        print(cartes.to_string(index=False))
        
       
def consulter_fichier():
          while True:
                 print("\n---Consulter un fichier ---")
                 print("a.Afficher les clients")
                 print("b.Afficher les produits")
                 print("c.Afficher les cartes de réduction")
                 print("d.Retour")
                 choix = input("Votre choix:").lower()
                 if choix == "a":
                        afficher_clients()
                 elif choix == "b":
                        afficher_produits()
                 elif choix == "c":
                        afficher_cartes()
                 elif choix == "d":
                        break
                 else:
                        print("Choix invalide.")


def menu_principal():
    charger_tous()
    while True:
        print("\n========== MENU PRINCIPAL ==========")
        print("1. Consulter un fichier")
        print("2. Générer une facture")
        print("3. Ajouter un produit")
        print("4. Statistiques")
        print("5. Historique")
        print("6. Quitter")
        choix = input("Entrez votre choix : ")
        if choix == "1":
            consulter_fichier()
        elif choix == "2":
            generer_facture()
        elif choix == "3":
            ajouter_produit()
        elif choix == "4":
            afficher_statistiques()
        elif choix == "5":
            afficher_historique()
        elif choix == "6":
            print("Fermeture de l'application")
            break
        else:
            print("Choix invalide")

if __name__ == "__main__":
    menu_principal() 