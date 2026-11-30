import openpyxl
import sys
import json
import subprocess
import os
import pandas as pd
import zipfile

def ensure_real_excel(input_path):
    """
    Vérifie si un fichier Excel est un vrai .xlsx (ZIP) ou un faux .xls/.xlsx texte.
    Si c'est un texte tabulé, il le convertit proprement en .xlsx.
    """
    # Génération automatique du nom de sortie (.xlsx)
    base, ext = os.path.splitext(input_path)
    output_path = base + "_converted.xlsx"

    # 1️⃣ Si un .xlsx déjà valide existe, on ne fait rien
    if os.path.exists(output_path):
        print(f"✅ Fichier déjà converti : {output_path}")
        return output_path

    # 2️⃣ Vérifier si le fichier est un vrai Excel (ZIP)
    if zipfile.is_zipfile(input_path):
        print(f"✅ {input_path} est déjà un vrai fichier Excel (.xlsx). Aucune conversion nécessaire.")
        return input_path

    # 3️⃣ Si c’est un faux Excel (texte tabulé ou CSV), on tente de le lire
    print(f"⚠️ {input_path} n'est pas un vrai Excel. Tentative de conversion...")

    try:
        # Essayer avec tabulation (souvent le cas dans les exports français)
        df = pd.read_csv(input_path, sep='\t', encoding='latin1', engine='python')
    except Exception:
        try:
            # Si tabulation échoue, tenter le point-virgule
            df = pd.read_csv(input_path, sep=';', encoding='latin1', engine='python')
        except Exception as e:
            raise ValueError(f"❌ Impossible de lire {input_path} : {e}")

    # 4️⃣ Sauvegarde en vrai fichier Excel
    df.to_excel(output_path, index=False)
    print(f"✅ Conversion réussie → {output_path}")
    os.remove(input_path)
    return output_path

# Numéro du dossier client (argument de la ligne de commande)
client = sys.argv[1]
erreur = ""          # remarques facultatives (affichées, non bloquantes)
bloquage = []         # erreurs bloquantes : l'utilisateur doit corriger avant de continuer

pathN = ensure_real_excel('/home/AthenaBidias/balances/BalanceN_'+str(client)+'.xlsx')
pathN1 = ensure_real_excel('/home/AthenaBidias/balances/BalanceN-1_'+str(client)+'.xlsx')
bb = openpyxl.load_workbook(pathN)
bb2 = openpyxl.load_workbook(pathN1)
bs = bb.active
bs2 = bb2.active

# Les cellules de montants vides ou texte deviennent 0
def ajouter_des_0(page, start, lignes):
    for i in range(start,lignes+1):
        for j in ['C','D','E','F','G','H']:
            try:
                int(page[j+str(i)].value)
            except:
                page[j+str(i)] = 0

# Première ligne dont la colonne A est un numéro de compte (saute les en-têtes)
def debut(page,lignes):
    for i in range(1,lignes):
        try :
            int(page['A' + str(i)].value)
        except:
            continue
        return i

lignes1 = bs.max_row
lignes2 = bs2.max_row
deb1 = debut(bs,lignes1)
deb2 = debut(bs2,lignes2)

# Vérifie l'équilibre débit/crédit : ouverture (C/D) puis clôture (G/H)
def verification(page,debut, lignes):
    debit1 = 0
    credit1 = 0
    debit2 = 0
    credit2 = 0
    for i in range(debut,lignes+1):
        debit1 += int(page['C' + str(i)].value)
        credit1 += int(page['D' + str(i)].value)
        debit2 += int(page['G' + str(i)].value)
        credit2 += int(page['H' + str(i)].value)

    # On teste d'abord la clôture (bloquante) pour qu'un déséquilibre d'ouverture ne la masque pas
    if debit2 != credit2:
        return "erreur solde2"
    if debit1 != credit1:
        return "erreur solde1"
    return True



# Supprime les lignes dont le numéro de compte est invalide (ex. ligne TOTAL) et sauvegarde
def verif_compte(page,wb,path,debut,lignes):
    for i in range(lignes,debut-1,-1):
        compte = str(page['A' + str(i)].value)
        try:
            int(compte[0:2])
        except:
            bloquage.append(f"le compte {compte} est invalide si vous continuez les lignes similaires seront effacées ...")
            page.delete_rows(i)
    wb.save(path)
    wb.close()


verif_compte(bs,bb,pathN,deb1,lignes1)
verif_compte(bs2,bb2,pathN1,deb2,lignes2)
wb = openpyxl.load_workbook(pathN)
wb2 = openpyxl.load_workbook(pathN1)
ws=wb.active
ws2=wb2.active
lignes1 = ws.max_row
lignes2 = ws2.max_row
deb1 = debut(ws,lignes1)
deb2 = debut(ws2,lignes2)

ajouter_des_0(ws,deb1,lignes1)
ajouter_des_0(ws2,deb2, lignes2)
verifN1 = verification(ws,deb1,lignes1)
verifN2 = verification(ws2,deb2, lignes2)


# verifN1 = balance N, verifN2 = balance N-1
# (les anciens tests cherchaient « erreur debit1 », un texte que verification() ne renvoie jamais)
if verifN1 == "erreur solde1":
    erreur += "Les soldes d'ouverture de la balance N sont déséquilibrés\n"
elif verifN1 == "erreur solde2":
    bloquage.append("La balance N est déséquilibrée")
else :
    print("Balance N equilibrée")

if verifN2 == "erreur solde1":
    erreur += "Les soldes d'ouverture de la balance N-1 sont déséquilibrés\n"
elif verifN2 == "erreur solde2":
    bloquage.append("La balance N-1 est déséquilibrée")
else :
    print("Balance N-1 equilibrée")

print(deb1)

def verification_syscohada(page,debut, lignes):
    global erreur, bloquage
    for i in range(debut,lignes+1):
        compte = str(page['A' + str(i)].value)
        try:
            int(compte[0:2])
        except:
            bloquage.append(f"le compte {compte} est invalide si vous continuz les lignes similaires seront effacées ...")
            print(f"le compte {compte} est invalide")
            page.delete_rows(i)
        match compte[0:1]:
            case '1':
                match compte[0:2]:
                    case '10':
                        match compte[0:3]:
                            case '101':
                                if compte[0:4] not in ['1011','1012','1013','1014','1018']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '102':
                                if compte[0:4] not in ['1021', '1022', '1028']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '103':
                                continue
                            case '104':
                                if compte[0:4] not in ['1041', '1042', '1043', '1047', '1048']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '105':
                                if compte[0:4] not in ['1051', '1052', '1053', '1054', '1058']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '106':
                                if compte[0:4] not in ['1061', '1062']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '109':
                                continue

                    case '11':
                        match compte[0:3]:
                            case '111':
                                continue
                            case '112':
                                continue
                            case '113':
                                if compte[0:4] not in ['1131', '1132', '1133', '1134', '1138']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '118':
                                if compte[0:4] not in ['1181', '1188']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification obligatoire \n"]

                    case '12':
                        match compte[0:3]:
                            case '121':
                                if int(page['C' + str(i)].value) - int(page['D' + str(i)].value) > 0 :
                                    erreur += compte + " anormalement debiteur , modification facultative \n "
                            case '129':
                                if compte[0:4] not in ['1291', '1292']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative"
                                if int(page['C' + str(i)].value) - int(page['D' + str(i)].value) < 0 :
                                    erreur += compte + " anormalement crediteur , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '13':
                        match compte[0:3]:
                            case '130':
                                if compte[0:4] not in ['1301', '1309']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '131'|'132'|'133'|'134'|'135'|'136'|'137'|'139':
                                continue
                            case '138':
                                if compte[0:4] not in ['1381', '1382', '1383', '1384']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '14':
                        match compte[0:3]:
                            case '141':
                                if compte[0:4] == '1419':
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '148':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '15':
                        match compte[0:3]:
                            case '153':
                                if compte[0:4] not in ['1531', '1532']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '151' | '152' | '154' | '157' | '158' :
                                continue
                            case '155':
                                if compte[0:4] != "1551":
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '156':
                                if compte[0:4] not in ['1561', '1562']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '16':
                        match compte[0:3]:
                            case '161':
                                if compte[0:4] not in ['1611', '1612','1613','1618']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '162' | '163' | '164':
                                continue
                            case '165':
                                if compte[0:4] not in ['1651','1652']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '166':
                                if compte[0:4]  in ['1666' ,'1669']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '167':
                                if compte[0:4] not in ['1671','1672','1673','1674']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '168':
                                if compte[0:4] in ['1687','1688','1689']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '17':
                        match compte[0:3]:
                            case '176':
                                if compte[0:4] not in ['1762', '1763','1764','1768']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '172' | '173' | '174' | '178':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '18':
                        match compte[0:3]:
                            case '181':
                                if compte[0:4] not in ['1811', '1812']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '182' | '183' | '184' | '185' | '186'|'187'|'188':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '19':
                        match compte[0:3]:
                            case '196':
                                if compte[0:4] not in ['1961', '1962']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '191' | '192' | '193' | '194' | '195'|'197':
                                continue
                            case '198':
                                if compte[0:4] not in ['1981', '1983','1984','1985','1988']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
            case '2':
                match compte[0:2]:
                    case '21':
                        match compte[0:3]:
                            case '212':
                                if compte[0:4] not in ['2121', '2122','2123','2128']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '211' | '214' | '215' | '216' | '217':
                                continue
                            case '213':
                                if compte[0:4] not in ['2131', '2132']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '218':
                                if compte[0:4] not in ['2181', '2182', '2183','2184','2188']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '219':
                                if compte[0:4] not in ['2191', '2193', '2198']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '22':
                        match compte[0:3]:
                            case '221':
                                if compte[0:4] not in ['2211', '2212', '2218']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '222':
                                if compte[0:4] not in ['2221', '2228']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '223':
                                if compte[0:4] not in ['2231', '2232', '2234', '2235', '2238']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '224':
                                if compte[0:4] not in ['2241', '2245', '2248']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '225':
                                if compte[0:4] not in ['2251']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '226':
                                if compte[0:4] not in ['2261']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '227':
                                continue
                            case '228':
                                if compte[0:4] not in ['2281', '2285', '2286','2288']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '229':
                                if compte[0:4] not in ['2291', '2292', '2295','2298']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '23':
                        match compte[0:3]:
                            case '231':
                                if compte[0:4] not in ['2311', '2312', '2313','2314','2315','2316']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '232':
                                if compte[0:4] not in ['2321', '2322','2323','2324','2325','2326']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '233':
                                if compte[0:4] not in ['2331', '2332','2333', '2334', '2335', '2338']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '234':
                                if compte[0:4] not in ['2341', '2342', '2343','2344','2345']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '235':
                                if compte[0:4] not in ['2351','2358']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '237'|'238':
                                continue
                            case '239':
                                if compte[0:4] not in ['2391', '2392','2393','2394', '2395', '2398']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '24':
                        match compte[0:3]:
                            case '241':
                                if compte[0:4] not in ['2411', '2412', '2413', '2414', '2416']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '242':
                                if compte[0:4] not in ['2421', '2422','2426']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '244':
                                if compte[0:4] in ['2448', '2449']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '245':
                                if compte[0:4] in ['2459']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '243':
                                continue
                            case '246':
                                if compte[0:4] not in ['2461', '2462', '2463','2465','2468']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '247':
                                if compte[0:4] not in ['2471', '2472', '2478']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '248':
                                if compte[0:4] not in ['2481', '2488']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '249':
                                if compte[0:4] == '2499':
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '25':
                        match compte[0:3]:
                            case '251'|'252':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '26':
                        match compte[0:3]:
                            case '261' | '262' | '263' | '265' | '266' | '268':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '27':
                        match compte[0:3]:
                            case '271':
                                if compte[0:4] not in ['2711', '2712', '2713', '2714', '2718']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '272':
                                if compte[0:4] not in ['2721', '2722', '2728']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '274':
                                if compte[0:4] in ['2747', '2749']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '275':
                                if compte[0:4] in ['2759']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '273':
                                if compte[0:4] not in ['2731', '2733', '2734','2738']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '276':
                                if compte[0:4] in ['2769']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '277':
                                if compte[0:4] not in ['2771', '2772', '2773','2774']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '278':
                                if compte[0:4] not in ['2781','2782','2784','2785', '2788']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '28':
                        match compte[0:3]:
                            case '281':
                                if compte[0:4] in ['2818']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '282':
                                if compte[0:4] not in ['2824']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '283':
                                if compte[0:4] in ['2836', '2839']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case '284':
                                if compte[0:4] in ['2849']:
                                    erreur += compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire" + " , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '29':
                        match compte[0:3]:
                            case '291' | '292' | '294' :
                                continue
                            case '293':
                                if compte[0:4] in ['2936']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '295':
                                if compte[0:4] not in ['2951','2952']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '296':
                                if compte[0:4] not in ['2961','2962','2963','2965','2966','2968']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '297':
                                if compte[0:4]  in ['2976','2979']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case _:
                        bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
            case '3':
                match compte[0:2]:
                    case '31':
                        match compte[0:3]:
                            case '318':
                                continue
                            case '311':
                                if compte[0:4] not in ['3111','3112']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '312':
                                if compte[0:4] not in ['3121', '3122']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '313':
                                if compte[0:4] not in ['3131', '3132']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '32':
                        match compte[0:3]:
                            case '321'|'322'|'323':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '33':
                        match compte[0:3]:
                            case '331'|'332'|'333'|'334'|'338':
                                continue
                            case '335':
                                if compte[0:4] not in ['3351', '3352','3353','3358']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '34':
                        match compte[0:3]:
                            case '341':
                                if compte[0:4] not in ['3411', '3412']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '342':
                                if compte[0:4] not in ['3421', '3422']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '343':
                                if compte[0:4] not in ['3431', '3432']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '344':
                                if compte[0:4] not in ['3441', '3442']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '345':
                                if compte[0:4] not in ['3451', '3452']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '35':
                        match compte[0:3]:
                            case '351':
                                if compte[0:4] not in ['3511', '3512']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '352':
                                if compte[0:4] not in ['3521', '3522']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '36':
                        match compte[0:3]:
                            case '361'|'362':
                               continue
                            case '363':
                                if compte[0:4] not in ['3631', '3632','3638']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '37':
                        match compte[0:3]:
                            case '371':
                                if compte[0:4] not in ['3711', '3712']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '372':
                                if compte[0:4] not in ['3721', '3722','3723']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '373':
                                if compte[0:4] not in ['3731', '3732','3738']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '38':
                        match compte[0:3]:
                            case '381' | '382'|'383'|'386'|'387'|'388':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '39':
                        match compte[0:3]:
                            case '391' | '392' | '393' | '394' | '395' | '396'|'397'|'398':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case _:
                        bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

            case '4':
                match compte[0:2]:
                    case '40':
                        match compte[0:3]:
                            case '401':
                                if compte[0:4] not in ['4011', '4012','4013','4016','4017']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '402':
                                if compte[0:4] not in ['4021', '4022','4023']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '404':
                                if compte[0:4] not in ['4041', '4042','4046','4047']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '408':
                                if compte[0:4] not in ['4081', '4082','4083','4086']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '409':
                                if int(page['D' + str(i)].value) - int(page['C' + str(i)].value) > 0 or int(page['H' + str(i)].value) - int(page['G' + str(i)].value) > 0:
                                    erreur += compte + " : Solde anormalement crediteur, modification facultative "
                                if compte[0:4] not in ['4091', '4092','4093', '4094','4098']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"

                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '41':
                        match compte[0:3]:
                            case '411':
                                if compte[0:4] in ['41110','4113', '4119']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '412':
                                if compte[0:4] not in ['4121', '4122','4124']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '413':
                                if compte[0:4] not in ['4131', '4132','4133','4138']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '414':
                                if compte[0:4] not in ['4141', '4142','4146','4147']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '415':
                                continue
                            case '416':
                                if compte[0:4] not in ['4161', '4162']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '418':
                                if compte[0:4] not in ['4181', '4186']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '419':
                                if int(page['D' + str(i)].value) - int(page['C' + str(i)].value) < 0 or int(page['H' + str(i)].value) - int(page['G' + str(i)].value) < 0:
                                    erreur += compte + " : Solde anormalement debiteur, modification facultative "
                                if compte[0:4] not in ['4191', '4192','4194','4198']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"

                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '42':
                        match compte[0:3]:
                            case '421':
                                if compte[0:4] not in ['4211', '4212','4213']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '423':
                                if compte[0:4] not in ['4231', '4232', '4233']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '424':
                                if compte[0:4] not in ['4241', '4242', '4245', '4248']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '425':
                                if compte[0:4] not in ['4251', '4252', '4258']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '422'|'427':
                                continue
                            case '426':
                                if compte[0:4] not in ['4261', '4264']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '428':
                                if compte[0:4] not in ['4281', '4286','4287']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '43':
                        match compte[0:3]:
                            case '431':
                                if compte[0:4] not in ['4311', '4312', '4313','4314','4318']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '432' :
                                continue
                            case '433':
                                if compte[0:4] not in ['4331', '4332', '4333']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '438':
                                if compte[0:4] not in ['4381', '4382', '4386', '4387']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '44':
                        match compte[0:3]:
                            case '442':
                                if compte[0:4] in ['4420', '4425', '4427', '4429']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '441'|'446':
                                continue
                            case '443':
                                if compte[0:4] not in ['4431', '4432', '4433','4434','4435']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '444':
                                if compte[0:4] not in ['4441', '4449']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '445':
                                if compte[0:4] not in ['4451', '4452','4453','4454','4455','4456']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '447':
                                if compte[0:4] not in ['4471','4472','4473','4474','4478']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '448':
                                if compte[0:4] not in ['4486', '4487']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '449':
                                if compte[0:4] in ['4490', '4498']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '45':
                        match compte[0:3]:
                            case '458':
                                if compte[0:4] not in ['4581', '4582']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '451' | '452':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '46':
                        match compte[0:3]:
                            case '461':
                                if compte[0:4] in ['4610']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '462':
                                if compte[0:4] not in ['4621','4626']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '463':
                                if compte[0:4] not in ['4631', '4636']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '465' | '466'|'467':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '47':
                        match compte[0:3]:
                            case '471':
                                if compte[0:4] in ['4710','4714']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '472':
                                if compte[0:4] not in ['4721', '4726']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '473':
                                if compte[0:4] not in ['4731', '4732','4733','4734','4739']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '476' | '477':
                                continue
                            case '474':
                                if compte[0:4] not in ['4746', '4747']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '475':
                                if compte[0:4] not in ['4751', '4752']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '478':
                                if compte[0:4] in ['4785', '4787','4789','4780']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '479':
                                if compte[0:4] in ['4790', '4795','4796','4798']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '48':
                        match compte[0:3]:
                            case '481':
                                if compte[0:4] in ['4810', '4814','4815','4819']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '482':
                                if compte[0:4] not in ['4821', '4822']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '485':
                                if compte[0:4] in ['4850', '4856', '4859']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '484' | '488':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '49':
                        match compte[0:3]:
                            case '491':
                                if compte[0:4] not in ['4911','4912']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '496':
                                if compte[0:4] not in ['4962', '4963','4966']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '498':
                                if compte[0:4] not in ['4985', '4986', '4988']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '490' | '492'|'493'|'494'|'495'|'497':
                                continue
                            case '499':
                                if compte[0:4] not in ['4991', '4997', '4998']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case _:
                        bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

            case '5':
                match compte[0:2]:
                    case '50':
                        match compte[0:3]:
                            case '501':
                                if compte[0:4] not in ['5011', '5012','5013','5016']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '502':
                                if compte[0:4] not in ['5021','5022','5023','5024','5025','5026']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '503':
                                if compte[0:4] not in ['5031','5032','5033','5035','5036']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '505'|'508':
                                continue
                            case '504':
                                if compte[0:4] not in ['5042', '5043']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '506':
                                if compte[0:4] not in ['5061', '5062','5063']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '51':
                        match compte[0:3]:
                            case '518':
                                if compte[0:4] not in ['5181', '5182', '5185', '5186','5187']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '511' | '512'|'513'|'514'|'515':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '52':
                        match compte[0:3]:
                            case '521':
                                if compte[0:4] not in ['5211', '5215']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '522' | '523' | '524' | '525' :
                                continue
                            case '526':
                                if compte[0:4] not in ['5261', '5267']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '53':
                        match compte[0:3]:
                            case '531' | '532' | '533' | '536'|'538':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '54':
                        match compte[0:3]:
                            case '541' | '542' | '543' | '544' | '545':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '55':
                        match compte[0:3]:
                            case '551' | '552' | '553' | '554' | '558':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '56':
                        match compte[0:3]:
                            case '561' | '564' | '565' | '566':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '57':
                        match compte[0:3]:
                            case '571':
                                if compte[0:4] not in ['5711', '5712']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '572':
                                if compte[0:4] not in ['5721', '5722']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '573':
                                if compte[0:4] not in ['5731', '5732']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '58':
                        match compte[0:3]:
                            case '581' | '582' | '585' | '588':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '59':
                        match compte[0:3]:
                            case '590' | '591' | '592' | '593' | '594'|'599':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case _:
                        bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

            case '6':
                match compte[0:2]:
                    case '60':
                        match compte[0:3]:
                            case '601':
                                if compte[0:4] in ['6010','6016','6017','6018']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '602':
                                if compte[0:4] in ['6020', '6026', '6027', '6028']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '603':
                                if compte[0:4] not in ['6031', '6032', '6033']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '604':
                                if compte[0:4] in ['6040', '6048']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '605':
                                if compte[0:4] in ['6050']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '608':
                                if compte[0:4] not in ['6081', '6082', '6083', '6085','6089']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '61':
                        match compte[0:3]:
                            case '612'|'613'|'614'|'616':
                                continue
                            case '618':
                                if compte[0:4] not in ['6181', '6182','6183']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                 bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '62':
                        match compte[0:3]:
                            case '621':
                                continue
                            case '622':
                                if compte[0:4] in ['6220', '6227', '6229']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '623':
                                if compte[0:4] not in ['6232', '6233', '6234','6238']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '624':
                                if compte[0:4] not in ['6241', '6242', '6243','6244','6248']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '625':
                                if compte[0:4] in ['6250', '6256', '6259']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '626':
                                if compte[0:4] not in ['6261', '6265', '6266']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '627':
                                if compte[0:4] in ['6270', '6279']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '628':
                                if compte[0:4] not in ['6281', '6282', '6283','6288']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '63':
                        match compte[0:3]:
                            case '633' :
                                continue
                            case '631':
                                if compte[0:4] in ['6310','6319']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '632':
                                if compte[0:4] in ['6320', '6321', '6323','6329']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '634':
                                if compte[0:4] not in ['6342', '6343', '6344','6345','6346']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '635':
                                if compte[0:4] not in ['6351', '6358']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '637':
                                if compte[0:4] not in ['6371', '6372']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '638':
                                if compte[0:4] not in ['6381', '6382', '6383','6384','6385']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '64':
                        match compte[0:3]:
                            case '645'|'648':
                                continue
                            case '641':
                                if compte[0:4] in ['6410', '6416','6417','6419']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '646':
                                if compte[0:4] not in ['6461', '6462', '6463', '6464','6468']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '647':
                                if compte[0:4] not in ['6471', '6472', '6473', '6474', '6478']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '65':
                        match compte[0:3]:
                            case '656' |'657':
                                continue
                            case '651':
                                if compte[0:4] not in ['6511', '6515']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '652':
                                if compte[0:4] not in ['6521', '6525']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '654':
                                if compte[0:4] not in ['6541', '6542']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '658':
                                if compte[0:4] not in ['6581', '6582','6583','6588']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '659':
                                if compte[0:4] not in ['6591', '6593','6594','6598']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '66':
                        match compte[0:3]:
                            case '656' | '657':
                                continue
                            case '661':
                                if compte[0:4] in ['6610', '6619']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '662':
                                if compte[0:4] in ['6620', '6629']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '663':
                                if compte[0:4] not in ['6631', '6632','6633','6634','6638']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '664':
                                if compte[0:4] not in ['6641', '6642']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '666':
                                if compte[0:4] not in ['6661', '6662']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '667':
                                if compte[0:4] not in ['6671', '6672']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '668':
                                if compte[0:4] in ['6680', '6689']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '67':
                        match compte[0:3]:
                            case '673' | '675' |'676':
                                continue
                            case '671':
                                if compte[0:4] not in ['6711', '6712','6713','6714']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '672':
                                if compte[0:4] not in ['6722', '6723','6724','6728']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '674':
                                if compte[0:4] not in ['6741', '6742','6743','6744','6745','6748']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '677':
                                if compte[0:4] not in ['6771', '6772']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '678':
                                if compte[0:4] not in ['6781', '6782','6784']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '679':
                                if compte[0:4] not in ['6791', '6795','6798']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '68':
                        match compte[0:3]:
                            case '681':
                                if compte[0:4] not in ['6812', '6813']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case '69':
                        match compte[0:3]:
                            case '691':
                                if compte[0:4] not in ['6911', '6913','6914']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '697':
                                if compte[0:4] not in ['6971', '6972']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]
                    case _:
                        bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

            case '7':
                match compte[0:2]:
                    case '70':
                        match compte[0:3]:
                            case '701':
                                if compte[0:4] in ['7010', '7016', '7017','7018']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '702':
                                if compte[0:4] in ['7020', '7026', '7027', '7028']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '703':
                                if compte[0:4] in ['7030', '7036', '7037', '7038']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '704':
                                if compte[0:4] in ['7040', '7046', '7047', '7048']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '705':
                                if compte[0:4] in ['7050', '7056', '7057', '7058']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '706':
                                if compte[0:4] in ['7060', '7066', '7067', '7068']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '707':
                                if compte[0:4] in ['7070', '7079']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '71':
                        match compte[0:3]:
                            case '711'|'712'|'713'|'714':
                                continue
                            case '718':
                                if compte[0:4] not in ['7181', '7182','7183']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                    bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '72':
                        match compte[0:3]:
                            case '721'|'724'|'726':
                                continue
                            case '722':
                                if compte[0:4] not in ['7221', '7222']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                    bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '73':
                        match compte[0:3]:
                            case '736':
                                continue
                            case '734':
                                if compte[0:4] not in ['7341', '7342']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '735':
                                if compte[0:4] not in ['7351', '7352']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '737':
                                if compte[0:4] not in ['7371', '7372']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                    bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '75':
                        match compte[0:3]:
                            case '751'|'756':
                                continue
                            case '752':
                                if compte[0:4] not in ['7521', '7525']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '754':
                                if compte[0:4] not in ['7541', '7542']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '758':
                                if compte[0:4] not in ['7581', '7582','7588']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '759':
                                if compte[0:4] not in ['7591', '7593', '7594','7598']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                    bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '77':
                        match compte[0:3]:
                            case '773'|'775'|'775'|'776'|'777':
                                continue
                            case '771':
                                if compte[0:4] not in ['7712', '7713']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '772':
                                if compte[0:4] not in ['7721', '7722']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '774':
                                if compte[0:4] not in ['7745', '7746']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '778':
                                if compte[0:4] not in ['7781', '7782', '7784']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '779':
                                if compte[0:4] not in ['7791', '7795', '7798']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                    bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '78':
                        match compte[0:3]:
                            case '781'|'787':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '79':
                        match compte[0:3]:
                            case '798'|'799':
                                continue
                            case '791':
                                if compte[0:4] not in ['7911', '7913', '7914']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '797':
                                if compte[0:4] not in ['7971', '7972']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case _:
                        bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

            case '8':
                match compte[0:2]:
                    case '81':
                        match compte[0:3]:
                            case '811' | '812'|'816':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '82':
                        match compte[0:3]:
                            case '821' | '822' | '826':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '83':
                        match compte[0:3]:
                            case '831' | '834' | '833'|'835'|'836'|'837'|'839':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '84':
                        match compte[0:3]:
                            case '841' | '844' | '843'|'845'|'846'|'847'|'848'|'849':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '85':
                        match compte[0:3]:
                            case '851' | '852' | '853'|'854'|'858':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '86':
                        match compte[0:3]:
                            case '861' | '862' | '863'|'864'|'868':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '87':
                        match compte[0:3]:
                            case '871' | '874' | '878':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '88':
                        match compte[0:3]:
                            case '881' | '884' | '886'|'888':
                                continue
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '89':
                        match compte[0:3]:
                            case '892' | '895':
                                continue
                            case '891':
                                if compte[0:4] not in ['8911', '8912','8913']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '899':
                                if compte[0:4] not in ['8991', '8994']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case _:
                        bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

            case '9':
                match compte[0:2]:
                    case '90':
                        match compte[0:3]:
                            case '901':
                                if compte[0:4] not in ['9011', '9012', '9013','9014','9018']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '902':
                                if compte[0:4] not in ['9021', '9022', '9023', '9024', '9028']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '903':
                                if compte[0:4] not in ['9031', '9032', '9033', '9038']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '904':
                                if compte[0:4] not in ['9041', '9043','9048']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '905':
                                if compte[0:4] not in ['9051','9058']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '906':
                                if compte[0:4] not in ['9061', '9062', '9063', '9064', '9068']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '907':
                                if compte[0:4] not in ['9071', '9072', '9073','9078']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case '908':
                                if compte[0:4] not in ['9081', '9082', '9083', '9088']:
                                    erreur += compte + ": Numéro de compte non conforme au SYSCOHADA , modification facultative \n"
                            case _:
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA  , modification obligatoire"]

                    case '91':
                        match compte[0:3]:
                            case '9010'|'9019':
                                bloquage += [compte + " : Numéro de compte non conforme au SYSCOHADA , modification obligatoire"]
    print(erreur , bloquage)


verification_syscohada(ws,deb1,lignes1)
verification_syscohada(ws2,deb2,lignes2)

def intangibilite_compte(page1,page2, debut1,debut2,lignes1,lignes2,bloquage):
    comptesN=[]
    for i in range(debut2,lignes2+1):
        if int(str(page2['A' + str(i)].value)[0]) <= 5:
            comptesN.append(str(page2['A' + str(i)].value))
        else:
            break
    # On retient UNE fois la ligne de chaque compte de page2 (la première), au lieu de reparcourir
    # toute la balance pour chaque compte : c'est ce qui rendait cette fonction très lente.
    positions = {}
    for j in range(debut2, lignes2 + 1):
        positions.setdefault(str(page2['A' + str(j)].value), j)
    for i in range(debut1,lignes1+1):
        compte = str(page1['A' + str(i)].value)
        try:
            int(compte[0:2])
        except:
            bloquage.append(f"le compte {compte} est invalide si vous continuz les lignes similaires seront effacées ...")
            print(f"le compte {compte} est invalide")
            page1.delete_rows(i)
        if int(compte[0]) <= 5:
            if compte in comptesN  and compte[0:2]!='13' :
                k = positions.get(compte, 0)
                ouvd=int(page2['C' + str(k)].value)
                ouvc=int(page2['D' + str(k)].value)
                fermd=int(page1['G' + str(i)].value)
                fermc=int(page1['H' + str(i)].value)
                if  ouvd-ouvc!=fermd-fermc  :
                        bloquage.append(compte +" : Solde de clôture N-1 different Solde d'ouverture N")
                        comptesN.remove(compte)
                else :
                    comptesN.remove(compte)
            else:
                if int(page1['G' + str(i)].value) != 0 or int(page1['H' + str(i)].value) != 0  and compte[0:2]!='13' :
                    bloquage.append(compte + " : Solde de cloture different de 0 en N-1 mais compte absent en N")
        else:
            break

    for i in range(debut2, lignes2 + 1):
        if str(page2['A' + str(i)].value) in comptesN :
            if (int(page2['C' + str(i)].value) != 0 or int(page2['D' + str(i)].value) != 0)  and str(page2['A' + str(i)].value)[0:2] !='13':
                bloquage.append(str(page2['A' + str(i)].value) + " : Solde d'ouverture different de 0 en N mais compte absent en N-1")


intangibilite_compte(ws2,ws,deb2,deb1,lignes2, lignes1, bloquage)

def verif_soldes(page,debut,lignes,value):
    global erreur
    for i in range(debut,lignes+1):
        compte = str(page['A' + str(i)].value)
        if int(page['C' + str(i)].value) != 0 and int(page['D' + str(i)].value) !=0 :
            erreur += compte+" solde créditeur et débiteur en N-1 de la balance "+value+"\n"
        if int(page['G' + str(i)].value) != 0 and int(page['H' + str(i)].value) !=0 :
            erreur += compte+" solde créditeur et débiteur en N de la balance "+value+" \n"

verif_soldes(ws2,deb2,lignes2,"N-1" )
verif_soldes(ws,deb1,lignes1,"N")
bloquage2= ""
for i in bloquage:
    bloquage2 += i + "\n"
wb.close()
wb2.close()

if os.path.exists('/home/AthenaBidias/result.json'):
    os.remove('/home/AthenaBidias/result.json')
subprocess.run(["bash", "-c", "echo '' >> /home/AthenaBidias/result.json"])
result = {"erreur":erreur , "bloquage":bloquage, "longueur":len(bloquage)}
with open("/home/AthenaBidias/result.json", "w", encoding="utf-8") as f:
    json.dump(result,f, indent=4, ensure_ascii=False)
print("JSON généré avec succès:")
print(bloquage)
